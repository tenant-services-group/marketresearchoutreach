'use strict';
/* Checks of the page in a real browser, against the local stand-in servers:  node tests/e2e-test.js
   (servers on 4380 and 4381; run.sh starts them). The scripts the page loads from CDNs are served
   from tests/node_modules, and Microsoft sign-in by a small stand-in that hands out test tokens. */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { execFileSync } = require('child_process');
const XLSX = require('xlsx');
const { chromium } = require('playwright');

const ROOT = path.join(__dirname, '..');
const FX = path.join(__dirname, 'fx');
const NM = path.join(__dirname, 'node_modules');
const SHOTS = process.env.SHOTS || '';
const base = port => `http://127.0.0.1:${port}`;
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), 'outreach-e2e-'));

let passed = 0, failed = 0;
const ok = (cond, what, detail) => {
  if (cond) { passed++; if (process.env.VERBOSE) console.log('  ok   ' + what); }
  else { failed++; console.log('  FAIL ' + what + (detail !== undefined ? '\n       ' + JSON.stringify(detail).slice(0, 700) : '')); }
};
const eq = (a, b, what) => ok(JSON.stringify(a) === JSON.stringify(b), what, { got: a, want: b });

const MSAL_STUB = `
window.msal = { PublicClientApplication: function(cfg){
  var store = cfg.cache && cfg.cache.cacheLocation === 'localStorage' ? localStorage : sessionStorage;
  window.__msal = { cfg: cfg, logins: 0, silent: 0, forced: 0 };
  this.initialize = async function(){};
  this.getAllAccounts = function(){ var e = store.getItem('mock_msal'); return e ? [{ username: e }] : []; };
  this.loginPopup = async function(){
    window.__msal.logins++;
    if (window.__mockLoginError) throw new Error(window.__mockLoginError);
    var e = window.__mockLogin;
    if (!e) throw new Error('user_cancelled: the sign-in window was closed');
    store.setItem('mock_msal', e);
    return { account: { username: e } };
  };
  this.acquireTokenSilent = async function(req){
    window.__msal.silent++;
    if (req.forceRefresh) window.__msal.forced++;
    var q = 'email=' + encodeURIComponent(req.account.username);
    if (window.__mockExp && !req.forceRefresh) q += '&exp=' + window.__mockExp;
    var r = await fetch('/mock/token?' + q);
    return { idToken: (await r.json()).token, accessToken: 'graph-token' };
  };
  this.acquireTokenPopup = this.acquireTokenSilent;
} };`;

const headHtml = execFileSync('git', ['show', 'HEAD:src/index.html'], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024 });

let browser;
/** A fresh browser profile on one of the servers. opts: login (who the sign-in window returns),
    signedIn (already signed in from an earlier visit), exp (seconds the first token lives),
    noApi (the API cannot be reached), head (serve the page as it is on the main branch),
    loginError (what the sign-in window fails with), realMsal (the sign-in library as the site
    serves it, not the stand-in), noMsal / noPdf (that library does not download). */
async function open(port, opts = {}) {
  const context = await browser.newContext({ acceptDownloads: true, viewport: { width: 1280, height: 900 } });
  const errors = [];
  await context.addInitScript(o => {
    window.__mockLogin = o.login || '';
    window.__mockLoginError = o.loginError || '';
    window.__mockExp = o.exp || 0;
    if (o.signedIn && !localStorage.getItem('mock_msal')) localStorage.setItem('mock_msal', o.signedIn);
  }, { login: opts.login, loginError: opts.loginError, exp: opts.exp, signedIn: opts.signedIn });
  const file = (p, type) => route => route.fulfill({ status: 200, contentType: type || 'text/javascript', body: fs.readFileSync(p) });
  await context.route('**/xlsx.full.min.js', file(path.join(NM, 'xlsx/dist/xlsx.full.min.js')));
  await context.route('**/mammoth.browser.min.js', file(path.join(NM, 'mammoth/mammoth.browser.min.js')));
  await context.route('**/pdf.min.js', file(path.join(NM, 'pdfjs-dist/build/pdf.min.js')));
  await context.route('**/pdf.worker.min.js', file(path.join(NM, 'pdfjs-dist/build/pdf.worker.min.js')));
  if (opts.noMsal) await context.route('**/msal-browser.min.js', route => route.abort());
  else if (!opts.realMsal) await context.route('**/msal-browser.min.js', route => route.fulfill({ status: 200, contentType: 'text/javascript', body: MSAL_STUB }));
  if (opts.noPdf) await context.route('**/pdf.min.js', route => route.abort());
  await context.route(/fonts\.(googleapis|gstatic)\.com|raw\.githubusercontent\.com/, route => route.abort());
  if (opts.noApi) await context.route('**/api/**', route => route.abort());
  if (opts.head) await context.route(u => u.pathname === '/' || u.pathname === '/index.html', route => route.fulfill({ status: 200, contentType: 'text/html; charset=utf-8', body: headHtml }));
  const page = await context.newPage();
  const requests = [];
  page.on('request', r => requests.push(r.url()));
  page.on('pageerror', e => errors.push('pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error' && !/Failed to load resource|net::ERR/.test(m.text())) errors.push('console: ' + m.text()); });
  await page.goto(base(port) + '/' + (opts.hash || '#/generate'));
  await page.waitForFunction(() => document.querySelector('.view.active'));
  return { page, context, errors, requests, close: () => context.close() };
}

const text = (page, sel) => page.locator(sel).innerText();
const tables = async port => (await fetch(base(port) + '/mock/tables')).json();
const reset = port => fetch(base(port) + '/mock/reset');
const parse = (e, k) => { try { return JSON.parse(e[k] || '{}'); } catch (err) { return {}; } };
const reviewRows = page => page.$$eval('#reviewBody tr', trs => trs.map(tr => Array.from(tr.querySelectorAll('input')).map(i => i.value)));
const statusOf = async (page, id) => ({ text: await text(page, '#' + id), cls: await page.locator('#' + id).getAttribute('class') });
const shot = async (page, name) => { if (SHOTS) await page.screenshot({ path: path.join(SHOTS, name + '.png'), fullPage: true }); };

async function layoutExtract(page, file, count) {
  await page.setInputFiles('#pdfInput', path.join(FX, file));
  await page.fill('#pdfCount', String(count));
  await page.click('#extractBtn');
  await page.waitForFunction(() => document.getElementById('pdfResult').classList.contains('visible') || document.getElementById('pdfStatus').classList.contains('error'));
}
async function aiRead(page, file) {
  await page.click('#contactCard .option[data-smode="ai"] .option-title');
  await page.setInputFiles('#aiInput', file);
  await page.click('#aiReadBtn');
  await page.waitForFunction(() => document.getElementById('aiResult').classList.contains('visible') || document.getElementById('aiStatus').classList.contains('error'), null, { timeout: 30000 });
}
async function ensureTemplate(page) {
  if (await page.locator('#pasteText').inputValue()) return;
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  await page.fill('#pasteText', 'Hi NAME,\n\nIs space available at:\nADDRESS(ES)\n\nThanks');
}
async function generate(page, name) {
  await ensureTemplate(page);
  await page.fill('#projectName', name);
  await ensureTemplate(page);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /saved|updated|didn|isn/.test(document.getElementById('genStatus').textContent) && !/drafts\.$/.test(document.getElementById('genStatus').textContent.trim()) || /with \d+ drafts\.$/.test(document.getElementById('genStatus').textContent.trim()), null, { timeout: 15000 });
  // let a property save that follows the project save finish
  await page.waitForTimeout(400);
}
const drafts = page => page.$$eval('#resultList .result-row', rows => rows.map(r => ({
  who: r.querySelector('.name') ? r.querySelector('.name').textContent : '',
  href: (r.querySelector('a.compose-btn') || {}).href || '',
})));
async function downloadedSheet(page) {
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#downloadXlsxBtn')]);
  const p = path.join(TMP, 'dl-' + Date.now() + '.xlsx');
  await dl.saveAs(p);
  const wb = XLSX.readFile(p);
  return { name: dl.suggestedFilename(), rows: XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' }) };
}
const sheetFile = (name, rows) => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), 'List');
  const p = path.join(TMP, name);
  XLSX.writeFile(wb, p);
  return p;
};

/* ───────────────────────────── the checks ───────────────────────────── */

async function currentProcessUnchanged() {
  console.log('The current PDF layout and Excel paths behave as before');
  // The same run on the page as it is on the main branch and on this branch, compared value for value.
  const run = async head => {
    const s = await open(4380, { head, noApi: true });
    const { page } = s;
    await layoutExtract(page, 'layout.pdf', 3);
    const out = {
      result: await text(page, '#pdfResult'),
      summary: await text(page, '#reviewSummary'),
      rows: await reviewRows(page),
      heads: await page.$$eval('#reviewHead th', ths => ths.map(t => t.textContent)),
    };
    out.sheet = await downloadedSheet(page);
    await page.click('#finalizeBtn');
    out.finalize = await statusOf(page, 'finalizeStatus');
    await generate(page, 'Compare run');
    out.drafts = await drafts(page);
    out.gen = await statusOf(page, 'genStatus');
    out.stored = await page.evaluate(() => JSON.parse(localStorage.getItem('tsg_outreach_finalized')).rows.map(r => [r.address, r.propertyName, r.leasingCompany, r.firstName, r.lastName, r.email, r.city, r.state, r.zip]));
    out.errors = s.errors;
    await s.close();
    return out;
  };
  const before = await run(true), after = await run(false);
  ok(before.rows.length === 3 && before.rows[0][0] === '5700 Granite Pkwy', 'the main-branch page reads the standard layout (baseline is valid)', before.rows);
  for (const k of ['result', 'summary', 'rows', 'heads', 'sheet', 'finalize', 'drafts', 'gen', 'stored']) eq(after[k], before[k], `standard layout: ${k} identical to the main branch`);
  eq(after.errors, [], 'no script errors (API unreachable)');
  ok(/isn.t reachable yet/.test(after.gen.text) && /warn/.test(after.gen.cls), 'API unreachable: drafts still generate, soft warning', after.gen);

  // The Excel option, same comparison.
  const xl = sheetFile('contacts.xlsx', [
    ['Email', 'First Name', 'Property Address', 'City'],
    ['amy@broker.example', 'Amy', '10 Elm St', 'Dallas'],
    ['amy@broker.example', 'Amy', '12 Elm St', 'Dallas'],
    ['', 'Nobody', '14 Elm St', 'Dallas'],
    ['raj@lease.example', 'Raj', '99 Pine Rd', 'Plano'],
  ]);
  const runXl = async head => {
    const s = await open(4380, { head, noApi: true });
    const { page } = s;
    await page.click('#contactCard .option[data-smode="xlsx"] .option-title');
    await page.setInputFiles('#excelInput', xl);
    await page.waitForFunction(() => /Loaded|Error/.test(document.getElementById('excelStatus').textContent));
    const out = { status: await statusOf(page, 'excelStatus') };
    await generate(page, 'Excel compare');
    out.drafts = await drafts(page);
    out.errors = s.errors;
    await s.close();
    return out;
  };
  const xb = await runXl(true), xa = await runXl(false);
  eq(xa.status, xb.status, 'Excel option: status identical to the main branch');
  eq(xa.drafts, xb.drafts, 'Excel option: drafts identical to the main branch');
  ok(xa.drafts.length === 2, 'Excel option: one draft per contact', xa.drafts);
  eq(xa.errors, [], 'Excel option: no script errors');
}

async function signInAndSave() {
  console.log('Sign-in, saving a project and its property records');
  await reset(4380);
  // Not signed in, and the sign-in window is closed without signing in.
  let s = await open(4380, {});
  let page = s.page;
  ok(await page.locator('#contactCard .option[data-smode="pdf"]').evaluate(el => el.classList.contains('active')), 'the PDF extractor is still the option selected first');
  ok(!(await page.locator('#aiSetupNote').isVisible()), 'no "not set up" note where the reader is set up');
  await layoutExtract(page, 'layout.pdf', 3);
  ok(!(await page.locator('#pdfAiOffer').isVisible()), 'no AI offer when the layout reader matched the expected count');
  ok(!(await page.locator('#reviewStored').isVisible()), 'no stored-details note for the layout reader');
  await page.click('#finalizeBtn');
  await generate(page, 'Signed-out project');
  let gen = await statusOf(page, 'genStatus');
  ok((await drafts(page)).length === 2, 'signed out: drafts are generated');
  ok(/sign in \(top of the page\)/i.test(gen.text) && /warn/.test(gen.cls), 'signed out: told to sign in to save the project', gen);
  eq(await page.evaluate(() => window.__msal.logins), 1, 'signed out: the sign-in window was offered once');
  let t = await tables(4380);
  eq((t.OutreachProjects || []).length, 0, 'signed out: nothing saved');
  eq(s.errors, [], 'signed out: no script errors');
  await s.close();

  // Signing in from the Generate click.
  s = await open(4380, { login: 'ana@tsgtest.com' });
  page = s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await generate(page, 'Dallas Office');
  gen = await statusOf(page, 'genStatus');
  ok(/Project "Dallas Office" saved with 2 drafts and 3 properties\./.test(gen.text) && /ok/.test(gen.cls), 'generate signs in, saves the project and 3 properties', gen);
  eq(await text(page, '#signInBtn'), 'ana', 'the sign-in button shows who is signed in');
  eq(await page.evaluate(() => window.__msal.cfg.cache.cacheLocation), 'localStorage', 'sign-in is kept on this computer');
  t = await tables(4380);
  eq(t.OutreachProjects.length, 1, 'one project stored');
  eq(t.OutreachProjects[0].owner, 'ana@tsgtest.com', 'the owner is the signed-in person');
  let props = t.OutreachProperties;
  eq(props.length, 3, 'three property records stored (the one without an email included)');
  const granite = props.find(e => e.address === '5700 Granite Pkwy');
  eq(parse(granite, 'rowJson'), { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: 'jane.smith@cushwake.example', city: 'Plano', state: 'TX', zip: '75024' }, 'record holds the nine columns');
  const src = parse(granite, 'sourceJson');
  ok(src.kind === 'layout' && src.file === 'layout.pdf' && src.by === 'ana@tsgtest.com', 'record says where it came from', src);
  const firstIds = props.map(e => e.rowKey).sort();

  // Generating again updates in place.
  await ensureTemplate(page);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with 2 drafts and 3 properties/.test(document.getElementById('genStatus').textContent));
  t = await tables(4380);
  eq(t.OutreachProjects.length, 1, 'regenerate: still one project');
  eq(t.OutreachProperties.map(e => e.rowKey).sort(), firstIds, 'regenerate: the same three records, none duplicated');

  // After a reload: still signed in, list restored with its record ids, same records again.
  await page.reload();
  await page.waitForFunction(() => document.getElementById('signInBtn').textContent === 'ana');
  ok(true, 'after a reload the sign-in is picked up without asking');
  eq((await reviewRows(page)).length, 3, 'after a reload the finalized list is restored');
  await ensureTemplate(page);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with 2 drafts and 3 properties/.test(document.getElementById('genStatus').textContent));
  eq(await page.evaluate(() => window.__msal.logins), 0, 'after a reload no sign-in window was needed');
  t = await tables(4380);
  eq(t.OutreachProperties.map(e => e.rowKey).sort(), firstIds, 'after a reload: the same three records');

  // The Monday panel sends the sign-in (it fails later, at Monday itself, which is not set up here).
  await page.click('#mondayOpenBtn');
  await page.waitForFunction(() => document.getElementById('mondayStatus').textContent && !/Loading/.test(document.getElementById('mondayStatus').textContent));
  const monday = await text(page, '#mondayStatus');
  ok(!/sign in/i.test(monday), 'Monday request carries the sign-in', monday);
  eq(s.errors, [], 'signed in: no script errors');
  await s.close();

  // A token close to expiry is refreshed before it is sent.
  s = await open(4380, { signedIn: 'ana@tsgtest.com', exp: 60, hash: '#/followup' });
  page = s.page;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(await page.evaluate(() => window.__msal.forced) >= 1, 'a token about to expire is refreshed before use');
  await s.close();
}

// The Sign in button at the top of every page: when it cannot sign the person in, it says why,
// on the page the person is on. (The reason used to be written only on Project Follow-up.)
async function signInButton() {
  console.log('Sign in button');
  await reset(4380);
  const note = async page => ({ shown: await page.locator('#signInNote').isVisible(), text: await text(page, '#signInNote') });

  // The sign-in library is the site's own file, and it is the real one.
  let s = await open(4380, { realMsal: true });
  let page = s.page;
  eq(await page.$$eval('script[src]', a => a.map(x => x.getAttribute('src')).filter(u => /msal/.test(u))), ['/assets/vendor/msal-browser.min.js'], 'the sign-in library is loaded from the site itself');
  await page.waitForFunction(() => !!msalApp);
  ok(await page.evaluate(() => typeof msal.PublicClientApplication === 'function' && typeof msalApp.loginPopup === 'function'), 'the site\'s copy of the sign-in library is the real one and starts');
  eq(s.requests.filter(u => /msauth\.net/.test(u)), [], 'nothing is fetched from the old library address');
  ok(!/msauth\.net/.test(fs.readFileSync(path.join(ROOT, 'src/staticwebapp.config.json'), 'utf8')), 'the old library address is no longer allowed by the page\'s security header');
  eq(s.errors, [], 'real library: no script errors');
  await s.close();

  // The browser blocks the Microsoft window: said under the heading of the page the person is on.
  s = await open(4380, { loginError: 'popup_window_error: Error opening popup window. This can happen if you are using IE or if popups are blocked in the browser.' });
  page = s.page;
  eq(await note(page), { shown: false, text: '' }, 'no sign-in notice before anything has gone wrong');
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  let n = await note(page);
  ok(n.shown && /blocked the Microsoft sign-in window/.test(n.text) && /Allow pop-ups for this site/.test(n.text), 'a blocked pop-up is explained on the Generate page', n);
  eq(await text(page, '#signInBtn'), 'Sign in', 'the button still offers the sign-in');
  // Pop-ups allowed: the next click signs in and the notice goes.
  await page.evaluate(() => { window.__mockLoginError = ''; window.__mockLogin = 'ana@tsgtest.com'; });
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInBtn').textContent === 'ana');
  eq(await note(page), { shown: false, text: '' }, 'signing in takes the notice away');
  eq(s.errors, [], 'blocked pop-up: no script errors');
  await s.close();

  // The window is closed without signing in.
  s = await open(4380, {});
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  n = await note(page);
  ok(n.shown && /closed before sign-in finished/.test(n.text), 'a closed sign-in window is explained', n);
  await s.close();

  // The address is registered under the wrong kind in the Microsoft app registration.
  s = await open(4380, { loginError: "invalid_request: 9002326 - AADSTS9002326: Cross-origin token redemption is permitted only for the 'Single-Page Application' client-type. Request origin: 'https://outreach.example'." });
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  n = await note(page);
  ok(n.shown && /isn’t set up for this address \(http:\/\/(localhost|127\.0\.0\.1):4380\)/.test(n.text) && /Single-page application redirect URI/.test(n.text) && /AADSTS9002326/.test(n.text), 'an address registered as the wrong kind is explained, with the address and the code', n);
  await s.close();

  // The sign-in library does not download.
  s = await open(4380, { noMsal: true, login: 'ana@tsgtest.com' });
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  n = await note(page);
  ok(n.shown && /Microsoft sign-in could not load/.test(n.text) && /Reload the page/.test(n.text), 'a sign-in library that did not load is explained', n);
  eq(s.errors, [], 'missing sign-in library: no script errors');
  await s.close();

  // The site cannot be reached.
  s = await open(4380, { noApi: true, login: 'ana@tsgtest.com' });
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  n = await note(page);
  ok(n.shown && /could not be reached/.test(n.text), 'a site that cannot be reached is explained', n);
  await s.close();

  // The PDF reader does not download: the rest of the page, the sign-in included, still works.
  s = await open(4380, { noPdf: true, login: 'ana@tsgtest.com' });
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInBtn').textContent === 'ana');
  ok(true, 'the sign-in works when the PDF reader did not download');
  eq(s.errors, [], 'missing PDF reader: no script errors');
  await s.close();

  // On Project Follow-up the reason is given in both places.
  s = await open(4380, { hash: '#/followup', loginError: 'popup_window_error: blocked' });
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  ok(/Sign-in failed: popup_window_error/.test(await text(page, '#respStatus')), 'Project Follow-up still shows the reason beside the response report');
  await s.close();
}

// Error tracking: what a person runs into is kept and emailed, and the person named in
// ADMIN_EMAILS reads it on the Errors page.
async function errorTracking() {
  console.log('Error tracking and the Errors list');
  await reset(4380);
  const kept = async () => ((await tables(4380)).OutreachErrors || []).filter(e => e.partitionKey === 'group');
  const waitKept = async (test, what) => {
    for (let i = 0; i < 60; i++) { const g = await kept(); const hit = g.find(test); if (hit) return hit; await new Promise(r => setTimeout(r, 50)); }
    ok(false, what + ' (never arrived)', await kept());
    return {};
  };
  const mails = async () => (await (await fetch(base(4380) + '/mock/log')).json()).filter(e => e.svc === 'mail');
  const settle = () => new Promise(r => setTimeout(r, 400));

  // A failed sign-in, before anyone is signed in.
  let s = await open(4380, { loginError: "invalid_request: 9002326 - AADSTS9002326: Cross-origin token redemption is permitted only for the 'Single-Page Application' client-type. Trace ID: fd3971b3-f33e-47a6-9dbf-8d079f898a00" });
  let page = s.page;
  await page.click('#signInBtn');
  let g = await waitKept(e => e.kind === 'signin', 'a failed sign-in is tracked');
  eq([g.count, g.lastWho, g.lastPage, g.lastWhere, /isn’t set up for this address/.test(g.message)], [1, '', 'generate', 'signInNote', true], 'a failed sign-in is tracked, with the page, for someone not signed in');
  let ev = ((await tables(4380)).OutreachErrors || []).find(e => e.partitionKey === 'e-' + g.rowKey);
  ok(/AADSTS9002326: Cross-origin token redemption/.test(ev.detail) && /Mozilla|Chrome/.test(ev.ua), 'with Microsoft\'s own words and the browser', ev);
  let m = await mails();
  ok(m.length === 1 && /^Outreach error: Sign-in isn’t set up/.test(m[0].subject) && m[0].to.join() === 'boss@tsgtest.com', 'and emailed as it happens', m.map(x => x.subject));
  // the same click again: counted, not emailed again
  await page.evaluate(() => { errTrack.recent = {}; });
  await page.click('#signInBtn');
  await waitKept(e => e.kind === 'signin' && e.count === 2, 'the same failure again is counted');
  eq((await mails()).length, 1, 'the same failure again is not emailed again');
  await s.close();

  // A window the person closed themselves is not an error.
  s = await open(4380, {});
  await s.page.click('#signInBtn');
  await s.page.waitForFunction(() => document.getElementById('signInNote').textContent !== '');
  await settle();
  eq((await kept()).length, 1, 'closing the sign-in window is not tracked');
  await s.close();

  // An error message shown to a signed-in person, wherever on the page it is written.
  s = await open(4380, { login: 'ana@tsgtest.com' });
  page = s.page;
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signInBtn').textContent === 'ana');
  await page.evaluate(() => setStatus('genStatus', 'Could not build the drafts: the template has no NAME placeholder.', 'error'));
  g = await waitKept(e => /template has no NAME placeholder/.test(e.message), 'an error message on the page is tracked');
  eq([g.kind, g.lastWho, g.lastPage, g.lastWhere], ['message', 'ana@tsgtest.com', 'generate', 'genStatus'], 'an error message is tracked with who saw it and where');
  // other styles of message are not errors
  await page.evaluate(() => { setStatus('genStatus', 'Sign in (top of the page) to save.', 'warn'); setStatus('finalizeStatus', 'Saved.', 'ok'); });
  // an error written while its page is not on screen is not one the person saw
  await page.evaluate(() => setStatus('respStatus', 'Nobody saw this one.', 'error'));
  // an error written straight into the page, not through the usual helper
  await page.evaluate(() => { const p = document.createElement('p'); p.className = 'rr-msg error'; p.textContent = 'This reply could not be read.'; document.getElementById('viewGenerate').appendChild(p); });
  await waitKept(e => e.message === 'This reply could not be read.', 'an error written straight into the page is tracked');
  await settle();
  eq((await kept()).map(e => e.message).filter(x => /Sign in \(top|Saved\.|Nobody saw/.test(x)), [], 'warnings, confirmations and messages nobody saw are not tracked');

  // A script error.
  await page.evaluate(() => { setTimeout(() => { throw new Error('checkBoom is not a function'); }, 0); });
  g = await waitKept(e => e.kind === 'script', 'a script error is tracked');
  ev = ((await tables(4380)).OutreachErrors || []).find(e => e.partitionKey === 'e-' + g.rowKey);
  ok(/checkBoom is not a function/.test(g.message) && /Error: checkBoom/.test(ev.detail) && ev.who === 'ana@tsgtest.com', 'a script error is tracked with where it came from', [g.message, ev.detail]);

  // A failure on the server: listed once, by the server, with what went wrong; the words the person
  // is shown a moment later are not a second entry.
  const before = (await kept()).length;
  await fetch(base(4380) + '/mock/break?table=OutreachProjects');
  await page.goto(base(4380) + '/#/followup');
  await page.waitForFunction(() => /Something went wrong/.test(document.getElementById('projectsStatus').textContent));
  await fetch(base(4380) + '/mock/break');
  await settle();
  const after = await kept();
  eq([after.length - before, after.filter(e => /saving or loading projects/.test(e.message)).map(e => e.kind)], [1, ['server']], 'a failure on the server is listed once, by the server');

  // No answer at all from the server: one entry, the message the person saw, with the call as its detail.
  await page.route('**/api/projects**', route => route.abort());
  const count = (await kept()).length;
  await page.click('#loadProjectsBtn');
  g = await waitKept(e => e.kind === 'message' && e.lastWhere === 'projectsStatus', 'the message shown when the server does not answer is tracked');
  ev = ((await tables(4380)).OutreachErrors || []).find(e => e.partitionKey === 'e-' + g.rowKey);
  ok(/^No answer from the server: GET \/api\/projects \(/.test(ev.detail), 'with the call that got no answer as its detail', [g.message, ev.detail]);
  // and a call that fails without any message being shown is listed on its own, a few seconds later
  await page.evaluate(() => apiFetch('/api/projects/1765000000000-abc123/properties').catch(() => {}));
  await new Promise(r => setTimeout(r, 4300));
  g = await waitKept(e => e.kind === 'api', 'a call that gets no answer and shows no message is tracked');
  eq([g.message, (await kept()).length - count], ['No answer from the server: GET /api/projects/:id/properties', 2], 'a silent failure is tracked on its own, without the project\'s id; two failures, two entries');
  await page.unroute('**/api/projects**');

  // Someone who is not named in ADMIN_EMAILS does not get the Errors link, or the list.
  ok(!(await page.locator('.rail-item[data-nav="errors"]').isVisible()), 'the Errors link is not shown to someone not named in ADMIN_EMAILS');
  await page.goto(base(4380) + '/#/errors');
  await page.waitForFunction(() => /open only to/.test(document.getElementById('errorsStatus').textContent));
  eq(await page.locator('#errorsList .err-row').count(), 0, 'and the list stays closed to them');
  await s.close();

  // The person named in ADMIN_EMAILS.
  s = await open(4380, { login: 'boss@tsgtest.com' });
  page = s.page;
  ok(!(await page.locator('.rail-item[data-nav="errors"]').isVisible()), 'the Errors link is not shown before signing in');
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.querySelector('.rail-item[data-nav="errors"]').style.display !== 'none');
  await page.click('.rail-item[data-nav="errors"]');
  await page.waitForFunction(() => document.querySelectorAll('#errorsList .err-row').length > 0);
  eq(await text(page, '#pageH1'), 'Errors', 'the Errors link opens the Errors page');
  const rows = await page.$$eval('#errorsList .err-row', a => a.map(r => ({ kind: r.querySelector('.err-kind').textContent, msg: r.querySelector('.err-msg').textContent, meta: r.querySelectorAll('.err-meta')[0].textContent, who: r.querySelectorAll('.err-meta')[1].textContent })));
  eq(rows.map(r => r.kind), ['No answer from the server', 'Error message', 'Server error', 'Script error', 'Error message', 'Error message', 'Sign-in'], 'every error is listed, the latest first', rows);
  const signInRow = rows[6];
  ok(/^2 times · last .+ · first .+ · Generate Emails$/.test(signInRow.meta) && signInRow.who === 'someone not signed in', 'an entry shows how often, when, on which page and who', signInRow);
  ok(/ana@tsgtest\.com/.test(rows[4].who), 'and names the signed-in person who met it', rows[4]);
  ok(/Email notices are on/.test(await text(page, '#errorsMail')), 'the page says the email notices are on');
  await shot(page, 'errors-list');
  // Details: the times it happened.
  await page.locator('#errorsList .err-row').nth(6).locator('button[data-act="details"]').click();
  await page.waitForFunction(() => document.querySelectorAll('#errorsList .err-event').length === 2);
  ok(/AADSTS9002326: Cross-origin token redemption/.test(await text(page, '#errorsList .err-events >> nth=6')), 'Details shows each time it happened, with Microsoft\'s own words');
  // Clear one, then all.
  await page.locator('#errorsList .err-row').nth(6).locator('button[data-act="clear"]').click();
  await page.waitForFunction(() => document.querySelectorAll('#errorsList .err-row').length === 6);
  ok(!(await kept()).some(e => e.kind === 'signin'), 'Clear takes an error off the list');
  page.once('dialog', d => d.accept());
  await page.click('#errorsClearAllBtn');
  await page.waitForFunction(() => /No errors on the list/.test(document.getElementById('errorsStatus').textContent));
  eq([(await kept()).length, await page.locator('#errorsClearAllBtn').isVisible()], [0, false], 'Clear all empties the list');
  eq(s.errors, [], 'the Errors page: no script errors');
  eq((await kept()).length, 0, 'looking at the Errors list does not add to it');
  await s.close();

  // Where the emails and ADMIN_EMAILS are not set up, nobody gets the link, and errors are kept all the same.
  await reset(4381);
  s = await open(4381, { login: 'boss@tsgtest.com' });
  await s.page.click('#signInBtn');
  await s.page.waitForFunction(() => document.getElementById('signInBtn').textContent === 'boss');
  await s.page.evaluate(() => setStatus('genStatus', 'Kept without an email.', 'error'));
  for (let i = 0; i < 60 && !((await tables(4381)).OutreachErrors || []).length; i++) await new Promise(r => setTimeout(r, 50));
  ok(((await tables(4381)).OutreachErrors || []).some(e => e.message === 'Kept without an email.') && !(await s.page.locator('.rail-item[data-nav="errors"]').isVisible()), 'where it is not set up, errors are kept and no Errors link is shown');
  await s.close();
  await reset(4380);
}

async function aiDocument() {
  console.log('Read any report with AI: a document');
  await reset(4380);
  const s = await open(4380, { login: 'ben@tsgtest.com' });
  const { page } = s;

  // The layout reader does not know this layout; the AI reader is offered and takes the same file.
  await layoutExtract(page, 'blocks.pdf', 4);
  ok(/No property listings were recognized/.test(await text(page, '#pdfStatus')), 'the layout reader says it does not know this layout');
  ok(await page.locator('#pdfAiOffer').isVisible(), 'the AI reader is offered');
  await page.click('#pdfAiOfferBtn');
  await page.waitForFunction(() => document.getElementById('aiResult').classList.contains('visible') || document.getElementById('aiStatus').classList.contains('error'), null, { timeout: 30000 });
  ok(await page.locator('#contactCard .option[data-smode="ai"]').evaluate(el => el.classList.contains('active') && el.querySelector('input').checked), 'the AI option is now the selected one');
  eq(await text(page, '#aiStatus'), '', 'no error from the AI reader');
  ok(/Done — 4 properties read\./.test(await text(page, '#aiResultTitle')), 'four properties read', await text(page, '#aiResult'));
  ok(/1 has no leasing contact email/.test(await text(page, '#aiResultDetail')), 'the property without a leasing contact is pointed out');
  eq(await page.evaluate(() => window.__msal.logins), 1, 'reading with AI asked for the sign-in once');

  const rows = await reviewRows(page);
  eq(rows.length, 4, 'four rows in the same review table');
  eq(rows[0], ['5700 Granite Pkwy', 'Granite Park Three', 'Cushman & Wakefield', 'Jane', 'Smith', 'jane.smith@cushwake.example', 'Plano', 'TX', '75024'], 'row 1 allocated to the nine columns');
  eq(rows[2].slice(2, 6), ['', '', '', ''], 'the property manager is not taken as the leasing contact');
  eq(await page.$$eval('#reviewHead th', ths => ths.length), 9, 'the review table still has nine columns only');
  ok(await page.locator('#reviewStored').isVisible() && /kept with these properties/.test(await text(page, '#reviewStored')), 'the note says other details are kept, not shown');
  const visible = await page.locator('#reviewCard').innerText();
  ok(!/38\.00|6,167|Granite Holdings/.test(visible + rows.join('|')), 'the other details are not displayed in the outreach steps');
  await shot(page, 'generate-ai');

  const sheet = await downloadedSheet(page);
  eq(sheet.name, 'blocks_extracted.xlsx', 'Excel download named after the report');
  eq(sheet.rows[0].length, 9, 'Excel download holds the nine columns only');
  eq(sheet.rows.length, 5, 'Excel download holds the four properties');

  // Add a property by hand, then finalize and generate.
  await page.click('#addRowBtn');
  eq((await reviewRows(page)).length, 5, 'a property can be added by hand');
  const last = page.locator('#reviewBody tr:last-child input');
  await last.nth(0).fill('77 Hand St');
  await last.nth(3).fill('Hal');
  await last.nth(5).fill('hal@byhand.example');
  await last.nth(6).fill('Dallas');
  await page.click('#finalizeBtn');
  ok(/Finalized 4 contacts across 4 unique/.test(await text(page, '#finalizeStatus')), 'finalize works on AI rows as on layout rows', await text(page, '#finalizeStatus'));
  await generate(page, 'North Dallas');
  const gen = await statusOf(page, 'genStatus');
  ok(/saved with 4 drafts and 5 properties\./.test(gen.text), 'project and five property records saved', gen);

  const t = await tables(4380);
  const g = t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy');
  const data = parse(g, 'dataJson');
  ok(data.sf && data.rate && data.yearbuilt === '2001' && data.owner === 'Granite Holdings LLC' && data.propmanager === 'Acme Management' && data.brokerphone, 'the other details are stored under the Market Survey field names', data);
  const src = parse(g, 'sourceJson');
  ok(src.kind === 'ai-document' && src.file === 'blocks.pdf' && src.page === 1, 'the record says which file and page it was read from', src);
  eq(parse(t.OutreachProperties.find(e => e.address === '77 Hand St'), 'sourceJson').kind, 'manual', 'the hand-added property is marked as such');
  ok(t.OutreachProperties.some(e => e.address === '42 Lake Rd'), 'the property without a contact is stored too');

  // The list survives a reload with what rides along, and a re-send does not duplicate records.
  const ids = t.OutreachProperties.map(e => e.rowKey).sort();
  await page.reload();
  await page.waitForFunction(() => document.getElementById('signInBtn').textContent === 'ben');
  ok(await page.locator('#reviewStored').isVisible(), 'after a reload the kept details are still with the list');
  await ensureTemplate(page);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with 4 drafts and 5 properties/.test(document.getElementById('genStatus').textContent));
  const t2 = await tables(4380);
  eq(t2.OutreachProperties.map(e => e.rowKey).sort(), ids, 'after a reload a re-send keeps the same five records');
  eq(parse(t2.OutreachProperties.find(e => e.address === '5700 Granite Pkwy'), 'dataJson'), data, 'and their details');

  // Start over clears the AI option too.
  await page.click('#startOverBtn');
  ok(!(await page.locator('#aiResult').isVisible()) && /Click to choose/.test(await text(page, '#aiText')), 'Start over clears the AI option');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Refusals the reader gives are shown as they are.
  const s2 = await open(4380, { signedIn: 'ben@tsgtest.com' });
  await aiRead(s2.page, path.join(FX, 'not-a-pdf.pdf'));
  ok(/not a valid \.pdf file/.test(await text(s2.page, '#aiStatus')), 'a file that is not what its name says is refused with a reason', await text(s2.page, '#aiStatus'));
  const odd = path.join(TMP, 'notes.docx');
  fs.writeFileSync(odd, 'x');
  await s2.page.setInputFiles('#aiInput', odd);
  ok(/Choose a PDF, an image, an Excel file/.test(await text(s2.page, '#aiStatus')), 'an unsupported kind of file is refused before anything is sent');
  eq(s2.errors, [], 'no script errors on refusals');
  await s2.close();

  // Cancelled sign-in: nothing is sent.
  const s3 = await open(4380, {});
  await aiRead(s3.page, path.join(FX, 'blocks.pdf'));
  ok(/Sign in with your work Microsoft account/.test(await text(s3.page, '#aiStatus')), 'without the sign-in the AI reader explains what is needed');
  await s3.close();
}

async function aiSheet() {
  console.log('Read any report with AI: a spreadsheet');
  await reset(4380);
  const s = await open(4380, { signedIn: 'cy@tsgtest.com' });
  const { page } = s;
  const p = sheetFile('odd-list.xlsx', [
    ['Broker export 2026'],
    [],
    ['Called', 'Where', 'Town', 'State', 'Zip', 'Their shop', 'Who to call', 'Reach them at', 'How big', 'What they want per foot', 'Internal Ref'],
    ['Elm Plaza', '10 Elm St', 'Dallas', 'TX', '75201', 'JLL', 'Dana Cruz', 'dana@jll.example', '4,200', '$31.00', 'R-17'],
    ['Oak Court', '20 Oak Ln', 'Plano', 'TX', '75024', 'CBRE', 'Lee Wong, SIOR', 'lee@cbre.example', '9,000', '$27.50', ''],
    [null, null, null, null, null, null, null, null, null, null, 'orphan'],
  ]);
  await aiRead(page, p);
  eq(await text(page, '#aiStatus'), '', 'spreadsheet: no error');
  const rows = await reviewRows(page);
  eq(rows.length, 2, 'spreadsheet: two properties (the row without an address left out)');
  eq(rows[0], ['10 Elm St', 'Elm Plaza', 'JLL', 'Dana', 'Cruz', 'dana@jll.example', 'Dallas', 'TX', '75201'], 'spreadsheet: unfamiliar column titles allocated to the nine columns');
  eq(rows[1].slice(3, 5), ['Lee', 'Wong'], 'spreadsheet: a designation after the name is dropped');
  ok(/1 row without an address was left out/.test(await text(page, '#aiResultDetail')), 'spreadsheet: the skipped row is reported', await text(page, '#aiResultDetail'));
  await page.click('#finalizeBtn');
  await generate(page, 'Sheet project');
  ok(/saved with 2 drafts and 2 properties/.test(await text(page, '#genStatus')), 'spreadsheet: project and records saved', await text(page, '#genStatus'));
  const t = await tables(4380);
  const e = t.OutreachProperties.find(x => x.address === '10 Elm St');
  const data = parse(e, 'dataJson'), extra = parse(e, 'extraJson');
  ok(data.sf && data.rate, 'spreadsheet: size and rate stored as details', data);
  eq(extra, { 'Internal Ref': 'R-17' }, 'spreadsheet: a column that matches no field is kept under its own title');
  eq(parse(e, 'sourceJson').kind, 'ai-sheet', 'spreadsheet: source recorded');
  eq(s.errors, [], 'spreadsheet: no script errors');
  await s.close();

  // The legacy Excel option stores what it reads, too.
  await reset(4380);
  const s2 = await open(4380, { signedIn: 'cy@tsgtest.com' });
  await s2.page.click('#contactCard .option[data-smode="xlsx"] .option-title');
  await s2.page.setInputFiles('#excelInput', sheetFile('plain.xlsx', [
    ['Email', 'First Name', 'Property Address', 'City'],
    ['amy@broker.example', 'Amy', '10 Elm St', 'Dallas'],
    ['raj@lease.example', 'Raj', '99 Pine Rd', 'Plano'],
  ]));
  await s2.page.waitForFunction(() => /Loaded/.test(document.getElementById('excelStatus').textContent));
  await generate(s2.page, 'Plain Excel');
  ok(/saved with 2 drafts and 2 properties/.test(await text(s2.page, '#genStatus')), 'Excel option: records saved at generate', await text(s2.page, '#genStatus'));
  const t2 = await tables(4380);
  eq(parse(t2.OutreachProperties.find(x => x.address === '99 Pine Rd'), 'sourceJson').kind, 'excel', 'Excel option: source recorded');
  eq(s2.errors, [], 'Excel option: no script errors');
  await s2.close();
}

async function readerNotSetUp() {
  console.log('Where the report reader is not set up');
  await reset(4381);
  const s = await open(4381, { signedIn: 'dee@tsgtest.com' });
  const { page } = s;
  await page.click('#contactCard .option[data-smode="ai"] .option-title');
  ok(await page.locator('#aiSetupNote').isVisible(), 'the AI option says documents cannot be read here yet');
  await aiRead(page, path.join(FX, 'blocks.pdf'));
  ok(/not set up yet/.test(await text(page, '#aiStatus')), 'reading a document explains the reader is not set up', await text(page, '#aiStatus'));
  await page.click('#contactCard .option[data-smode="pdf"] .option-title');
  await layoutExtract(page, 'blocks.pdf', 4);
  ok(!(await page.locator('#pdfAiOffer').isVisible()), 'the AI reader is not offered where it is not set up');
  await layoutExtract(page, 'layout.pdf', 3);
  eq((await reviewRows(page)).length, 3, 'the PDF extractor works as before');
  await page.click('#finalizeBtn');
  await generate(page, 'No reader');
  ok(/saved with 2 drafts and 3 properties/.test(await text(page, '#genStatus')), 'projects and records still save', await text(page, '#genStatus'));
  // A spreadsheet with ordinary titles is read by rule, without AI.
  await aiRead(page, sheetFile('rules.xlsx', [
    ['Property Address', 'City', 'State', 'Zip', 'Leasing Company', 'Contact First Name', 'Contact Last Name', 'Email'],
    ['5 Rule Rd', 'Austin', 'TX', '78701', 'Kidder', 'Sam', 'Poe', 'sam@kidder.example'],
  ]));
  eq((await reviewRows(page))[0], ['5 Rule Rd', '', 'Kidder', 'Sam', 'Poe', 'sam@kidder.example', 'Austin', 'TX', '78701'], 'a spreadsheet with ordinary titles is still read');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

async function propertyData() {
  console.log('Project Follow-up: saved projects and property data');
  await reset(4380);
  // Ben reads a report and saves a project.
  let s = await open(4380, { signedIn: 'ben@tsgtest.com' });
  await aiRead(s.page, path.join(FX, 'blocks.pdf'));
  await s.page.click('#finalizeBtn');
  await generate(s.page, 'North Dallas');
  ok(/4 properties/.test(await text(s.page, '#genStatus')), 'setup: project saved', await text(s.page, '#genStatus'));
  const benPage = s.page, benSession = s;

  // Someone else opens Project Follow-up.
  s = await open(4380, { login: 'eve@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  await page.waitForFunction(() => /Sign in/.test(document.getElementById('projectsStatus').textContent));
  ok(/Sign in \(top of the page\) to see saved projects/.test(await text(page, '#projectsStatus')), 'signed out: asked to sign in, no project shown');
  eq(await page.locator('#projectsList .result-row').count(), 0, 'signed out: the list is empty');
  await page.click('#signInBtn');
  await page.waitForFunction(() => /No projects saved under your account/.test(document.getElementById('projectsStatus').textContent));
  ok(true, 'signed in: own list is empty for someone who has not saved a project');
  await page.check('#showAllProjects');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(/4 properties on file/.test(await text(page, '#projectsList')), 'the project shows how many properties are on file', await text(page, '#projectsList'));

  // The records are the team's: a different person opens and corrects them.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(() => document.querySelectorAll('#propsList .pd-item').length === 4);
  ok(/North Dallas/.test(await text(page, '#propsProjectName')), 'Property data opens for the project');
  ok(/4 properties on file/.test(await text(page, '#propsCount')), 'four properties listed');
  const first = page.locator('#propsList .pd-item').first();
  ok(/5700 Granite Pkwy, Plano, TX 75024/.test(await first.locator('summary').innerText()), 'a property is listed by its full address', await first.locator('summary').innerText());
  await first.locator('summary').click();
  const field = key => first.locator(`[data-key="${key}"]`);
  eq(await field('yearbuilt').inputValue(), '2001', 'a stored detail is shown');
  eq(await field('email').inputValue(), 'jane.smith@cushwake.example', 'the outreach columns are shown');
  ok(/Report read with AI — blocks\.pdf, page 1\..*by ben@tsgtest\.com/.test(await first.locator('.pd-source').innerText()), 'the source line says where and who', await first.locator('.pd-source').innerText());
  await shot(page, 'followup-property-data');

  await field('rate').fill('41.25');
  await field('rate').blur();
  await page.waitForFunction(() => /Saved/.test(document.querySelector('#propsList .pd-item .note-save').textContent));
  ok(/^\$?41\.25/.test(await field('rate').inputValue()), 'a corrected value is saved and shown as stored', await field('rate').inputValue());
  ok(/edited/.test(await first.locator('.pd-field', { has: page.locator('[data-key="rate"]') }).locator('.pd-mark').innerText()), 'the corrected value is marked as edited');

  // Two quick edits in a row both land.
  await field('firstName').fill('Janet');
  await field('lastName').fill('Smythe');
  await field('lastName').blur();
  await page.waitForFunction(() => /Janet Smythe/.test(document.querySelector('#propsList .pd-item summary').textContent));
  ok(true, 'the summary line follows an edit to the outreach columns');

  // A detail the report did not have.
  await first.locator('.pd-add select').selectOption('zoning');
  await field('zoning').fill('PD-64');
  await field('zoning').blur();
  await page.waitForFunction(() => /Saved/.test(document.querySelector('#propsList .pd-item .note-save').textContent) && document.querySelector('#propsList .pd-item [data-key="zoning"]').closest('.pd-field').querySelector('.pd-mark').textContent === 'edited');
  let t = await tables(4380);
  let g = t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy');
  const data = parse(g, 'dataJson'), meta = parse(g, 'metaJson'), row = parse(g, 'rowJson');
  ok(/41\.25/.test(data.rate) && data.zoning === 'PD-64' && row.firstName === 'Janet' && row.lastName === 'Smythe', 'the corrections are in the stored record', { data, row });
  ok(meta.rate && meta.rate.by === 'eve@tsgtest.com' && meta.zoning && meta.firstName && meta.lastName, 'each correction records who made it', meta);
  ok(/Last corrected .* by eve@tsgtest\.com/.test(await first.locator('.pd-source').innerText()), 'the source line shows the last correction');

  // Search narrows the list.
  await page.fill('#propsSearch', 'oak');
  eq(await page.locator('#propsList .pd-item').count(), 1, 'search narrows the list');
  await page.fill('#propsSearch', 'zzz');
  ok(/No properties match/.test(await text(page, '#propsCount')), 'search with no match says so');
  await page.fill('#propsSearch', '');

  // Ben sends the list again: the corrections stay.
  await benPage.click('#generateBtn');
  await benPage.waitForFunction(() => /updated with 3 drafts and 4 properties/.test(document.getElementById('genStatus').textContent));
  t = await tables(4380);
  g = t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy');
  ok(/41\.25/.test(parse(g, 'dataJson').rate) && parse(g, 'rowJson').firstName === 'Janet' && parse(g, 'dataJson').zoning === 'PD-64', 'a re-send does not overwrite corrected values', { data: parse(g, 'dataJson'), row: parse(g, 'rowJson') });
  ok(parse(g, 'dataJson').yearbuilt === '2001', 'and keeps the rest');
  await benSession.close();

  // Refresh shows the stored state; Close hides the card.
  await page.click('#propsReloadBtn');
  await page.waitForFunction(() => document.querySelectorAll('#propsList .pd-item').length === 4);
  await page.locator('#propsList .pd-item').first().locator('summary').click();
  ok(/41\.25/.test(await page.locator('#propsList .pd-item').first().locator('[data-key="rate"]').inputValue()), 'after Refresh the corrected value is shown');
  await page.click('#propsCloseBtn');
  ok(!(await page.locator('#propsCard').isVisible()), 'Close hides the card');

  // Deleting the project removes its records and closes the card.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(() => document.querySelectorAll('#propsList .pd-item').length === 4);
  await page.click('#projectsList .proj-del');
  await page.click('#projectsList .proj-del');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 0);
  ok(!(await page.locator('#propsCard').isVisible()), 'deleting the project closes its Property data');
  t = await tables(4380);
  eq((t.OutreachProperties || []).length, 0, 'deleting the project removes its property records');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // A project saved before records existed.
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=old@tsgtest.com')).json()).token;
  await fetch(base(4380) + '/api/projects', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: JSON.stringify({ name: 'Older project', subjects: ['1 A St'], drafts: [{ email: 'a@b.example', name: 'A', subject: '1 A St' }] }) });
  const s4 = await open(4380, { signedIn: 'old@tsgtest.com', hash: '#/followup' });
  await s4.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(!/on file/.test(await text(s4.page, '#projectsList')), 'a project without records shows no count');
  await s4.page.click('#projectsList .proj-data');
  await s4.page.waitForFunction(() => /No properties are on file/.test(document.getElementById('propsStatus').textContent));
  ok(true, 'and its Property data explains why it is empty');
  // The response report still opens the project (sign-in carried on that call too).
  await s4.page.selectOption('#respProject', { index: 1 });
  ok(await s4.page.locator('#respFetchBtn').isEnabled(), 'the response report is ready for a signed-in person');
  eq(s4.errors, [], 'no script errors');
  await s4.close();
}

async function replies() {
  console.log('Project Follow-up: reading replies with AI');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'North Dallas', subjects: ['5700 Granite Pkwy, 1 Main St', '42 Lake Rd', '77 Hand St'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' },
    { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' },
    { email: 'ann@cbre.example', name: 'Ann', subject: '77 Hand St' },
  ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '42 Lake Rd', leasingCompany: 'Stream', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '77 Hand St', firstName: 'Ann', lastName: 'Lee', email: 'ann@cbre.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  let recs = (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const granitePid = recs.find(x => x.row.address === '5700 Granite Pkwy').pid;
  await call('PATCH', `/api/projects/${pr}/properties/${granitePid}`, { data: { rate: '$36.00/SF NNN' } });   // corrected by hand earlier

  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'Jane@CW.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '',
      body: { content: ['Hi,', '5700 Granite Pkwy: we have Suite 300 at 6,167 SF and Suite 450 at 2,100 SF available at $38.00/SF NNN. The landlord prefers a single tenant for the floor. The brochure is attached. Flyer: https://flyers.example/granite.pdf', '1 Main St: nothing available, the building is fully leased.', 'We also have 900 Oak Ave, Irving, TX 75038 with 20,000 SF available 2027-03-01.', 'The rate is $28.00/SF on the other one.', 'Thanks,', 'Jane'].join('\n') } },
    { id: 'm2', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: true, webLink: '', body: { content: 'See the attached flyer.\nAlso 88 Pine St, Frisco, TX 75034 has 1,000 SF available.' } },
    { id: 'm3', from: { emailAddress: { address: 'ann@cbre.example', name: 'Ann Lee' } }, subject: 'RE: 77 Hand St', receivedDateTime: '2026-12-03T11:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Yes, 2,500 SF available.' } },
    { id: 'm4', from: { emailAddress: { address: 'stranger@else.example', name: 'X' } }, subject: 'Lunch', receivedDateTime: '2026-12-03T12:00:00Z', hasAttachments: false, webLink: '', body: { content: 'hi' } },
  ];
  const sentToMonday = [];
  const openFollowup = async port => {
    const s = await open(port, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = route.request().url();
      if (/\/messages\/m2\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'flyer.pdf', isInline: false, size: 2000, contentBytes: fs.readFileSync(path.join(FX, 'flyer.pdf')).toString('base64') }, { name: 'terms.docx', isInline: false, size: 10, contentBytes: Buffer.from('PK\x03\x04 terms', 'latin1').toString('base64') }, { name: 'broken.png', isInline: false, size: 3, contentBytes: 'AAAA' }] } });
      if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
      return route.fulfill({ json: { value: messages } });
    });
    await s.context.route('**/api/monday/boards', route => route.fulfill({ json: { ok: true, workspaces: [], boards: [{ id: '77', name: 'Outreach board', groups: [] }] } }));
    await s.context.route('**/api/respond', route => {
      const body = JSON.parse(route.request().postData());
      sentToMonday.push(body);
      return route.fulfill({ json: { ok: true, boardId: '77', boardUrl: '', updated: body.replies.length, createdItems: 0, unmatched: [], results: [], failed: [] } });
    });
    return s;
  };

  const s = await openFollowup(4380);
  const { page } = s;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 3);
  eq(await statusOf(page, 'respStatus').then(x => x.text), '', 'replies are found as before (only the project\'s contacts)');
  eq(await page.locator('#respList .resp-read').count(), 3, 'each reply has a Read with AI button');
  const row = i => page.locator('#respList .result-row').nth(i);

  // One email, several properties.
  await row(0).locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row')[0].querySelectorAll('.rr-prop').length === 3, null, { timeout: 20000 });
  const card = (i, j) => row(i).locator('.rr-prop').nth(j);
  ok(/5700 Granite Pkwy, Plano, TX 75024/.test(await card(0, 0).locator('.rr-addr').innerText()), 'the first property has its own card');
  const g = card(0, 0);
  eq(await g.locator('.rr-val').count(), 4, 'its card lists the three values found for it, and its notes');
  eq(await g.locator('.rr-val', { hasText: 'SF Available' }).locator('textarea').inputValue(), 'Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', 'two suites are one property, a line each');
  const notes = g.locator('.rr-val', { hasText: 'Notes' });
  eq([await notes.locator('textarea').inputValue(), await notes.locator('input[type=checkbox]').isChecked()], ['The landlord prefers a single tenant for the floor.', true], 'the notes hold what no field does: no figures, and nothing about an attachment');
  eq(await text(page, '#respReadAllBtn'), 'Read all with AI', 'one button reads every reply');
  eq(await g.locator('.rr-status').inputValue(), 'affirmative', 'a status is suggested from the reply');
  ok(/we have Suite 300 at 6,167 SF/.test(await g.innerText()), 'each value shows the words it was taken from');
  const rate = g.locator('.rr-val', { hasText: 'Rate' });
  eq([await rate.locator('input[type=text]').inputValue(), await rate.locator('input[type=checkbox]').isChecked()], ['$38.00 + NNN', false], 'a value that would replace a hand correction is not ticked');
  ok(/On file: \$36\.00 \+ NNN — corrected by hand by ben@tsgtest\.com/.test(await g.innerText()), 'and says what is on file and who corrected it', await g.innerText());
  ok(await g.locator('.rr-val', { hasText: 'SF Available' }).locator('input[type=checkbox]').isChecked(), 'a new value found word for word is ticked');
  const mainSt = card(0, 1);
  eq([await mainSt.locator('.rr-status').inputValue(), await mainSt.locator('.rr-val').count()], ['non-affirmative', 0], 'the second property is non-affirmative and has none of the first one\'s values');
  const oak = card(0, 2);
  ok(/900 Oak Ave, Irving, TX 75038/.test(await oak.innerText()) && /Not on this project/.test(await oak.innerText()), 'a property the broker added is flagged as not on the list');
  ok(!(await oak.locator('.rr-new input').isChecked()), 'and is not added until ticked');
  ok(/Not assigned to a property/.test(await row(0).locator('.rr-unassigned').innerText()) && /\$28\.00/.test(await row(0).locator('.rr-unassigned').innerText()), 'a value with no clear owner is listed apart, not guessed');
  let t = await tables(4380);
  eq(t.OutreachProperties.length, 4, 'reading stores nothing');
  await shot(page, 'followup-reply-read');

  // Confirm and save.
  await rate.locator('input[type=checkbox]').check();
  await oak.locator('.rr-new input').check();
  await row(0).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelectorAll('#respList .result-row')[0].querySelector('.rr-msg.ok') || {}).textContent || ''));
  ok(/Saved ✓ 6 values to the property records, 1 property added\. The notes were copied to your note below\./.test(await row(0).locator('.rr-msg.ok').innerText()), 'saving says what was kept', await row(0).locator('.rr-msg.ok').innerText());
  eq(await row(0).locator('textarea.resp-note').inputValue(), 'The landlord prefers a single tenant for the floor.', 'the saved notes fill the empty note for Monday');
  await page.waitForFunction(() => /Saved/.test(document.querySelector('#respList .note-save[data-idx="0"]').textContent));
  t = await tables(4380);
  const rec = a => t.OutreachProperties.find(e => e.address === a);
  const gd = parse(rec('5700 Granite Pkwy'), 'dataJson'), gm = parse(rec('5700 Granite Pkwy'), 'metaJson');
  eq([gd.sf, gd.rate, gd.flyer, rec('5700 Granite Pkwy').status], ['Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', '$38.00 + NNN', 'https://flyers.example/granite.pdf', 'affirmative'], 'the first property holds its own values and status');
  eq([gd.notes, gm.notes.src, Object.values(JSON.parse((await tables(4380)).OutreachProjects[0].notesJson || '{}'))], ['The landlord prefers a single tenant for the floor.', 'reply', ['The landlord prefers a single tenant for the floor.']], 'the notes are on the record, and saved as the reply\'s note');
  eq([gm.rate.src, gm.rate.from, gm.rate.by], ['reply', 'jane@cw.example', 'ben@tsgtest.com'], 'each value records whose reply it came from and who saved it');
  eq([rec('1 Main St').status, parse(rec('1 Main St'), 'dataJson')], ['non-affirmative', {}], 'the second property got its status and none of the first one\'s values');
  const od = parse(rec('900 Oak Ave'), 'dataJson'), orow = parse(rec('900 Oak Ave'), 'rowJson');
  eq([od.sf, od.availdate, orow.email, orow.leasingCompany, parse(rec('900 Oak Ave'), 'sourceJson').kind], ['20,000 SF', '2027-03-01', 'jane@cw.example', 'C&W', 'reply'], 'the added property is created with its own values and the sender\'s contact');
  ok(/900 Oak Ave/.test(await row(0).locator('.result-meta .subj').first().innerText()), 'the added property joins the reply\'s addresses', await row(0).locator('.result-meta .subj').first().innerText());
  ok(/5 properties on file/.test(await text(page, '#projectsList')), 'the saved project\'s count follows');
  eq(await row(0).locator('.rr-val').count(), 0, 'after saving, nothing is left to confirm on that reply');

  // The rest in one go; an attached flyer is read with its reply.
  await page.click('#respReadAllBtn');
  await page.waitForFunction(() => /^Read 2 replies/.test(document.getElementById('respReadStatus').textContent), null, { timeout: 40000 });
  const lake = row(1).locator('.rr-prop', { hasText: '42 Lake Rd' }), pine = row(1).locator('.rr-prop', { hasText: '88 Pine St' });
  ok(/42 Lake Rd/.test(await lake.locator('.rr-addr').innerText()), 'the reply with a flyer is about its property');
  eq(await lake.locator('.rr-val').count(), 4, 'the flyer\'s values are read (size, rate, year built, parking)');
  ok(/terms\.docx was not read/.test(await row(1).innerText()), 'an attachment that is not a PDF or image is named as not read');

  // The attachments can be kept with a property: the flyer goes with the one it names.
  const keeps = c => c.locator('.rr-keep').evaluateAll(ls => ls.map(l => [l.textContent, l.querySelector('input').checked]));
  eq(await keeps(lake), [['Keep flyer.pdf with this property', true], ['Keep terms.docx with this property', false], ['Keep broken.png with this property', false]], 'a flyer is ticked for the property its text names; other attachments wait for a tick');
  eq((await keeps(pine)).map(k => k[1]), [false, false, false], 'and not for another property in the same reply');
  eq(await row(0).locator('.rr-keep').count(), 0, 'a reply with no attachments offers none');
  await lake.locator('.rr-keep', { hasText: 'terms.docx' }).locator('input').check();
  await lake.locator('.rr-keep', { hasText: 'broken.png' }).locator('input').check();
  const blobsNow = async () => (await fetch(base(4380) + '/mock/blobs')).json();
  eq((await blobsNow()).length, 0, 'nothing is stored before Save');
  await row(1).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelectorAll('#respList .result-row')[1].querySelector('.rr-msg.ok') || {}).textContent || ''));
  const savedMsg = await row(1).locator('.rr-msg.ok').innerText();
  ok(/Saved ✓ 4 values to the property records, 2 files kept\. Not saved: broken\.png was not kept: "broken\.png" is not a valid \.png file\./.test(savedMsg), 'saving keeps the ticked files and says which one could not be kept', savedMsg);
  ok(/flyer\.pdf is kept with this property ✓/.test(await lake.innerText()) && (await lake.locator('.rr-keep').count()) === 1, 'a kept file shows as kept; the one that failed can be tried again');
  t = await tables(4380);
  const lakeRec = t.OutreachProperties.find(e => e.address === '42 Lake Rd');
  const lakeFiles = JSON.parse(lakeRec.filesJson);
  eq(lakeFiles.map(f => [f.name, f.type, f.src, f.from, f.date, f.by]), [['flyer.pdf', 'application/pdf', 'reply', 'omar@stream.example', '2026-12-03T10:00:00Z', 'ben@tsgtest.com'], ['terms.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'reply', 'omar@stream.example', '2026-12-03T10:00:00Z', 'ben@tsgtest.com']], 'the record lists the files with whose reply they came with');
  eq((await blobsNow()).map(b => [b.name, b.size]), lakeFiles.map(f => [`${pr}/${lakeRec.rowKey}/${f.id}`, f.size]), 'the files themselves are in file storage, under the project and property');
  ok(!t.OutreachProperties.some(e => e.address === '88 Pine St'), 'a property that was not ticked gets nothing');
  eq(parse(t.OutreachProperties.find(e => e.address === '42 Lake Rd'), 'dataJson'), { sf: '3,000 SF', rate: '$24.00 + NNN', yearbuilt: '1999', parking: '5/1,000 SF' }, 'the flyer\'s values are on the property\'s record');

  // The Monday step: each address its own values; a reply that was not saved goes as before.
  await page.click('#respGoBtn');
  await page.waitForFunction(() => /Updated/.test(document.getElementById('respGoStatus').textContent));
  const sent = sentToMonday.flatMap(b => b.replies);
  const m1 = sent.find(r => r.fromEmail === 'jane@cw.example'), m2 = sent.find(r => r.fromEmail === 'omar@stream.example'), m3 = sent.find(r => r.fromEmail === 'ann@cbre.example');
  eq(m1.fields, { '5700 granite pkwy': { squareFootage: 'Suite 300 | 6,167 SF; Suite 450 | 2,100 SF', flyerLink: 'https://flyers.example/granite.pdf' }, '1 main st': { squareFootage: '', flyerLink: '' }, '900 oak ave': { squareFootage: '20,000 SF', flyerLink: '' } }, 'Monday gets each address its own square footage and flyer link');
  eq(m1.addresses, ['5700 Granite Pkwy', '1 Main St', '900 Oak Ave'], 'and a row for the added property');
  eq([m1.note, m2.note], ['The landlord prefers a single tenant for the floor.', ''], 'the notes go to the Monday Notes column; a reply without notes sends none');
  eq(m2.fields, { '42 lake rd': { squareFootage: '3,000 SF', flyerLink: '' } }, 'the flyer reply likewise');
  ok(m3 && m3.fields === undefined && m3.addresses.length === 1, 'a reply read but not saved goes to Monday exactly as before', m3 && Object.keys(m3));

  // Property data shows where a value came from, and the status.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(() => document.querySelectorAll('#propsList .pd-item').length === 5);
  ok(/Non-affirmative/.test(await page.locator('#propsList .pd-item', { hasText: '1 Main St' }).locator('summary').innerText()), 'the status shows on the property');
  const gi = page.locator('#propsList .pd-item', { hasText: '5700 Granite Pkwy' });
  await gi.locator('summary').click();
  const mark = gi.locator('.pd-field', { has: page.locator('[data-key="rate"]') }).locator('.pd-mark');
  eq([await mark.innerText(), /From the reply of jane@cw\.example/.test(await mark.getAttribute('title'))], ['from a reply', true], 'a value from a reply says so, and whose');
  await gi.locator('select[data-key="status"]').selectOption('possible');
  await page.waitForFunction(() => /Saved/.test(document.querySelector('#propsList .pd-item[open] .note-save').textContent));
  t = await tables(4380);
  eq(t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy').status, 'possible', 'the status can be set by hand in Property data');

  // Files in Property data: what a reply left, and what is attached by hand.
  const li = page.locator('#propsList .pd-item', { hasText: '42 Lake Rd' });
  ok(/— 2 files/.test(await li.locator('summary').innerText()), 'the property shows how many files it holds', await li.locator('summary').innerText());
  await li.locator('summary').click();
  const fileLine = name => li.locator('.pd-file', { hasText: name });
  ok(/from the reply of omar@stream\.example received/.test(await fileLine('flyer.pdf').innerText()), 'a file says whose reply it came with', await fileLine('flyer.pdf').innerText());
  const [dl] = await Promise.all([page.waitForEvent('download'), fileLine('flyer.pdf').locator('.pd-file-name').click()]);
  const dlPath = path.join(TMP, 'dl-flyer.pdf');
  await dl.saveAs(dlPath);
  eq([dl.suggestedFilename(), fs.readFileSync(dlPath).equals(fs.readFileSync(path.join(FX, 'flyer.pdf')))], ['flyer.pdf', true], 'a kept file downloads byte for byte');
  const png = Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), Buffer.alloc(2000, 5)]);
  await li.locator('.pd-file-input').setInputFiles([
    { name: 'Site photo.png', mimeType: 'image/png', buffer: png },
    { name: 'page.html', mimeType: 'text/html', buffer: Buffer.from('<p>x</p>') },
    { name: 'flyer-copy.pdf', mimeType: 'application/pdf', buffer: fs.readFileSync(path.join(FX, 'flyer.pdf')) },
  ]);
  await li.locator('.pd-foot .note-save', { hasText: 'Kept ✓' }).waitFor();
  const attachMsg = await li.locator('.pd-foot .note-save').innerText();
  ok(/Kept ✓ 1 file\. page\.html is not a kind of file that is kept\. flyer-copy\.pdf is already kept with this property\./.test(attachMsg), 'a file is attached by hand; one of the wrong kind and one already there are named', attachMsg);
  ok(/attached by ben@tsgtest\.com on/.test(await fileLine('Site photo.png').innerText()) && /— 3 files/.test(await li.locator('summary').innerText()), 'the attached file is listed with who attached it');
  await fileLine('terms.docx').locator('.pd-file-del').click();
  eq(await li.locator('.pd-file').count(), 3, 'removing a file asks first');
  await fileLine('terms.docx').locator('.pd-file-del').click();
  await li.locator('.pd-foot .note-save', { hasText: 'Removed terms.docx.' }).waitFor();
  eq(await li.locator('.pd-file').count(), 2, 'and then removes it');
  t = await tables(4380);
  eq([JSON.parse(t.OutreachProperties.find(e => e.address === '42 Lake Rd').filesJson).map(f => f.name), (await blobsNow()).length], [['flyer.pdf', 'Site photo.png'], 2], 'removed from the record and from file storage');
  await shot(page, 'followup-property-files');
  await shot(page, 'followup-reply-saved');

  // Reading the same reply again: the hand-set status is kept, nothing else is new.
  await row(0).locator('.resp-read').click();
  await page.waitForFunction(() => /already on file/.test(document.querySelectorAll('#respList .result-row')[0].querySelector('.rr').textContent), null, { timeout: 20000 });
  eq([await card(0, 0).locator('.rr-val').count(), await card(0, 0).locator('.rr-status').inputValue()], [0, 'possible'], 'reading again offers nothing already on file and keeps a status set by hand');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Where the reply reader is not set up, the response report is as it was.
  await reset(4381);
  const tok2 = (await (await fetch(base(4381) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const pr2 = (await (await fetch(base(4381) + '/api/projects', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok2 }, body: JSON.stringify({ name: 'Plain', subjects: ['77 Hand St'], drafts: [{ email: 'ann@cbre.example', name: 'Ann', subject: '77 Hand St' }] }) })).json()).id;
  sentToMonday.length = 0;
  const s2 = await openFollowup(4381);
  await s2.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s2.page.selectOption('#respProject', pr2);
  await s2.page.click('#respFetchBtn');
  await s2.page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1);
  eq([await s2.page.locator('#respList .resp-read').count(), await s2.page.locator('#respReadAllBtn').isVisible()], [0, false], 'no Read with AI where the reader is not set up');
  await s2.page.click('#respGoBtn');
  await s2.page.waitForFunction(() => /Updated/.test(document.getElementById('respGoStatus').textContent));
  eq(Object.keys(sentToMonday[0].replies[0]).includes('fields'), false, 'and Monday gets what it got before');
  eq(s2.errors, [], 'no script errors');
  await s2.close();
}

async function collectFromMailbox() {
  console.log('Project Follow-up: collect from my mailbox');
  await reset(4380);
  const person = (address, name) => ({ emailAddress: { address, name } });
  const msg = (id, from, subject, when, body, more) => Object.assign({ id, from, subject, receivedDateTime: when, hasAttachments: false, isDraft: false, body: { content: body } }, more);
  const jane = person('Jane@CW.example', 'Jane Smith'), omar = person('omar@stream.example', 'Omar Reyes');
  const mailbox = [
    msg('c2', omar, 'Options near Legacy', '2026-12-03T10:00:00Z', 'Hi,\nFor your Plano search:\n42 Lake Rd, Frisco, TX 75034 has 9,000 SF available at $31.00/SF NNN.\nThanks,\nOmar', { folder: 'plano-id' }),
    msg('c3', person('stranger@else.example', 'Sam Else'), 'Lunch on Friday', '2026-12-03T09:00:00Z', 'Are you free?'),
    msg('c1', jane, 'RE: Tenant requirement', '2026-12-02T15:00:00Z', 'Hi,\n5700 Granite Parkway: we have Suite 300 at 6,167 SF available at $38.00/SF NNN.\nThanks,\nJane', { folder: 'plano-id' }),
    msg('c4', person('ben@tsgtest.com', 'Ben'), 'Tenant requirement', '2026-12-02T09:00:00Z', 'Is anything available at 5700 Granite Pkwy in Plano?'),
    msg('c7', person('', ''), 'Half-written about Plano', '2026-12-01T12:00:00Z', 'Plano', { isDraft: true }),
    msg('c5', person('ann@cbre.example', 'Ann Lee'), 'Newsletter: the Plano office market', '2026-12-01T08:00:00Z', 'Our quarterly report.'),
    msg('c1b', jane, 'Tenant requirement', '2026-11-28T15:00:00Z', 'Let me check on 5700 Granite Pkwy and come back to you.'),
    msg('c6', jane, 'Plano last quarter', '2026-10-01T15:00:00Z', 'Old news about Plano.'),
  ];
  const asked = [];
  const openFollowup = async () => {
    const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = decodeURIComponent(route.request().url());
      asked.push(u);
      if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
      if (/\/mailFolders\/inbox-id\/childFolders/.test(u)) return route.fulfill({ json: { value: [{ id: 'plano-id', displayName: 'Plano search' }] } });
      if (/\/mailFolders\?/.test(u)) return route.fulfill({ json: { value: [{ id: 'inbox-id', displayName: 'Inbox', childFolderCount: 1 }, { id: 'sent-id', displayName: 'Sent Items', childFolderCount: 0 }] } });
      const folder = (/\/mailFolders\/([^/]+)\/messages/.exec(u) || [])[1];
      const ge = (/receivedDateTime ge (\S+?)(?:&| |$)/.exec(u) || [])[1], le = (/receivedDateTime le (\S+?)(?:&| |$)/.exec(u) || [])[1];
      return route.fulfill({ json: { value: mailbox.filter(m => (!folder || m.folder === folder) && (!ge || m.receivedDateTime >= ge) && (!le || m.receivedDateTime <= le)) } });
    });
    await s.context.route('**/api/monday/boards', route => route.fulfill({ json: { ok: true, workspaces: [], boards: [{ id: '77', name: 'Outreach board', groups: [] }] } }));
    return s;
  };
  const s = await openFollowup();
  const { page } = s;
  const rowsOf = sel => page.locator(sel + ' .result-row');
  const search = async () => {
    await page.click('#collectSearchBtn');
    await page.waitForFunction(() => !document.getElementById('collectSearchBtn').disabled);
  };
  const saved = n => page.waitForFunction(k => document.querySelectorAll('#respList .result-row').length === k && document.getElementById('respFound').style.display === 'block', n, { timeout: 15000 });

  ok(!(await page.locator('#collectCard').isVisible()), 'the collect card stays out of the way until asked for');
  await page.click('#collectOpenBtn');
  await page.waitForFunction(() => document.querySelectorAll('#collectFolder option').length === 4);
  eq(await page.$$eval('#collectFolder option', os => os.map(o => o.textContent)), ['All folders', 'Inbox', 'Inbox / Plano search', 'Sent Items'], 'the person\'s Outlook folders are offered');
  ok(/^\d{4}-\d{2}-\d{2}$/.test(await page.inputValue('#collectFrom')) && (await page.inputValue('#collectTo')) > (await page.inputValue('#collectFrom')), 'the dates start at the last 30 days');

  // A search by words and by a typed list of addresses.
  await page.fill('#collectFrom', '');
  await search();
  eq((await statusOf(page, 'collectStatus')).cls, 'status error', 'a date to look from is required');
  await page.fill('#collectFrom', '2026-11-15');
  await page.fill('#collectTo', '2026-12-05');
  await page.fill('#collectWords', 'Plano, legacy');
  await page.fill('#collectProps', '5700 Granite Pkwy, Plano, TX 75024\n5700 granite pkwy\n');
  await search();
  await page.waitForFunction(() => document.getElementById('collectFound').style.display === 'block');
  const filter = asked.filter(u => /\/me\/messages\?/.test(u)).pop();
  ok(/receivedDateTime ge 2026-11-1\dT\d\d:00:00Z and receivedDateTime le 2026-12-0\dT\d\d:59:59Z/.test(filter), 'the mailbox is asked for the date range only', filter);
  eq(await rowsOf('#collectList').count(), 3, 'emails that have a word or mention a listed address are found; own mail, drafts and the rest are not');
  ok(/^3 email threads from 3 senders, out of 7 emails looked through\. Untick/.test(await text(page, '#collectSummary')), 'the summary says what was looked through', await text(page, '#collectSummary'));
  const crow = i => rowsOf('#collectList').nth(i);
  ok(/Omar Reyes/.test(await crow(0).innerText()) && /Options near Legacy/.test(await crow(0).innerText()), 'newest first');
  const janeRow = await crow(1).innerText();
  ok(/Jane Smith/.test(janeRow) && /2 emails in this thread/.test(janeRow) && /\nTenant requirement\n/.test(janeRow), 'a reply and the email before it are one thread, under its subject', janeRow);
  ok(/Mentions 5700 Granite Pkwy/.test(janeRow), 'an address is found although the email spells it "Parkway"');
  eq(await text(page, '#collectTicked'), '3 ticked', 'everything found starts ticked');
  let t = await tables(4380);
  eq([(t.OutreachProjects || []).length, (t.OutreachProperties || []).length], [0, 0], 'searching saves nothing');
  await shot(page, 'followup-collect-found');

  // Untick what does not belong, then save.
  await crow(2).locator('input[type=checkbox]').uncheck();
  eq(await text(page, '#collectTicked'), '2 ticked', 'an email can be left out');
  await page.click('#collectSaveBtn');
  eq((await statusOf(page, 'collectSaveStatus')).text, 'Enter a project name.', 'a new project needs a name');
  await page.fill('#collectName', 'Plano search');
  await page.click('#collectSaveBtn');
  await saved(2);
  ok(/Project “Plano search” saved with 2 email threads and 1 property\. Its emails are listed in the response report below\./.test((await statusOf(page, 'collectSaveStatus')).text), 'saving says what was kept', (await statusOf(page, 'collectSaveStatus')).text);
  t = await tables(4380);
  const pe = t.OutreachProjects[0];
  eq([pe.name, pe.owner, pe.collected, pe.draftCount, JSON.parse(pe.draftsJson).map(d => [d.email, d.name, d.subject])],
    ['Plano search', 'ben@tsgtest.com', true, 2, [['omar@stream.example', 'Omar Reyes', 'Options near Legacy'], ['jane@cw.example', 'Jane Smith', 'Tenant requirement']]], 'the project holds one thread per sender and subject');
  ok(!/available|Thanks/.test(JSON.stringify(pe)), 'the emails themselves are not stored');
  eq(parse(pe, 'collectJson').words, 'Plano, legacy', 'with where and when it was looked for');
  eq([t.OutreachProperties.length, parse(t.OutreachProperties[0], 'rowJson'), parse(t.OutreachProperties[0], 'sourceJson').kind],
    [1, { address: '5700 Granite Pkwy', propertyName: '', leasingCompany: '', firstName: '', lastName: '', email: '', city: 'Plano', state: 'TX', zip: '75024' }, 'manual'], 'the typed list becomes property records, an address given twice once');
  ok(/2 email threads collected from the mailbox — 1 property on file/.test(await text(page, '#projectsList')), 'Saved projects shows it as collected', await text(page, '#projectsList'));
  eq(await page.inputValue('#respProject'), pe.rowKey, 'the response report opens on the new project');

  // The same report as any project.
  const row = i => rowsOf('#respList').nth(i);
  ok(/Omar Reyes/.test(await row(0).innerText()) && /\(no address matched\)/.test(await row(0).innerText()), 'an email about no listed property says so');
  ok(/5700 Granite Pkwy/.test(await row(1).locator('.result-meta .subj').first().innerText()), 'an email is matched to the listed property it mentions');
  await row(1).locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row')[1].querySelectorAll('.rr-prop').length === 1, null, { timeout: 20000 });
  ok(/5700 Granite Pkwy, Plano, TX 75024/.test(await row(1).locator('.rr-addr').innerText()) && (await row(1).locator('.rr-new').count()) === 0, 'Read with AI sorts the reply under the listed property');
  await row(1).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelectorAll('#respList .result-row')[1].querySelector('.rr-msg.ok') || {}).textContent || ''));
  await row(0).locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row')[0].querySelectorAll('.rr-prop').length === 1, null, { timeout: 20000 });
  const lake = row(0).locator('.rr-prop');
  ok(/Not on this project’s list/.test(await lake.innerText()) && !(await lake.locator('.rr-new input').isChecked()), 'with a list on file, a property outside it waits for a tick');
  await lake.locator('.rr-new input').check();
  await row(0).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelectorAll('#respList .result-row')[0].querySelector('.rr-msg.ok') || {}).textContent || ''));
  t = await tables(4380);
  const rec = a => t.OutreachProperties.find(e => e.address === a);
  eq([parse(rec('5700 Granite Pkwy'), 'dataJson').rate, rec('5700 Granite Pkwy').status], ['$38.00 + NNN', 'affirmative'], 'the values go to the listed property');
  const lr = parse(rec('42 Lake Rd'), 'rowJson');
  eq([lr.email, lr.firstName, lr.lastName, lr.city, parse(rec('42 Lake Rd'), 'dataJson').sf], ['omar@stream.example', 'Omar', 'Reyes', 'Frisco', '9,000 SF'], 'a property found in a reply takes the sender as its contact');
  ok(/42 Lake Rd/.test(await row(0).locator('.result-meta .subj').first().innerText()), 'and joins that reply\'s addresses');

  // More emails for the same project, later.
  await page.selectOption('#collectTarget', pe.rowKey);
  ok(!(await page.locator('#collectNameField').isVisible()) && /^Add the ticked emails/.test(await text(page, '#collectSaveBtn')), 'a collected project can be added to; no name is asked for');
  eq(await page.$$eval('#collectTarget option', os => os.map(o => o.textContent)), ['A new project', 'Add to: Plano search (2 threads)'], 'only collected projects are offered');
  await page.fill('#collectFrom', '2026-09-15');
  await page.fill('#collectWords', 'newsletter, legacy, last quarter');
  await page.fill('#collectProps', '5700 Granite Pkwy\n1 Main St, Dallas');
  await search();
  await page.waitForFunction(() => document.querySelectorAll('#collectList .result-row').length === 4);
  await rowsOf('#collectList').nth(3).locator('input[type=checkbox]').uncheck();     // "Plano last quarter" mentions nothing wanted
  await page.click('#collectSaveBtn');
  await saved(3);
  ok(/1 email thread added to the project \(2 were already in it\) and 1 property added\./.test((await statusOf(page, 'collectSaveStatus')).text), 'adding says what was new', (await statusOf(page, 'collectSaveStatus')).text);
  t = await tables(4380);
  eq([t.OutreachProjects.length, t.OutreachProjects[0].draftCount, parse(t.OutreachProjects[0], 'collectJson').since.slice(0, 7), t.OutreachProperties.length, parse(rec('5700 Granite Pkwy'), 'dataJson').rate],
    [1, 3, '2026-09', 3, '$38.00 + NNN'], 'the project grows; what was on file is untouched');
  ok(/Ann Lee/.test(await text(page, '#respList')) && !/Plano last quarter/.test(await text(page, '#respList')), 'the report lists the project\'s threads only, not everything from its senders');
  await s.close();

  // A folder, no words, no list: everything in it is a candidate, and so is every property found.
  const s2 = await openFollowup();
  const p2 = s2.page;
  await p2.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await p2.click('#collectOpenBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#collectFolder option').length === 4);
  await p2.selectOption('#collectFolder', 'plano-id');
  await p2.fill('#collectFrom', '2026-11-15');
  await p2.fill('#collectTo', '2026-12-05');
  await p2.fill('#collectName', 'Folder only');
  await p2.click('#collectSearchBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#collectList .result-row').length === 2);
  ok(asked.some(u => /\/me\/mailFolders\/plano-id\/messages\?/.test(u)), 'a chosen folder is the only one searched');
  await p2.click('#collectSaveBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && document.getElementById('respFound').style.display === 'block', null, { timeout: 15000 });
  const r2 = i => p2.locator('#respList .result-row').nth(i);
  await r2(0).locator('.resp-read').click();
  await p2.waitForFunction(() => document.querySelectorAll('#respList .result-row')[0].querySelectorAll('.rr-prop').length === 1, null, { timeout: 20000 });
  ok(/Not on file yet — untick to leave it out/.test(await r2(0).locator('.rr-prop').innerText()) && await r2(0).locator('.rr-new input').isChecked(), 'with no list, a property found in a reply starts ticked');
  await r2(0).locator('.rr-save').click();
  await p2.waitForFunction(() => /Saved/.test((document.querySelectorAll('#respList .result-row')[0].querySelector('.rr-msg.ok') || {}).textContent || ''));
  t = await tables(4380);
  const fo = t.OutreachProjects.find(e => e.name === 'Folder only');
  eq([parse(fo, 'collectJson').folder, t.OutreachProperties.filter(e => e.partitionKey === fo.rowKey).map(e => e.address)], ['Inbox / Plano search', ['42 Lake Rd']], 'the property is created from the reply alone');
  // Coming back later: the stored threads are found again, matched to what is now on file.
  await p2.reload();
  await p2.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 2);
  await p2.selectOption('#respProject', fo.rowKey);
  await p2.click('#respFetchBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2);
  ok(/42 Lake Rd/.test(await r2(0).locator('.result-meta .subj').first().innerText()) && /\(no address matched\)/.test(await r2(1).innerText()), 'on a later visit the emails are found again and matched to the properties on file');
  const since = asked.filter(u => /\/me\/messages\?/.test(u)).pop();
  ok(/receivedDateTime ge 2026-11-1\dT/.test(since), 'a later check looks from the date the project was collected from', since);
  await shot(p2, 'followup-collected-report');
  eq(s.errors.concat(s2.errors), [], 'no script errors');
  await s2.close();
}

async function pipedrive() {
  console.log('Connect to Pipedrive: a list of people, and drafts without addresses');
  const pdSet = q => fetch(base(4380) + '/mock/pd/set?' + q);
  const pdLog = async () => (await fetch(base(4380) + '/mock/pd/log')).json();
  const pdOption = '#contactCard .option[data-smode="pipedrive"]';
  const shown = (page, sel) => page.locator(sel).isVisible();
  // Click Connect and let the Pipedrive window (the stand-in approves or declines at once) come and go.
  const connect = async (s, done) => {
    const [popup] = await Promise.all([s.context.waitForEvent('page'), s.page.click('#pdConnectBtn')]);
    await s.page.waitForFunction(done, null, { timeout: 15000 });
    await popup.waitForEvent('close', { timeout: 5000 }).catch(() => {});
    return popup;
  };
  const isConnected = () => document.getElementById('pdConnectedBox').style.display !== 'none';
  const said = re => new Function(`return ${re}.test(document.getElementById('pdStatus').textContent)`);

  // where Pipedrive is not set up
  await reset(4381);
  let s = await open(4381, { signedIn: 'dana@tsgtest.com' });
  await s.page.click(pdOption + ' .option-title');
  await s.page.waitForFunction(() => document.getElementById('pdSetupNote').classList.contains('visible'));
  eq([await shown(s.page, '#pdSetupNote'), await shown(s.page, '#pdConnectBtn'), await shown(s.page, '#pdLoadBtn')], [true, false, false], 'where Pipedrive is not set up, the option says so and offers nothing to click');
  eq(s.errors, [], 'not set up: no script errors');
  await s.close();

  // connecting
  await reset(4380);
  s = await open(4380, { signedIn: 'dana@tsgtest.com' });
  let page = s.page;
  ok(/load your contacts from Pipedrive/.test(await text(page, '#contactCard .hint')), 'step 1 names Pipedrive as a source');
  await page.click(pdOption + ' .option-title');
  await page.waitForSelector('#pdConnectBtn', { state: 'visible' });
  eq([await shown(page, '#pdSetupNote'), await shown(page, '#pdLoadBtn')], [false, false], 'not connected yet: Connect to Pipedrive is the only button');

  await page.evaluate(() => { window.__open = window.open; window.open = () => null; });
  await page.click('#pdConnectBtn');
  let st = await statusOf(page, 'pdStatus');
  ok(/kept the Pipedrive window from opening/.test(st.text) && /warn/.test(st.cls), 'a blocked window is explained', st);
  await page.evaluate(() => { window.open = window.__open; });

  await pdSet('deny=1');
  await connect(s, said('/declined/'));
  eq([/declined in Pipedrive/.test(await text(page, '#pdStatus')), await shown(page, '#pdConnectBtn'), ((await tables(4380)).OutreachPipedrive || []).length], [true, true, 0], 'declining in Pipedrive leaves the account unconnected, and says why');
  await pdSet('deny=0');

  const popup = await connect(s, isConnected);
  ok(popup.isClosed(), 'the Pipedrive window closes by itself');
  eq(await text(page, '#pdAccount'), 'Connected to Pipedrive as Dana Broker (dana.broker@tsgtest.com · TSG Test Co).', 'the option shows whose Pipedrive account is connected');
  eq([await shown(page, '#pdConnectBtn'), await shown(page, '#pdLoadBtn'), await shown(page, '#pdDisconnectBtn')], [false, true, true], 'connected: Load my contacts and Disconnect');
  let t = await tables(4380);
  let log = await pdLog();
  ok(t.OutreachPipedrive.length === 1 && t.OutreachPipedrive[0].email === 'dana@tsgtest.com' && log.some(l => l.what === 'authorize' && /\/pipedrive-callback\.html$/.test(l.redirect)),
    'the connection is stored for the signed-in person, through this site\'s callback page', log);
  ok(!(await page.evaluate(() => JSON.stringify(Object.assign({}, localStorage)) + JSON.stringify(Object.assign({}, sessionStorage)))).match(/\b(at|rt|code)-\d/), 'no Pipedrive token or code is kept in the browser');
  // an answer this page did not ask for is ignored
  const tokensBefore = (await pdLog()).filter(l => l.what === 'token').length;
  await page.evaluate(() => window.postMessage({ type: 'tsg-pipedrive', code: 'code-999', state: 'not-ours' }, location.origin));
  await page.waitForTimeout(300);
  eq((await pdLog()).filter(l => l.what === 'token').length, tokensBefore, 'an approval this page did not ask for is ignored');

  // loading the people
  await page.click('#pdLoadBtn');
  await page.waitForFunction(() => document.getElementById('pdResult').classList.contains('visible') || document.getElementById('pdStatus').classList.contains('error'));
  eq(await text(page, '#pdResultTitle'), 'Done — 4 contacts loaded from Pipedrive.', 'the people the person owns are loaded');
  const detail = await text(page, '#pdResultDetail');
  ok(/1 without an email address was left out\./.test(detail) && /1 who unsubscribed in Pipedrive was left out\./.test(detail) && /1 repeated email address was listed once\./.test(detail), 'what was left out is said, with counts', detail);
  eq(await page.locator('#reviewHead th').allTextContents(), ['First Name', 'Last Name', 'Company', 'Contact Email'], 'step 2 shows a contact list: no property columns');
  eq(await reviewRows(page), [
    ['Ana', 'Lopez', 'Acme Logistics', 'ana.lopez@acme.example'],
    ['Ben', 'Okafor', 'Borealis Health', 'ben.okafor@borealis.example'],
    ['Eli', 'Van Der Berg', '', 'eli@solo.example'],
    ['Fay', 'Ng', 'Cedar Retail Group', 'fay.ng@cedar.example'],
  ], 'name, company and primary email of each person; a colleague\'s contact is not there');
  ok(/4 contacts loaded from Pipedrive/.test(await text(page, '#reviewSummary')), 'the summary says where the list came from');
  eq([await text(page, '#addRowBtn'), await shown(page, '#mondayOpenBtn'), await shown(page, '#reviewStored')], ['Add a contact', false, false], 'the property-only controls are not offered for a contact list');

  // steps 3 to 5 for people
  eq([await shown(page, '#templateCard .option[data-tmode="generic"]'), await shown(page, '#templateCard .option[data-tmode="docx"]'), await page.locator('input[name="tplMode"]:checked').inputValue()], [false, true, 'paste'], 'the property templates are hidden and the pasted template selected');
  ok(/COMPANY/.test(await text(page, '#tplHint')) && !/ADDRESS/.test(await text(page, '#tplHint')), 'the template step explains NAME and COMPANY');
  eq([await shown(page, '#subjectCard .option[data-mode="addresses"]'), await shown(page, '#subjectCard .option[data-mode="city"]'), await page.locator('input[name="subjMode"]:checked').inputValue()], [false, false, 'custom'], 'the address subject lines are hidden; one subject for every draft');
  eq(await text(page, '#genHint'), 'This builds one draft per unique email address.', 'the Generate step no longer speaks of addresses');
  await shot(page, 'pipedrive-loaded');

  await page.locator('#reviewBody tr').nth(2).locator('input').nth(2).fill('Solo LLC');
  await page.click('#addRowBtn');
  const added = page.locator('#reviewBody tr').nth(4).locator('input');
  eq(await added.count(), 4, 'a contact added by hand has the same four columns');
  await added.nth(0).fill('Gus'); await added.nth(2).fill('Acme Logistics'); await added.nth(3).fill('ANA.LOPEZ@acme.example');
  await page.click('#addRowBtn');
  await page.locator('#reviewBody tr').nth(5).locator('input').nth(0).fill('No Email');
  const dl = await downloadedSheet(page);
  eq([dl.rows[0], dl.rows[3], dl.rows.length], [['First Name', 'Last Name', 'Company', 'Contact Email'], ['Eli', 'Van Der Berg', 'Solo LLC', 'eli@solo.example'], 7], 'the download is the contact list as edited');

  await page.click('#finalizeBtn');
  st = await statusOf(page, 'finalizeStatus');
  ok(/Finalized 5 contacts across 4 unique email addresses\. 1 row without an email was left out\./.test(st.text), 'finalize counts contacts and leaves out the row without an email', st);
  await page.fill('#pasteText', 'Hello NAME,\n\nA note about COMPANY and its space.\n\nThanks');
  await page.fill('#projectName', 'Pipedrive Q1');
  await page.click('#generateBtn');
  st = await statusOf(page, 'genStatus');
  ok(/Enter the subject line/.test(st.text) && /error/.test(st.cls) && (await drafts(page)).length === 0, 'a subject line is required', st);
  await page.fill('#customSubjectInput', 'Your 2027 lease expirations');
  await generate(page, 'Pipedrive Q1');
  st = await statusOf(page, 'genStatus');
  ok(/^Project "Pipedrive Q1" saved with 4 drafts\.$/.test(st.text.trim()) && /ok/.test(st.cls), 'the project is saved with one draft per email address', st);
  const made = (await drafts(page)).map(d => decodeURIComponent(d.href));
  eq(made, [
    'mailto:ana.lopez@acme.example?subject=Your 2027 lease expirations&body=Hello Ana,\n\nA note about Acme Logistics and its space.\n\nThanks',
    'mailto:ben.okafor@borealis.example?subject=Your 2027 lease expirations&body=Hello Ben,\n\nA note about Borealis Health and its space.\n\nThanks',
    'mailto:eli@solo.example?subject=Your 2027 lease expirations&body=Hello Eli,\n\nA note about Solo LLC and its space.\n\nThanks',
    'mailto:fay.ng@cedar.example?subject=Your 2027 lease expirations&body=Hello Fay,\n\nA note about Cedar Retail Group and its space.\n\nThanks',
  ], 'each draft carries the contact\'s own name and company, and the one subject line');
  t = await tables(4380);
  eq([t.OutreachProjects.length, t.OutreachProjects[0].owner, JSON.parse(t.OutreachProjects[0].draftsJson || '[]').length, (t.OutreachProperties || []).length], [1, 'dana@tsgtest.com', 4, 0], 'the send is saved for Project Follow-up; no property records are made for people');
  await shot(page, 'pipedrive-drafts');

  // a reload keeps the list as a contact list
  await page.reload();
  await page.waitForFunction(() => document.querySelectorAll('#reviewBody tr').length === 6);
  eq([await page.locator('#reviewHead th').count(), await page.locator('#viewGenerate').evaluate(el => el.classList.contains('people-list')), (await drafts(page)).length, await shown(page, '#subjectCard .option[data-mode="addresses"]')],
    [4, true, 4, false], 'after a reload the list is still a contact list, with its drafts');
  await page.click(pdOption + ' .option-title');
  await page.waitForSelector('#pdLoadBtn', { state: 'visible' });
  ok(/Dana Broker/.test(await text(page, '#pdAccount')), 'on a later visit the account is still connected: no second approval');

  // back to a property list
  await page.click('#startOverBtn');
  eq([await page.locator('#viewGenerate').evaluate(el => el.classList.contains('people-list')), await shown(page, '#subjectCard .option[data-mode="addresses"]'), await shown(page, '#templateCard .option[data-tmode="generic"]'), await shown(page, '#reviewCard'), /ADDRESS/.test(await text(page, '#tplHint'))],
    [false, true, true, false, true], 'Start over puts steps 3 to 5 back as they are for properties');
  await page.click('#contactCard .option[data-smode="pdf"] .option-title');
  await layoutExtract(page, 'layout.pdf', 3);
  eq([await page.locator('#reviewHead th').count(), await text(page, '#addRowBtn'), await shown(page, '#mondayOpenBtn')], [9, 'Add a property', true], 'a property report after a Pipedrive list shows the nine property columns again');

  // the approval withdrawn in Pipedrive, then connecting again and disconnecting
  await page.click(pdOption + ' .option-title');
  await pdSet('revoke=1');
  await page.click('#pdLoadBtn');
  await page.waitForFunction(() => document.getElementById('pdStatus').classList.contains('error'));
  eq([/needs to be connected again/.test(await text(page, '#pdStatus')), await shown(page, '#pdConnectBtn'), await shown(page, '#pdLoadBtn')], [true, true, false], 'an approval withdrawn in Pipedrive asks to connect again');
  eq(await page.locator('#reviewHead th').count(), 9, 'and the list in step 2 is left as it was');
  await connect(s, isConnected);
  await page.click('#pdDisconnectBtn');
  await page.waitForSelector('#pdConnectBtn', { state: 'visible' });
  eq([/Disconnected from Pipedrive/.test(await text(page, '#pdStatus')), ((await tables(4380)).OutreachPipedrive || []).length, await shown(page, '#pdLoadBtn')], [true, 0, false], 'Disconnect removes the stored connection');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // each person connects their own account; signing in comes first when it is needed
  s = await open(4380, { login: 'eve@tsgtest.com' });
  page = s.page;
  await page.click(pdOption + ' .option-title');
  await page.waitForSelector('#pdConnectBtn', { state: 'visible' });
  await connect(s, isConnected);
  t = await tables(4380);
  eq([await text(page, '#signInBtn'), t.OutreachPipedrive.map(e => e.email)], ['eve', ['eve@tsgtest.com']], 'Connect signs the person in first, and the connection is theirs');
  eq(s.errors, [], 'no script errors');
  await s.close();
  s = await open(4380, { signedIn: 'dana@tsgtest.com' });
  await s.page.click(pdOption + ' .option-title');
  await s.page.waitForSelector('#pdConnectBtn', { state: 'visible' });
  await s.page.waitForTimeout(400);
  eq([await shown(s.page, '#pdConnectBtn'), await shown(s.page, '#pdLoadBtn')], [true, false], 'a colleague\'s connection does not connect anyone else');
  await s.close();
}

(async () => {
  browser = await chromium.launch();
  try {
    await currentProcessUnchanged();
    await signInAndSave();
    await signInButton();
    await errorTracking();
    await aiDocument();
    await aiSheet();
    await readerNotSetUp();
    await propertyData();
    await replies();
    await collectFromMailbox();
    await pipedrive();
  } catch (err) {
    failed++;
    console.log('  FAIL (stopped) ' + (err && err.stack || err));
  } finally {
    await browser.close();
    fs.rmSync(TMP, { recursive: true, force: true });
  }
  console.log(`\n${passed} passed, ${failed} failed`);
  process.exit(failed ? 1 : 0);
})();
