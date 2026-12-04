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
    noApi (the API cannot be reached), head (serve the page as it is on the main branch). */
async function open(port, opts = {}) {
  const context = await browser.newContext({ acceptDownloads: true, viewport: { width: 1280, height: 900 } });
  const errors = [];
  await context.addInitScript(o => {
    window.__mockLogin = o.login || '';
    window.__mockExp = o.exp || 0;
    if (o.signedIn && !localStorage.getItem('mock_msal')) localStorage.setItem('mock_msal', o.signedIn);
  }, { login: opts.login, exp: opts.exp, signedIn: opts.signedIn });
  const file = (p, type) => route => route.fulfill({ status: 200, contentType: type || 'text/javascript', body: fs.readFileSync(p) });
  await context.route('**/xlsx.full.min.js', file(path.join(NM, 'xlsx/dist/xlsx.full.min.js')));
  await context.route('**/mammoth.browser.min.js', file(path.join(NM, 'mammoth/mammoth.browser.min.js')));
  await context.route('**/pdf.min.js', file(path.join(NM, 'pdfjs-dist/build/pdf.min.js')));
  await context.route('**/pdf.worker.min.js', file(path.join(NM, 'pdfjs-dist/build/pdf.worker.min.js')));
  await context.route('**/msal-browser.min.js', route => route.fulfill({ status: 200, contentType: 'text/javascript', body: MSAL_STUB }));
  await context.route(/fonts\.(googleapis|gstatic)\.com|raw\.githubusercontent\.com/, route => route.abort());
  if (opts.noApi) await context.route('**/api/**', route => route.abort());
  if (opts.head) await context.route(u => u.pathname === '/' || u.pathname === '/index.html', route => route.fulfill({ status: 200, contentType: 'text/html; charset=utf-8', body: headHtml }));
  const page = await context.newPage();
  page.on('pageerror', e => errors.push('pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error' && !/Failed to load resource|net::ERR/.test(m.text())) errors.push('console: ' + m.text()); });
  await page.goto(base(port) + '/' + (opts.hash || '#/generate'));
  await page.waitForFunction(() => document.querySelector('.view.active'));
  return { page, context, errors, close: () => context.close() };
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

(async () => {
  browser = await chromium.launch();
  try {
    await currentProcessUnchanged();
    await signInAndSave();
    await aiDocument();
    await aiSheet();
    await readerNotSetUp();
    await propertyData();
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
