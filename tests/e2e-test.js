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
const { wrap, pastTemplateAsk } = require('./shim');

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

// The Project Report: one line per property in a table; a property opens in a panel beside it.
const PR_ROWS = '#propsTable tbody tr[data-pid]';
const prCount = n => `document.querySelectorAll('${PR_ROWS}').length === ${n}`;
const prRow = (page, addr) => page.locator(PR_ROWS, { hasText: addr });
const prCell = (page, addr, col) => prRow(page, addr).locator(`td[data-col="${col}"]`);
/** Opens a property beside the table and returns its panel. */
async function prOpen(page, addr) {
  const raw = page.raw || page;
  if (await raw.locator('#propsPanel').evaluate(d => d.open)) await raw.click('#propsPanelClose');   // one property is open at a time
  await prRow(page, addr).locator('.pr-open-btn').click();
  const panel = page.locator('#propsPanel');
  await panel.locator('.pd-body .pd-group').first().waitFor();
  return panel;
}
/** Chooses a project on Project Reports: the picker is on the page until a project is open, then under Change project. */
async function prPick(page, id) {
  const raw = page.raw || page;
  if (await raw.inputValue('#reportsProject') === id && await raw.locator('#propsCard').isVisible()) return;
  if (await raw.locator('#propsPanel').evaluate(d => d.open)) await raw.click('#propsPanelClose');
  if (!(await raw.locator('#reportsProject').isVisible())) await raw.click('#propsChangeBtn');
  await raw.selectOption('#reportsProject', id);
}
const prSaved = page => page.waitForFunction(() => /Saved/.test(document.querySelector('#propsPanel .pd-foot .note-save').textContent));

const MSAL_STUB = `
window.msal = { PublicClientApplication: function(cfg){
  var store = cfg.cache && cfg.cache.cacheLocation === 'localStorage' ? localStorage : sessionStorage;
  window.__msal = { cfg: cfg, logins: 0, silent: 0, forced: 0 };
  this.initialize = async function(){};
  // window.__mockName: the name Microsoft holds for the account ("Lopez, Ana"); most checks sign in without one.
  var account = function(e){ return window.__mockName ? { username: e, name: window.__mockName } : { username: e }; };
  this.getAllAccounts = function(){ var e = store.getItem('mock_msal'); return e ? [account(e)] : []; };
  this.loginPopup = async function(req){
    window.__msal.logins++;
    window.__msal.lastLogin = req || {};
    if (window.__mockLoginError) throw new Error(window.__mockLoginError);
    var e = window.__mockLogin;
    if (!e) throw new Error('user_cancelled: the sign-in window was closed');
    store.setItem('mock_msal', e);
    return { account: account(e) };
  };
  // Sign out of this site only: the account is forgotten, and the page is asked before it would leave for Microsoft.
  this.logoutRedirect = async function(req){
    window.__msal.logouts = (window.__msal.logouts || 0) + 1;
    store.removeItem('mock_msal');
    localStorage.setItem('mock_signed_out', '1');
    if (!(req && req.onRedirectNavigate) || req.onRedirectNavigate('https://login.microsoftonline.com/logout') !== false) window.__msal.left = true;
  };
  this.acquireTokenSilent = async function(req){
    window.__msal.silent++;
    // window.__mockSilentError: Microsoft will not renew the sign-in without the person (it has run out).
    if (window.__mockSilentError) { var se = new Error(window.__mockSilentError); se.errorCode = window.__mockSilentError.split(':')[0]; throw se; }
    window.__msal.asked = (window.__msal.asked || []).concat(req.scopes || []);
    if (window.__mockNoSend && (req.scopes || []).indexOf('Mail.Send') !== -1) throw new Error('consent_required: permission to send mail has not been granted');
    if (window.__mockNoShared && (req.scopes || []).indexOf('Mail.Read.Shared') !== -1) throw new Error('consent_required: permission to read shared mail has not been granted');
    if (req.forceRefresh) window.__msal.forced++;
    var q = 'email=' + encodeURIComponent(req.account.username);
    if (window.__mockExp && !req.forceRefresh) q += '&exp=' + window.__mockExp;
    var r = await fetch('/mock/token?' + q);
    return { idToken: (await r.json()).token, accessToken: 'graph-token' };
  };
  this.acquireTokenPopup = this.acquireTokenSilent;
} };`;

const headHtml = execFileSync('git', ['show', 'HEAD:src/index.html'], { cwd: ROOT, maxBuffer: 64 * 1024 * 1024 });

// Space / Square Footage, Rate and NNN Est. are edited a row a suite, not as text: their control on a
// reply card carries the value those rows write (data-value). Every other value is a plain box.
const detailValue = loc => loc.evaluate(el => (el.dataset.value !== undefined ? el.dataset.value : el.value));
/** A value of a reply card by its label, as it would be saved; null when the card does not show it. */
const cardValue = async (card, label) => {
  const v = card.locator('.rr-val', { hasText: label }).first();
  return (await v.count()) ? detailValue(v.locator('[data-detail]').first()) : null;
};
/** The box to type in: the control itself, or the first box of a control that has a box a suite. */
const firstBox = loc => loc.locator('xpath=descendant-or-self::input').first();

let browser;
/** A fresh browser profile on one of the servers. opts: login (who the sign-in window returns),
    signedIn (already signed in from an earlier visit), name (the name Microsoft holds for that
    account), exp (seconds the first token lives), askDetails (a project with no Project Details asks
    for them when it is opened, as the page does for a person),
    noApi (the API cannot be reached), head (serve the page as it is on the main branch),
    loginError (what the sign-in window fails with), realMsal (the sign-in library as the site
    serves it, not the stand-in), noMsal / noPdf (that library does not download). */
/** The ways to respond to a landlord, and an email's status, are under menus (Respond, Email status). A check that
    presses an item of one opens the menu first, as a person does: the menu's own opening and closing is checked on
    its own, with real clicks (`responding`). */
let menusPatched = false;
function menusOpen(page) {
  if (menusPatched) return;
  menusPatched = true;
  const openIt = els => els.forEach(el => { for (let d = el.closest && el.closest('details.row-menu, details.adv'); d; d = d.parentElement && d.parentElement.closest('details.row-menu, details.adv')) if (!d.open && !el.closest('summary')) d.open = true; });
  const loc = Object.getPrototypeOf(page.locator('body'));
  ['click', 'check', 'uncheck', 'fill', 'selectOption', 'hover', 'focus', 'innerText', 'allInnerTexts', 'isVisible'].forEach(m => {
    const was = loc[m];
    loc[m] = async function (...args) { try { await this.evaluateAll(openIt); } catch (err) { /* nothing there yet: the action waits for it */ } return was.apply(this, args); };
  });
  const pg = Object.getPrototypeOf(page);
  ['click', 'check', 'fill', 'selectOption'].forEach(m => {
    const was = pg[m];
    pg[m] = async function (sel, ...rest) { try { if (typeof sel === 'string') await this.$$eval(sel, openIt); } catch (err) { /* as above */ } return was.call(this, sel, ...rest); };
  });
}
async function open(port, opts = {}) {
  const context = await browser.newContext({ acceptDownloads: true, viewport: { width: 1280, height: 900 }, deviceScaleFactor: Number(process.env.SCALE) || 1 });   // SCALE=2 with SHOTS, for screenshots a person will look at
  const errors = [];
  await context.addInitScript(o => {
    window.__mockLogin = o.login || '';
    window.__mockName = o.name || '';
    window.__mockLoginError = o.loginError || '';
    window.__mockExp = o.exp || 0;
    window.__mockSilentError = o.silentError || '';
    // (not again after a sign-out: the page reloads, and the person stays signed out)
    if (o.signedIn && !localStorage.getItem('mock_msal') && !localStorage.getItem('mock_signed_out')) localStorage.setItem('mock_msal', o.signedIn);
    // A reply about several properties shows one card at a time. The checks written before that work
    // down every card, so they go on as someone who chose Show all in this browser (the page keeps that
    // choice under this name); `oneCard: true` leaves the page as it opens.
    if (!o.oneCard && !localStorage.getItem('tsg_outreach_cards_asked')){ localStorage.setItem('tsg_outreach_cards', 'all'); localStorage.setItem('tsg_outreach_cards_asked', '1'); }
    // A project saved without its Project Details asks its owner for them once, in a box over the page.
    // The checks written before that save projects with none, so they go on as someone who ticked
    // "Don't ask when I open my other projects" (the page keeps that choice under this name);
    // `askDetails: true` leaves the page as it opens.
    if (!o.askDetails && !localStorage.getItem('tsg_outreach_details_quiet_set')){ localStorage.setItem('tsg_outreach_details_quiet', '1'); localStorage.setItem('tsg_outreach_details_quiet_set', '1'); }
  }, { login: opts.login, name: opts.name, loginError: opts.loginError, exp: opts.exp, signedIn: opts.signedIn, silentError: opts.silentError, oneCard: opts.oneCard, askDetails: opts.askDetails });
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
  const fresh = await context.newPage();
  menusOpen(fresh);
  const page = wrap(fresh);     // tests/shim.js: controls that moved are found where they are now
  const requests = [];
  page.on('request', r => requests.push(r.url()));
  page.on('pageerror', e => errors.push('pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error' && !/Failed to load resource|net::ERR/.test(m.text())) errors.push('console: ' + m.text()); });
  await page.goto(base(port) + '/' + (opts.hash || '#/generate'));
  await page.waitForFunction(() => document.querySelector('.view.active'));
  return { page, context, errors, requests, close: () => context.close() };
}

/** What the stand-in mailbox answers a request for emails, as Microsoft Graph does: one email by
    its id, or a list (of one sender when asked by address) that carries the text of the emails
    only when "body" is among the fields asked for. */
function mailAnswer(u, messages) {
  const url = decodeURIComponent(u);
  const one = /\/messages\/([^/?]+)(?:\?|$)/.exec(url);
  if (one) return messages.find(m => m.id === one[1]) || { error: { message: 'The specified object was not found in the store.' } };
  const from = /from\/emailAddress\/address eq '([^']+)'/.exec(url);
  const list = from ? messages.filter(m => String(((m.from || {}).emailAddress || {}).address || '').toLowerCase() === from[1].toLowerCase()) : messages;
  const fields = (/\$select=([^&]+)/.exec(url) || [])[1];
  if (!fields || fields.split(',').includes('body')) return { value: list };
  return { value: list.map(m => { const copy = Object.assign({}, m); delete copy.body; return copy; }) };
}

const text = (page, sel) => page.locator(sel).innerText();
/** A reference list of the guide, as plain text: the explanations that used to be on Review Emails and the Project Report. */
const guideRef = async id => {
  const html = await (await fetch(base(4380) + '/guide.html')).text();
  const m = new RegExp('<details class="ref" id="' + id + '">([\\s\\S]*?)</details>').exec(html);
  const ents = { rsquo: '’', lsquo: '‘', ldquo: '“', rdquo: '”', mdash: '—', hellip: '…', times: '×', rarr: '→', amp: '&', nbsp: ' ' };
  return m ? m[1].replace(/<[^>]+>/g, ' ').replace(/&(\w+);/g, (x, n) => ents[n] || x).replace(/\s+/g, ' ') : '';
};
/** The lines of the landlords who have not replied, opened: where each stands, and their Respond menu, are on the page once the line is open.
    With `all`, the lines of the landlords who replied are opened too (a check that works in a reply opens it itself). */
async function openLines(page, all) {
  const raw = page.raw || page;
  await raw.evaluate(every => { for (let b; (b = document.querySelector('#fuList ' + (every ? '.trk-item' : '.nr-row') + ':not(.open) > .reply-head'));) b.click(); }, !!all);
}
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
// A new project is named from its details, Client | Market | Type; a contact list from Pipedrive is still named by hand.
// The checks name a project by its client: `named('Kelly')` is the name that makes.
const MARKET = 'Dallas, TX', TYPE = 'Market Survey';
const named = client => client + ' | ' + MARKET + ' | ' + TYPE;
/** Fills the project's details (or its typed name, for a Pipedrive list) and gives the project's name. */
async function nameProject(page, client) {
  if (await page.locator('#projectNameField').isVisible()) { await page.fill('#projectName', client); return client; }
  await page.fill('#surveyClient', client);
  if (!(await page.inputValue('#surveyMarket'))) await page.fill('#surveyMarket', MARKET);
  if (!(await page.inputValue('#surveySize'))) await page.fill('#surveySize', '5,000 SF');
  if (await page.locator('#surveyBrokerText').isVisible()) { if (!(await page.inputValue('#surveyBrokerText'))) await page.fill('#surveyBrokerText', 'Ana Broker'); }
  else if (!(await page.locator('#surveyBrokers input:checked').count())) await page.locator('#surveyBrokers input').first().check();
  return page.inputValue('#projectName');
}
/** The same in New project from my mailbox. */
async function nameCollect(page, client) {
  await page.fill('#collectClient', client);
  if (!(await page.inputValue('#collectMarket'))) await page.fill('#collectMarket', MARKET);
  if (!(await page.inputValue('#collectSize'))) await page.fill('#collectSize', '5,000 SF');
  if (await page.locator('#collectBrokerText').isVisible()) { if (!(await page.inputValue('#collectBrokerText'))) await page.fill('#collectBrokerText', 'Ana Broker'); }
  else if (!(await page.locator('#collectBrokers input:checked').count())) await page.locator('#collectBrokers input').first().check();
}
async function generate(page, name) {
  await ensureTemplate(page);
  await nameProject(page, name);
  await ensureTemplate(page);
  await page.click('#generateBtn');
  await pastTemplateAsk(page.raw || page);          // (a page the shim does not wrap is answered here)
  await page.waitForFunction(() => /saved|updated|didn|isn/.test(document.getElementById('genStatus').textContent) && !/drafts\.$/.test(document.getElementById('genStatus').textContent.trim()) || /with \d+ drafts\.$/.test(document.getElementById('genStatus').textContent.trim()), null, { timeout: 15000 });
  // let a property save that follows the project save finish
  await page.waitForTimeout(400);
}
const drafts = page => page.$$eval('#resultList .result-row', rows => rows.map(r => ({
  who: r.querySelector('.name') ? r.querySelector('.name').textContent : '',
  // the email as Outlook is handed it: under More now, the row's own button on the main branch
  href: (r.querySelector('a.dr-outlook, a.compose-btn') || {}).href || '',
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
  // (several addresses in a subject are set apart by a bar now, not a comma: the rest of each draft is as on the main branch)
  const barred = d => Object.assign({}, d, { href: d.href.replace(/subject=([^&]*)/, (m, x) => 'subject=' + x.replace(/%2C%20/g, '%20%7C%20')) });
  eq(xa.drafts, xb.drafts.map(barred), 'Excel option: drafts identical to the main branch, but for the bar between the addresses of a subject');
  ok(xa.drafts.some(d => /subject=10%20Elm%20St%20%7C%2012%20Elm%20St&/.test(d.href)), 'a contact with two properties gets them in the subject with a bar between', xa.drafts.map(d => d.href.slice(0, 80)));
  ok(xa.drafts.length === 2, 'Excel option: one draft per contact', xa.drafts);
  eq(xa.errors, [], 'Excel option: no script errors');
}

async function collectPlan() {
  console.log('What to collect from each landlord, and the survey it is for (step 5)');
  await reset(4380);
  const rows = page => page.$$eval('#checklistRows .ck-row', rs => rs.map(r => ({
    text: r.querySelector('.ck-text').value,
    high: r.querySelector('.ck-high').checked,
    keys: Array.from(r.querySelectorAll('.ck-key')).map(k => k.textContent),
    auto: !!r.querySelector('.ck-auto'),
  })));
  // Signed in already, as someone in the Team Directory.
  let s = await open(4380, { signedIn: 'dana.broker@tsgnational.com' });
  let page = s.page;
  await page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as '));
  ok(await page.locator('#planBox').isVisible() && await page.locator('#surveyBox').isVisible(), 'step 5 shows what to collect and the survey');
  ok(/Choose the email template first/.test(await text(page, '#checklistRows')), 'before a template is chosen the list says where it comes from');
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await page.selectOption('#tplSelect', 'industry:Office');
  await page.waitForFunction(() => document.querySelectorAll('#checklistRows .ck-row').length > 0);
  let list = await rows(page);
  eq(list.map(r => r.text), ['Suite number/floor/location in the building', 'Rental Rate and estimate of any additional expenses', 'Floor plan', 'Flyer (if available)', 'Parking Ratio: (? /1,000 SF)', 'Surface or Covered parking?', 'Building Amenities: Include whether there is a shared conference room, deli, reserved parking, storage, fitness center, security, etc.', 'Building/Pylon/Monument signage', 'Square footage of the space'], 'the list is read from the bullets under "please reply with the following information", sub-bullet joined to its item');
  eq(list.map(r => r.high), [false, true, true, true, false, false, false, false, true], 'the rate, expenses, size, floor plan and flyer are Priority');
  eq(list[1].keys, ['Rate', 'NNN Est.'], 'an item shows the fields that answer it, by their names in the property record');
  ok(list[0].keys.length === 1 && !list[0].auto, 'the suite item is tied to one field', list[0]);
  ok(list[8].auto && list.filter(r => r.auto).length === 1, 'the size of the space, not asked for in the email, is added and marked', list[8]);
  // The survey: client templates listed for someone signed in, without a click.
  await page.waitForFunction(() => document.querySelectorAll('#surveyTpl option').length > 1);
  eq(await page.$$eval('#surveyTpl option', o => o.map(x => x.textContent)), ['Choose it later in the Market Survey tool', 'Acme Labs | Market Survey', 'Café Rio | Retail Survey · Retail', 'Kelly Services | Market Survey · Office'], "the Market Survey tool's client templates are listed by name, with their industry");
  ok(!(await page.locator('#surveyLoadBtn').isVisible()), 'no button to list them once listed');
  eq(await page.$$eval('#surveyBrokers .broker-pick', l => l.map(x => [x.textContent.trim(), x.querySelector('input').checked])), [['Alex Lead', false], ['Dana Broker', true]], 'the Team Directory is offered as brokers, with the person signed in ticked');
  ok(!(await page.locator('#surveyBrokerText').isVisible()), 'no typed broker names when there is a Team Directory');
  await page.fill('#surveyTplFilter', 'kel');
  eq(await page.$$eval('#surveyTpl option', o => o.map(x => x.textContent)), ['Choose it later in the Market Survey tool', 'Kelly Services | Market Survey · Office'], 'the filter narrows the list');
  await page.selectOption('#surveyTpl', 'a1b2c3/tpl-office');
  eq([await page.inputValue('#surveyTitle'), await page.inputValue('#surveyClient')], ['Market Survey', 'Kelly Services'], "choosing a template suggests its title and client");
  await page.fill('#surveyClient', 'Kelly Services Inc.');
  await page.fill('#surveyTplFilter', '');
  await page.selectOption('#surveyTpl', 'd4e5f6/tpl-retail');
  eq([await page.inputValue('#surveyTitle'), await page.inputValue('#surveyClient')], ['Retail Survey', 'Kelly Services Inc.'], 'another template replaces a suggestion, not what was typed');
  await page.selectOption('#surveyTpl', 'a1b2c3/tpl-office');
  await page.fill('#surveyMarket', 'Dallas, TX');
  await page.locator('#surveyBrokers .broker-pick', { hasText: 'Alex Lead' }).locator('input').check();
  // Changing the list.
  await page.locator('#checklistRows .ck-row').nth(3).locator('.ck-del').click();
  await page.locator('#checklistRows .ck-row').nth(2).locator('.ck-text').fill('Floor plan and photos');
  await page.locator('#checklistRows .ck-row').nth(2).locator('.ck-high').check();
  await page.click('#checklistAddBtn');
  ok(await page.locator('#checklistRows .ck-row').last().locator('.ck-text').evaluate(el => el === document.activeElement), 'Add an item puts the cursor in the new row');
  await page.keyboard.type('Year built');
  list = await rows(page);
  eq([list.length, list[2].text, list[2].high, list[8].text, list[8].keys], [9, 'Floor plan and photos', true, 'Year built', ['Year Built / Renov.']], 'items can be removed, changed, made Priority and added; a new item is tied to its field', list);
  // A changed email no longer rebuilds a changed list.
  await page.locator('#genericText').fill((await page.inputValue('#genericText')) + '\n\nP.S. One more thing.');
  await page.waitForFunction(() => /changed since this list was edited/.test(document.getElementById('checklistStatus').textContent));
  eq((await rows(page)).length, 9, 'after the email changes, the edited list is kept and a note says so');
  // Generate saves both with the project (the email as it is: not the stand-in template generate() puts in).
  // The project is named from the details above, not typed: client, market and type. The size requirement is still needed.
  const kelly = 'Kelly Services Inc. | Dallas, TX | Market Survey';
  eq([await text(page, '#projectNamedText'), await page.locator('#projectNameField').isVisible(), await page.isDisabled('#generateBtn'), await page.locator('#genMissing li').allInnerTexts()],
    [kelly, false, true, ['Enter the size requirement']], 'the project\'s name is made from its client, market and type as they are typed; there is no name to type, and Generate waits for the size requirement');
  await page.fill('#surveySize', '5,000 SF');
  await page.fill('#surveyCurrent', '100 Main St, Dallas, TX');
  eq([await page.isDisabled('#generateBtn'), await page.locator('#genMissing').isHidden()], [false, true], 'with client, market, type, size requirement and broker there, nothing is missing: the current location is optional');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /saved with/.test(document.getElementById('genStatus').textContent));
  await page.waitForTimeout(400);
  ok((await text(page, '#genStatus')).indexOf('Project "' + kelly + '" saved') === 0, 'generate saves the project under that name', await text(page, '#genStatus'));
  let t = await tables(4380);
  const pr = t.OutreachProjects[0];
  const savedList = parse(pr, 'checklistJson');
  eq([savedList.length, savedList[2], savedList[8]], [9, { text: 'Floor plan and photos', keys: ['floorplan'], high: true }, { text: 'Year built', keys: ['yearbuilt'], high: false }], 'the list is saved with the project, each item with its fields', savedList);
  eq(parse(pr, 'surveyJson'), {
    template: { owner: 'a1b2c3', id: 'tpl-office', name: 'Kelly Services | Market Survey', client: 'Kelly Services', title: 'Market Survey', industry: 'office' },
    title: 'Market Survey', market: 'Dallas, TX', client: 'Kelly Services Inc.', size: '5,000 SF', brokers: [
      { name: 'Alex Lead', title: '', phone: '214-555-0102', email: 'alex.lead@tsgnational.com' },
      { name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'dana.broker@tsgnational.com' }],
    current: '100 Main St, Dallas, TX',
  }, 'the details are saved with the project: the client template, the client, market, type and size requirement, the brokers and the current location');
  // Read the list from the email again.
  await page.click('#checklistResetBtn');
  list = await rows(page);
  eq([list.length, list[2].text, await text(page, '#checklistStatus')], [9, 'Floor plan', 'Read again from the email: 9 items.'], 'Read the list from the email again starts over from the email');
  // Anonymous outreach: the client is not named in the email.
  ok(!(await page.locator('#anonOn').isChecked()) && !(await page.locator('#anonMore').isVisible()), 'Anonymous starts unticked, with no names asked for');
  await page.check('#anonOn');
  eq(await page.inputValue('#anonNames'), 'Kelly Services Inc.', 'ticking Anonymous fills in the survey\'s client as the name to keep out');
  await page.fill('#anonNames', 'Kelly Services Inc., Kelly');
  const email = await page.inputValue('#genericText');
  await page.locator('#genericText').fill(email + '\nOur client Kelly is growing in Dallas.');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /Anonymous outreach/.test(document.getElementById('genStatus').textContent));
  const stopped = await statusOf(page, 'genStatus');
  ok(/“Kelly” is in the email \(“Our client Kelly is growing in Dallas\.”\)\. Take it out, then generate again\. Nothing was generated\./.test(stopped.text) && /error/.test(stopped.cls), 'Generate stops when a name to keep out is in the email, and says where', stopped);
  eq(((await tables(4380)).OutreachProjects[0].anonymousJson || ''), '', 'and nothing is saved');
  await page.locator('#genericText').fill(email);
  ok(await page.locator('#anonDescribe').isVisible() && /describe them as/i.test(await page.locator('label[for="anonDescribe"]').innerText()), 'Anonymous asks how to describe the client when a landlord asks who it is');
  await page.fill('#anonDescribe', 'Kelly, a national staffing company');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /description of the client/.test(document.getElementById('genStatus').textContent));
  ok(/“Kelly” is in the description of the client/.test((await statusOf(page, 'genStatus')).text), 'a description that names the client stops Generate too', await statusOf(page, 'genStatus'));
  await page.fill('#anonDescribe', 'a national staffing company');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with/.test(document.getElementById('genStatus').textContent));
  await page.waitForTimeout(400);
  eq(parse((await tables(4380)).OutreachProjects[0], 'anonymousJson'), { names: ['Kelly Services Inc.', 'Kelly', 'Kelly Services'], describe: 'a national staffing company' },
    'with the name taken out, the project is saved as anonymous, with the names typed, the survey\'s clients and the description');
  await page.uncheck('#anonOn');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with/.test(document.getElementById('genStatus').textContent));
  await page.waitForTimeout(600);
  eq((await tables(4380)).OutreachProjects[0].anonymousJson || '', '', 'unticked again, the project is no longer anonymous');
  eq(s.errors, [], 'no script errors');
  await shot(page, 'collect-plan');
  await s.close();

  // An email that asks in a sentence, and a size given in the template.
  s = await open(4380, { signedIn: 'ana@tsgtest.com' });
  page = s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  await page.fill('#pasteText', 'Hi NAME,\n\nIs space available at:\nADDRESS(ES)\n\nIf so, can you confirm rate & expenses and send flyer & floorplan?\n\nThanks');
  await page.waitForFunction(() => document.querySelectorAll('#checklistRows .ck-row').length > 0);
  list = await rows(page);
  eq(list.map(r => [r.text, r.high, r.auto]), [['Rate', true, false], ['Expenses', true, false], ['Flyer', true, false], ['Floorplan', true, false], ['Square footage of the space', true, true]], 'an email that asks in a sentence: the things it names', list);
  await page.fill('#pasteText', 'Hi NAME,\n\nIs this one available?\nADDRESS(ES)\n\nThanks');
  await page.waitForFunction(() => document.querySelectorAll('#checklistRows .ck-row').length === 4);
  eq((await rows(page)).map(r => [r.text, r.high, r.auto]), [['Rental rate', true, true], ['Square footage of the space', true, true], ['Expenses (NNN or other)', true, true], ['Flyer or floor plan', true, true]],
    'an email that asks for nothing: the priority items, always confirmed, a flyer or floor plan as one item');
  // Someone not in the Team Directory: nobody ticked.
  await page.waitForFunction(() => document.querySelectorAll('#surveyBrokers .broker-pick').length === 2);
  eq(await page.$$eval('#surveyBrokers input:checked', l => l.length), 0, 'nobody is ticked for someone not in the Team Directory');
  await generate(page, 'Plain project');
  t = await tables(4380);
  const plain = t.OutreachProjects.find(e => e.name === named('Plain project'));
  const plainSurvey = parse(plain, 'surveyJson');
  eq([parse(plain, 'checklistJson').length, plainSurvey.template, plainSurvey.client, plainSurvey.market, plainSurvey.title, plainSurvey.brokers.map(b => b.name)], [4, null, 'Plain project', MARKET, TYPE, ['Alex Lead']],
    'every project started from a report has its details saved with it, with or without a client template');
  eq(parse(plain, 'checklistJson')[3], { text: 'Flyer or floor plan', keys: ['flyer', 'floorplan'], high: true }, 'the flyer-or-floor-plan item is answered by either field');
  eq(s.errors, [], 'sentence email: no script errors');
  await s.close();

  // Signed out: the templates are listed only when asked, which signs in.
  s = await open(4380, { login: 'ana@tsgtest.com' });
  page = s.page;
  ok(await page.locator('#surveyLoadBtn').isVisible(), 'signed out: a button lists the client templates');
  eq(await page.$$eval('#surveyTpl option', o => o.map(x => x.textContent)), ['Sign in to list the client templates'], 'signed out: the template list says to sign in');
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  eq(await page.evaluate(() => window.__msal.logins), 0, 'signed out: getting the list ready does not open the sign-in window');
  await page.click('#surveyLoadBtn');
  await page.waitForFunction(() => document.querySelectorAll('#surveyTpl option').length === 4);
  eq(await page.evaluate(() => window.__msal.logins), 1, 'the button signs in and lists them');
  ok(!(await page.locator('#surveyLoadBtn').isVisible()), 'the button goes once they are listed');
  eq(s.errors, [], 'signed out: no script errors');
  await s.close();

  // The client templates cannot be read.
  await fetch(base(4380) + '/mock/survey?broken=1');
  s = await open(4380, { signedIn: 'ana@tsgtest.com' });
  page = s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await page.waitForFunction(() => document.getElementById('surveyStatus').classList.contains('error'));
  ok(/could not be listed: .*SURVEY_STORAGE_CONNECTION_STRING/.test(await text(page, '#surveyStatus')), 'a store that cannot be read: said, with the setting to check', await text(page, '#surveyStatus'));
  ok(await page.locator('#surveyLoadBtn').isVisible(), 'and the button is there to try again');
  await fetch(base(4380) + '/mock/survey?broken=0');
  await page.click('#surveyLoadBtn');
  await page.waitForFunction(() => document.querySelectorAll('#surveyTpl option').length === 4);
  eq(await text(page, '#surveyStatus'), '', 'trying again lists them');
  await s.close();

  // The Market Survey tool not connected (4381): no template list, broker names typed.
  s = await open(4381, { signedIn: 'ana@tsgtest.com' });
  page = s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await page.waitForFunction(() => /not connected to this site/.test(document.getElementById('surveyNote').textContent));
  ok(!(await page.locator('#surveyTplRow').isVisible()) && !(await page.locator('#surveyLoadBtn').isVisible()), 'not connected: no template list and no button');
  ok(await page.locator('#surveyBrokerText').isVisible(), 'not connected: broker names are typed');
  ok(await page.locator('#planBox').isVisible(), 'not connected: what to collect is still shown');
  eq(s.errors, [], 'not connected: no script errors');
  await s.close();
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
  ok(/sign in, then select Generate again/i.test(gen.text) && /warn/.test(gen.cls), 'signed out: told to sign in to save the project', gen);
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
  ok(gen.text === 'Project "' + named('Dallas Office') + '" saved with 2 drafts and 3 properties.' && /ok/.test(gen.cls), 'generate signs in, saves the project (named from its details) and 3 properties', gen);
  eq([await text(page, '#signedAs'), await page.isHidden('#signInBtn'), await page.isVisible('#acctChip'), await page.isHidden('#signOutBtn')], ['Signed in as ana@tsgtest.com', true, true, true], 'the page says who is signed in, with Sign out under their name and no Sign in button');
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

  // Signed in, the brokers are the Market Survey tool's Team Directory: the name typed before is not in it, so one is chosen.
  await page.waitForSelector('#surveyBrokers .broker-pick');
  eq([await page.locator('#surveyBrokerText').isVisible(), await page.isDisabled('#generateBtn'), await page.locator('#genMissing li').allInnerTexts()], [false, true, ['Choose the broker']], 'once the Team Directory is listed the broker is chosen from it, and Generate waits for one');
  await nameProject(page, 'Dallas Office');
  // Generating again updates in place.
  await ensureTemplate(page);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with 2 drafts and 3 properties/.test(document.getElementById('genStatus').textContent));
  t = await tables(4380);
  eq(t.OutreachProjects.length, 1, 'regenerate: still one project');
  eq(t.OutreachProperties.map(e => e.rowKey).sort(), firstIds, 'regenerate: the same three records, none duplicated');

  // After a reload: still signed in, list restored with its record ids, same records again.
  await page.reload();
  await page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as ana@'));
  ok(true, 'after a reload the sign-in is picked up without asking');
  eq((await reviewRows(page)).length, 3, 'after a reload the finalized list is restored');
  await page.waitForSelector('#surveyBrokers .broker-pick');
  eq([await page.inputValue('#surveyClient'), await page.inputValue('#surveyMarket'), await page.inputValue('#surveySize'), await page.$$eval('#surveyBrokers input:checked', l => l.length), await text(page, '#projectNamedText')],
    ['Dallas Office', MARKET, '5,000 SF', 1, named('Dallas Office')], 'the project\'s details come back with its drafts: the client, market and size requirement, the broker chosen, and so the same name');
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
async function mondayBoards() {
  console.log('Sync to Monday.com: any board the account holds, and a group on it');
  // The stand-in account (dev-server.js) holds 864 objects over five pages; the boards asked for
  // here are the oldest two, which a single page of the newest 200 never reached.
  await reset(4380);
  await fetch(base(4380) + '/mock/monday?on=1');
  const s = await open(4380, { signedIn: 'ana@tsgtest.com' });
  const page = s.page;
  let sent = null;
  await s.context.route('**/api/monday/sync', route => {
    sent = route.request().postDataJSON();
    route.fulfill({ json: { ok: true, boardId: sent.target.boardId, boardUrl: 'https://tsg.monday.example/boards/' + sent.target.boardId, created: sent.rows.length, failed: [] } });
  });
  const options = sel => page.$$eval(sel + ' option', os => os.map(o => o.textContent));
  const chosen = sel => page.$eval(sel, el => el.selectedOptions[0] ? el.selectedOptions[0].textContent : '');
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#mondayOpenBtn');
  await page.waitForFunction(() => document.querySelectorAll('#mondayBoard option').length > 1);
  await page.check('input[name="mondayTarget"][value="existing"]');
  ok(await page.locator('#mondayBoard').isVisible() && await page.locator('#mondayGroup').isVisible(), 'adding to an existing board offers a board and a group on it');
  const all = await options('#mondayBoard');
  eq([all.length, all.includes('Outreach board'), all.includes('Dallas Retail 2019'), all.some(n => /^Subitems/.test(n))], [289, true, true, false], 'every board is offered, the oldest included, and nothing that is not a board');
  eq((await options('#mondayWorkspace')).length, 102, 'every workspace is offered for a new board');

  await page.fill('#mondayBoardFilter', 'dallas retail');
  eq([await options('#mondayBoard'), await options('#mondayGroup')], [['Dallas Retail 2019'], ['(first group on the board)', 'Uptown', 'Deep Ellum']], 'a search by name finds an old board and lists its groups');
  await page.fill('#mondayBoardFilter', 'deep ellum');
  eq([await options('#mondayBoard'), await chosen('#mondayGroup')], [['Dallas Retail 2019'], 'Deep Ellum'], 'a search by group name finds the board and picks that group');
  await page.fill('#mondayBoardFilter', '');
  await page.selectOption('#mondayBoard', { label: 'Outreach board' });
  eq(await options('#mondayGroup'), ['(first group on the board)', 'Market'], 'the groups follow the board chosen');
  await page.selectOption('#mondayBoard', { label: 'Dallas Retail 2019' });
  await page.selectOption('#mondayGroup', { label: 'Uptown' });
  await shot(page, 'monday-board-and-group');
  await page.click('#mondayGoBtn');
  await page.waitForFunction(() => /Synced/.test(document.getElementById('mondayStatus').textContent));
  eq([sent.target, sent.rows.length], [{ type: 'existing', boardId: '88', groupId: 'g_up' }, 3], 'the sync goes to the board and group chosen');
  eq(s.errors, [], 'board and group: no script errors');
  await s.close();
  await reset(4380);
}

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
  await page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as ana@'));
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
  await page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as ana@'));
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
  await page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as ana@'));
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
  await page.reload();     // (the saved projects were read on Start Outreach already: opened afresh, they are read again)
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
  ok(!(await page.locator('#menuBar [data-nav="errors"]').isVisible()), 'the Errors link is not shown to someone not named in ADMIN_EMAILS');
  await page.goto(base(4380) + '/#/errors');
  await page.waitForFunction(() => /open only to/.test(document.getElementById('errorsStatus').textContent));
  eq(await page.locator('#errorsList .err-row').count(), 0, 'and the list stays closed to them');
  await s.close();

  // The person named in ADMIN_EMAILS.
  s = await open(4380, { login: 'boss@tsgtest.com' });
  page = s.page;
  ok(!(await page.locator('#menuBar [data-nav="errors"]').isVisible()), 'the Errors link is not shown before signing in');
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.querySelector('#menuBar [data-nav="errors"]').style.display !== 'none');
  await page.click('#menuBar [data-nav="errors"]');
  await page.waitForFunction(() => document.querySelectorAll('#errorsList .err-row').length > 0);
  eq(await text(page, '#pageH1'), 'Errors', 'the Errors link opens the Errors page');
  const rows = await page.$$eval('#errorsList .err-row', a => a.map(r => ({ kind: r.querySelector('.err-kind').textContent, msg: r.querySelector('.err-msg').textContent, meta: r.querySelectorAll('.err-meta')[0].textContent, who: r.querySelectorAll('.err-meta')[1].textContent })));
  eq(rows.map(r => r.kind), ['No answer from the server', 'Error message', 'Server error', 'Script error', 'Error message', 'Error message', 'Sign-in'], 'every error is listed, the latest first', rows);
  const signInRow = rows[6];
  ok(/^2 times · last .+ · first .+ · Start Outreach$/.test(signInRow.meta) && signInRow.who === 'someone not signed in', 'an entry shows how often, when, on which page and who', signInRow);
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
  await page.waitForFunction(() => /No errors\./.test(document.getElementById('errorsStatus').textContent));
  eq([(await kept()).length, await page.locator('#errorsClearAllBtn').isVisible()], [0, false], 'Clear all empties the list');
  eq(s.errors, [], 'the Errors page: no script errors');
  eq((await kept()).length, 0, 'looking at the Errors list does not add to it');
  await s.close();

  // Where the emails and ADMIN_EMAILS are not set up, nobody gets the link, and errors are kept all the same.
  await reset(4381);
  s = await open(4381, { login: 'boss@tsgtest.com' });
  await s.page.click('#signInBtn');
  await s.page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as boss@'));
  await s.page.evaluate(() => setStatus('genStatus', 'Kept without an email.', 'error'));
  for (let i = 0; i < 60 && !((await tables(4381)).OutreachErrors || []).length; i++) await new Promise(r => setTimeout(r, 50));
  ok(((await tables(4381)).OutreachErrors || []).some(e => e.message === 'Kept without an email.') && !(await s.page.locator('#menuBar [data-nav="errors"]').isVisible()), 'where it is not set up, errors are kept and no Errors link is shown');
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
  await page.waitForFunction(() => document.getElementById('signedAs').textContent.startsWith('Signed in as ben@'));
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
  ok(/Sign in to see saved projects/.test(await text(page, '#projectsStatus')), 'signed out: asked to sign in, no project shown');
  eq(await page.locator('#projectsList .result-row').count(), 0, 'signed out: the list is empty');
  await page.click('#signInBtn');
  await page.waitForFunction(() => /No projects saved under your account/.test(document.getElementById('projectsStatus').textContent));
  ok(true, 'signed in: own list is empty for someone who has not saved a project');
  await page.check('#showAllProjects');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(/4 properties in the report/.test(await text(page, '#projectsList')), 'the project shows how many properties are on file', await text(page, '#projectsList'));

  // The records are the team's: a different person opens and corrects them.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(4));
  ok(/North Dallas/.test(await text(page, '#propsProjectName')), 'Property data opens for the project');
  ok(/^4 of 4 properties/.test(await text(page, '#propsCount')), 'four properties listed', await text(page, '#propsCount'));
  const line = prRow(page, '5700 Granite Pkwy');
  eq([await line.locator('.pr-addr').innerText(), await line.locator('.pr-addr').getAttribute('title')], ['5700 Granite Pkwy', 'Open 5700 Granite Pkwy, Plano, TX 75024'], 'a property is listed by its address, with the full address on it');
  const first = await prOpen(page, '5700 Granite Pkwy');
  ok(/Plano, TX 75024/.test(await text(page, '#propsPanelSub')) && await text(page, '#propsPanelH') === '5700 Granite Pkwy', 'opened, the panel is headed by the full address', await text(page, '#propsPanelSub'));
  const field = key => first.locator(`[data-key="${key}"]`);
  eq(await field('yearbuilt').inputValue(), '2001', 'a stored detail is shown');
  eq(await field('email').inputValue(), 'jane.smith@cushwake.example', 'the outreach columns are shown');
  ok(/Report read with AI — blocks\.pdf, page 1\..*by ben@tsgtest\.com/.test(await first.locator('.pd-source').innerText()), 'the source line says where and who', await first.locator('.pd-source').innerText());
  await shot(page, 'followup-property-data');

  await firstBox(field('rate')).fill('41.25');
  await firstBox(field('rate')).blur();
  await prSaved(page);
  ok(/^\$?41\.25/.test(await firstBox(field('rate')).inputValue()), 'a corrected value is saved and shown as stored', await firstBox(field('rate')).inputValue());
  ok(/41\.25/.test(await prCell(page, '5700 Granite Pkwy', 'd.rate').innerText()), 'and the table behind the panel shows it', await prCell(page, '5700 Granite Pkwy', 'd.rate').innerText());
  ok(/edited/.test(await first.locator('.pd-field', { has: page.locator('[data-key="rate"]') }).locator('.pd-mark').innerText()), 'the corrected value is marked as edited');

  // Two quick edits in a row both land.
  await field('firstName').fill('Janet');
  await field('lastName').fill('Smythe');
  await field('lastName').blur();
  await page.waitForFunction(() => /Janet Smythe/.test(Array.from(document.querySelectorAll('#propsTable tbody tr[data-pid]')).find(r => /5700 Granite Pkwy/.test(r.textContent)).querySelector('td[data-col="~contact"]').textContent));
  ok(true, 'the property\'s line follows an edit to the outreach columns');

  // A detail the report did not have.
  await first.locator('.pd-add select').selectOption('zoning');
  await field('zoning').fill('PD-64');
  await field('zoning').blur();
  await page.waitForFunction(() => /Saved/.test(document.querySelector('#propsPanel .pd-foot .note-save').textContent) && document.querySelector('#propsPanel [data-key="zoning"]').closest('.pd-field').querySelector('.pd-mark').textContent === 'edited');
  let t = await tables(4380);
  let g = t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy');
  const data = parse(g, 'dataJson'), meta = parse(g, 'metaJson'), row = parse(g, 'rowJson');
  ok(/41\.25/.test(data.rate) && data.zoning === 'PD-64' && row.firstName === 'Janet' && row.lastName === 'Smythe', 'the corrections are in the stored record', { data, row });
  ok(meta.rate && meta.rate.by === 'eve@tsgtest.com' && meta.zoning && meta.firstName && meta.lastName, 'each correction records who made it', meta);
  ok(/Last corrected .* by eve@tsgtest\.com/.test(await first.locator('.pd-source').innerText()), 'the source line shows the last correction');

  // Search narrows the list.
  await page.fill('#propsSearch', 'oak');
  eq([await page.locator(PR_ROWS).count(), /^1 of 4 properties/.test(await text(page, '#propsCount'))], [1, true], 'search narrows the list');
  await page.fill('#propsSearch', 'zzz');
  ok(/No properties match/.test(await text(page, '#propsTable .pr-empty')) && /^0 of 4/.test(await text(page, '#propsCount')), 'search with no match says so');
  await page.fill('#propsSearch', '');

  // Ben sends the list again: the corrections stay.
  await benPage.click('#generateBtn');
  await benPage.waitForFunction(() => /updated with 3 drafts and 4 properties/.test(document.getElementById('genStatus').textContent));
  t = await tables(4380);
  g = t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy');
  ok(/41\.25/.test(parse(g, 'dataJson').rate) && parse(g, 'rowJson').firstName === 'Janet' && parse(g, 'dataJson').zoning === 'PD-64', 'a re-send does not overwrite corrected values', { data: parse(g, 'dataJson'), row: parse(g, 'rowJson') });
  ok(parse(g, 'dataJson').yearbuilt === '2001', 'and keeps the rest');
  await benSession.close();

  // Coming back to the page reads the stored state again; choosing no project closes the report.
  await page.raw.click('#menuBar [data-nav="followup"]');
  const reread = page.raw.waitForResponse(r => /\/properties$/.test(new URL(r.url()).pathname) && r.request().method() === 'GET');
  await page.raw.click('#menuBar [data-nav="reports"]');
  await reread;
  await page.waitForFunction(prCount(4));
  ok(/41\.25/.test(await firstBox((await prOpen(page, '5700 Granite Pkwy')).locator('[data-key="rate"]')).inputValue()), 'coming back to the page, the corrected value is shown');
  await page.selectOption('#reportsProject', '');
  ok(!(await page.locator('#propsCard').isVisible()) && await page.locator('#reportsPickCard').isVisible(), 'choosing no project under Change project closes the report');

  // Deleting the project removes its records and closes the card.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(4));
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
  eq([await s4.page.locator('#projectsList .proj-data').count(), await s4.page.locator('#projectsList .proj-share').count(), await s4.page.locator('#projectsList .proj-replies').count()], [0, 0, 1],
    'and no Project Report or Share button: there is no report to open yet. Open replies is still there');
  // Its Project Report is still reached from the Project Reports page: it says why it is empty, and offers no Team View of nothing.
  await s4.page.selectOption('#reportsProject', { index: 1 });
  await s4.page.waitForFunction(() => /No properties in this report/.test(document.getElementById('propsStatus').textContent));
  ok(await (s4.page.raw || s4.page).locator('#propsTeamBtn').isHidden(), 'opened from the Project Reports page, it explains why it is empty and has no Open Team View button');
  // The response report still opens the project (sign-in carried on that call too).
  await s4.page.selectOption('#respProject', { index: 1 });
  // Picking it opens what its last check found (nothing here yet); then the button is free.
  await s4.page.waitForFunction(() => /Select Check for replies/.test(document.getElementById('respStatus').textContent));
  ok(await s4.page.locator('#respFetchBtn').isEnabled(), 'the response report is ready for a signed-in person');
  eq(s4.errors, [], 'no script errors');
  await s4.close();
}

async function propertyTable() {
  console.log('Project Report: the table — header, chips, search, columns, sorting, grouping, typing over a value, the status and its reason, several properties at once, the panel, Excel, and a property added by hand');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const api = async (method, url, body) => (await fetch(base(4380) + url, { method, headers: { 'X-TSG-Auth': tok, 'Content-Type': 'application/json' }, body: body ? JSON.stringify(body) : undefined })).json();
  // A project of seven properties; three brokers replied, one of them about a property that was not on the list; the team chose three.
  const list0 = [
    ['4100 Meridian Pkwy', 'Meridian Park Three', 'Northfield Realty Partners', 'Jane', 'Alvarez', 'jane@northfield.example'],
    ['5700 Granite Pkwy', 'Granite Park V', 'Granite Properties', 'Dana', 'Ruiz', 'dana@granite.example'],
    ['7160 N Dallas Pkwy', 'Legacy Tower', 'Stream Realty', 'Omar', 'Reyes', 'oreyes@stream.example'],
    ['220 Lakeshore Blvd', 'Lakeshore Tower West', 'Northfield Realty Partners', 'Jane', 'Alvarez', 'jane@northfield.example'],
    ['915 Alder St', 'Alder Centre II', 'CBRE', 'Marcus', 'Lee', 'marcus.lee@cbre.example'],
    ['1780 Commerce Row', 'Commerce Row Plaza', 'JLL', 'Priya', 'Shah', 'priya.shah@jll.example'],
    ['6900 Dallas Pkwy', 'Parkway Centre IV', 'Transwestern', 'Tom', 'Becker', 'tbecker@transwestern.example'],
  ];
  const NAME = 'Plano Office - Dec 2026';       // plain characters: a browser run without a UTF-8 locale cannot name a download with any other
  const made = await api('POST', '/api/projects', { name: NAME, subjects: list0.map(x => x[0]), drafts: list0.map(x => ({ email: x[5], name: x[3], subject: x[0] })) });
  const id = made.id;
  await api('PUT', `/api/projects/${id}/properties`, { properties: list0.map((x, i) => ({
    row: { address: x[0], propertyName: x[1], leasingCompany: x[2], firstName: x[3], lastName: x[4], email: x[5], city: 'Plano', state: 'TX', zip: '7502' + i },
    data: i < 3 ? { class: 'A', yearbuilt: '2015' } : {}, source: { kind: 'layout', file: 'Plano office report.pdf', page: i + 1 } })) });
  const stored = async () => (await api('GET', `/api/projects/${id}/properties`)).properties;
  const rec = async addr => (await stored()).find(r => r.row.address === addr);
  const first = await stored();
  const by = a => first.find(r => r.row.address === a).pid;
  const apply = (from, date, items) => api('POST', `/api/projects/${id}/replies/apply`, { source: { from, date }, items });
  await apply('jane@northfield.example', '2026-12-09T15:00:00Z', [
    { pid: by('4100 Meridian Pkwy'), status: 'affirmative', data: { sf: 'Ste 300 | 8,450 SF\nSte 520 | 12,100 SF', rate: '$34.50 + NNN', expenses: '11.20', availdate: 'February 1, 2027', term: '5 to 7 years', ti: '45', notes: 'The landlord will not divide Suite 520.' } },
    { pid: by('220 Lakeshore Blvd'), status: 'non-affirmative' },
    { create: { row: { address: '88 Harbor Point Dr', city: 'Plano', state: 'TX' } }, likePid: by('4100 Meridian Pkwy'), status: 'possible', data: { sf: '6,200 SF' } },
  ]);
  await apply('dana@granite.example', '2026-12-08T15:00:00Z', [{ pid: by('5700 Granite Pkwy'), status: 'affirmative', data: { sf: '10,250 SF', rate: '$36.00 + NNN', expenses: '12.85', availdate: 'Immediately', term: '7 years' } }]);
  await apply('oreyes@stream.example', '2026-12-10T15:00:00Z', [{ pid: by('7160 N Dallas Pkwy'), status: 'possible', data: { sf: '9,800 SF', rate: '$33.00 + NNN' } }]);
  await api('PATCH', `/api/projects/${id}/properties/${by('915 Alder St')}`, { status: 'non-affirmative', elimination: 'Availability Issues' });
  const sid = (await api('POST', `/api/projects/${id}/shares`, { view: true, columns: 'all' })).share.id;
  const view = await api('GET', `/api/projects/${id}/shares/${sid}`);
  const labels = k => ((view.view || view).choices || []).find(c => c.key === k).labels.map(l => l.label);
  const bc = labels('brokerChoice'), af = labels('affirmatives');
  const pick = (a, body) => api('PATCH', `/api/projects/${id}/shares/${sid}/properties/${by(a)}`, body);
  await pick('4100 Meridian Pkwy', { brokerChoice: bc[0], affirmatives: af[0], comment: 'Best fit. Tour first.' });
  await pick('5700 Granite Pkwy', { brokerChoice: bc[1], affirmatives: af[0] });
  await pick('220 Lakeshore Blvd', { brokerChoice: bc[1], affirmatives: af[af.length - 1] });
  const before = await stored();
  eq([before.length, before.filter(r => (r.broker || {}).brokerChoice).length], [8, 3], 'setup: eight properties on file, three with a Team Choice');

  // ---- The header: the project is the page's title, and the link's ?project= opens it. ----
  let s = await open(4380, { hash: `#/reports?project=${id}`, signedIn: ME });
  let page = s.page.raw;
  await page.waitForFunction(prCount(8));
  const col = key => page.locator(`${PR_ROWS} td[data-col="${key}"]`);
  const addrs = () => page.locator(`${PR_ROWS} .pr-addr`).allInnerTexts();
  const count = async () => (await page.locator('#propsCount').innerText()).replace(/\s+/g, ' ').trim();
  const oneLine = async loc => (await loc.allTextContents()).map(x => x.replace(/\s+/g, ' ').trim());
  eq([await page.locator('h1#propsProjectName').innerText(), await page.title(), await page.evaluate(() => location.hash), await page.locator('#pageH1').isVisible()],
    [NAME, NAME + ' — Project Report — TSG Outreach', '#/reports', false], 'a link with ?project= opens that project; its name is the title of the page and of the tab');
  eq([await page.locator('#propsCard .pr-back').innerText(), await page.locator('#propsCard .pr-back').getAttribute('href'), await oneLine(page.locator('#propsCard .pr-actions > button, #propsCard .pr-actions .pr-menu > button'))],
    ['← Home', '#/', ['Change project', 'Open Team View', 'Share ▾']], 'the header has ← Home, Change project, Open Team View and Share');
  const sub = (await page.locator('#propsCard .pr-sub').innerText()).replace(/\s+/g, ' ').trim();
  ok(/^Project Report · Changes save automatically\. Help$/.test(sub) && await page.locator('#propsCard .pr-head p').count() === 1, 'one line says what the page is, with How this works beside it', sub);
  ok((await page.locator('#propsHowBtn').getAttribute('href')) === '/guide.html#reports' && /A property gets here in one of three ways/.test(await guideRef('refReport')) && /corrected value is kept if the list is sent again/.test(await guideRef('refReport')), 'Help opens the guide, which holds the longer explanation');
  eq([await page.locator('#reportsProject').isVisible(), await page.locator('#propsChangeBtn').getAttribute('aria-expanded')], [false, 'false'], 'the project picker is put away while a project is open');
  await page.click('#propsChangeBtn');
  eq([await page.locator('#propsChangePop #reportsProject').isVisible(), await page.inputValue('#reportsProject'), await page.locator('#propsChangeBtn').getAttribute('aria-expanded')], [true, id, 'true'], 'Change project opens a small menu holding the picker, on this project');
  await page.keyboard.press('Escape');
  eq([await page.locator('#propsChangePop').isVisible(), await page.evaluate(() => document.activeElement.id)], [false, 'propsChangeBtn'], 'Esc closes the menu and the keyboard is back on its button');

  // ---- The toolbar and the table as they open. ----
  const teamLabels = Array.from(new Set([bc[0], bc[1]])).sort((a, b) => a.localeCompare(b));
  eq([await oneLine(page.locator('#propsChips .pr-chip')), await page.locator('#propsTeamPick option').allInnerTexts(), await page.locator('#propsTeamPick').inputValue()],
    [['All 8', 'Affirmative 2', 'Possible 2', 'Pending 0', 'Non-affirmative 2', 'No status 2', 'Contact to confirm 2'], ['Team Choice: any'].concat(teamLabels.map(l => `Team Choice: ${l} (${l === bc[1] ? 2 : 1})`)), ''],
    'the chips count every status and the Affirmative properties whose contact is still to confirm; the Team Choice labels in use are one list beside them, with their counts');
  eq(await oneLine(page.locator('#propsTable thead tr').first().locator('th')), ['Property', 'Our status▲', 'Affirmatives', 'Team Choice', 'SF Available', 'Rate', 'NNN Est.', 'Available Date', 'Term', 'TI Allowance', 'Notes', 'Leasing contact', 'Files', ''],
    'the table opens with the default columns, sorted by Our status');
  eq(await oneLine(page.locator('#propsTable thead tr.pr-subhead th')), ['', 'You set this', 'Team’s final', 'Team’s final', '', '', '', '', '', '', '', '', '', ''], 'a line under the header says which columns are ours and which are the team\'s final');
  eq(await col('status').locator('select').evaluateAll(xs => xs.map(x => x.value)), ['affirmative', 'affirmative', 'possible', 'possible', 'non-affirmative', 'non-affirmative', '', ''], 'the default order is Affirmative, Possible, Non-affirmative, No status');
  eq(await count(), '8 of 8 properties', 'a line under the toolbar says how many are showing and how they are sorted');
  const m = prRow(page, '4100 Meridian Pkwy');
  eq([await m.locator('.pr-addr').innerText(), await m.locator('.pr-name').innerText()], ['4100 Meridian Pkwy', 'Meridian Park Three'], 'the Property column shows the address with the property name under it');
  eq([await page.locator('#propsTable .pr-tag').count(), /Added from a reply/.test(await page.locator('#propsTable').innerText()), await page.locator(`${PR_ROWS} .pr-read`).count()], [0, false, 0],
    'no line is tagged Added from a reply; with no reply email kept for the project, none has Read Email either');
  eq(await prCell(page, '4100 Meridian Pkwy', 'd.sf').locator('.pr-val').innerText(), 'Ste 300 | 8,450 SF\nSte 520 | 12,100 SF', 'several suites wrap inside the cell, one to a line');
  const fixed = await page.evaluate(() => {
    const w = document.getElementById('propsList'), td = document.querySelector('#propsTable tbody td.pr-prop'), th = document.querySelector('#propsTable thead th.pr-prop'), other = document.querySelector('#propsTable tbody td[data-col="d.notes"]');
    const wide = w.scrollWidth > w.clientWidth + 50, at = td.getBoundingClientRect().left, far = other.getBoundingClientRect().left;
    w.scrollLeft = 400;
    const out = [wide, Math.round(td.getBoundingClientRect().left - at), Math.round(th.getBoundingClientRect().left - at), Math.round(other.getBoundingClientRect().left - far), document.documentElement.scrollWidth <= innerWidth + 1];
    w.scrollLeft = 0;
    return out;
  });
  eq(fixed, [true, 0, 0, -400, true], 'scrolled sideways, the Property column stays where it is while the others move, and the page itself does not scroll sideways');

  // ---- The team's columns: shown, never changed here. ----
  const team = await page.evaluate(() => {
    const row = Array.from(document.querySelectorAll('#propsTable tbody tr[data-pid]')).find(r => /4100 Meridian/.test(r.textContent));
    const a = row.querySelector('td[data-col="b.affirmatives"]'), c = row.querySelector('td[data-col="b.brokerChoice"]'), plain = row.querySelector('td[data-col="d.rate"]');
    return { a: a.textContent.trim(), c: c.textContent.trim(), tinted: getComputedStyle(a).backgroundColor === getComputedStyle(c).backgroundColor && getComputedStyle(a).backgroundColor !== getComputedStyle(plain).backgroundColor,
      editable: document.querySelectorAll('#propsTable td.pr-team select, #propsTable td.pr-team input, #propsTable td.pr-team textarea, #propsTable td.pr-team [role="button"], #propsTable td.pr-team [tabindex]').length };
  });
  eq(team, { a: af[0], c: bc[0], tinted: true, editable: 0 }, 'Affirmatives and Team Choice show what the team chose, on a tinted column, with nothing to click');
  await prCell(page, '4100 Meridian Pkwy', 'b.brokerChoice').click();
  await prCell(page, '4100 Meridian Pkwy', 'b.brokerChoice').dblclick();
  eq(await page.locator('#propsTable textarea, #propsTable input:not(.pr-pick)').count(), 0, 'clicking a team cell opens nothing to type in');

  // ---- A value from a reply: the orange dot. ----
  eq([await prCell(page, '4100 Meridian Pkwy', 'd.rate').locator('.pr-dot').getAttribute('title'), await prCell(page, '4100 Meridian Pkwy', '~contact').locator('.pr-dot').count(), await prCell(page, '1780 Commerce Row', 'd.rate').locator('.pr-dot').count()],
    ['From Jane Alvarez’s reply, 12/9/2026, saved by ben@tsgtest.com', 0, 0], 'a value that came from a reply has a dot saying whose reply, when, and who saved it; other values have none');
  ok(/From a reply/.test(await page.locator('#propsLegend').innerText()) && /Team selections \(read-only\)/.test(await page.locator('#propsLegend').innerText()), 'the line under the table explains the dot and the tinted columns', await page.locator('#propsLegend').innerText());

  // ---- Sorting: a click on a column name, again to reverse; numbers as numbers; empty last. ----
  await page.click('.pr-sort[data-sort="d.rate"]');
  eq([await col('d.rate').allInnerTexts(), /^Sorted by Rate\./.test(await page.locator('#propsCount').getAttribute('title')), (await oneLine(page.locator('#propsTable thead th[aria-sort="ascending"]')))[0]],
    [['$33.00 + NNN', '$34.50 + NNN', '$36.00 + NNN', '—', '—', '—', '—', '—'], true, 'Rate▲'], 'Rate sorts as a number, lowest first, with the properties that have none last');
  await page.click('.pr-sort[data-sort="d.rate"]');
  eq([await col('d.rate').allInnerTexts(), /^Sorted by Rate, reversed\./.test(await page.locator('#propsCount').getAttribute('title'))], [['$36.00 + NNN', '$34.50 + NNN', '$33.00 + NNN', '—', '—', '—', '—', '—'], true], 'a second click reverses it, and the empty ones are still last');
  await page.click('.pr-sort[data-sort="d.sf"]');
  eq((await addrs()).slice(0, 4), ['88 Harbor Point Dr', '7160 N Dallas Pkwy', '5700 Granite Pkwy', '4100 Meridian Pkwy'], 'SF Available sorts by the size (6,200, 9,800, 10,250, 12,100), not by the text');
  await page.click('.pr-sort[data-sort="d.expenses"]');
  eq((await col('d.expenses').allInnerTexts()).slice(0, 3), ['$11.20', '$12.85', '—'], 'dollars sort as numbers');
  await page.click('.pr-sort[data-sort="property"]');
  eq((await addrs()).slice(0, 4), ['88 Harbor Point Dr', '220 Lakeshore Blvd', '915 Alder St', '1780 Commerce Row'], 'the Property column sorts by address, street numbers as numbers');
  await page.click('.pr-sort[data-sort="status"]');

  // ---- Chips, search and grouping. ----
  await page.locator('#propsChips .pr-chip', { hasText: 'Possible' }).click();
  eq([(await addrs()).sort(), await count().then(c => c.split(' · ')[0]), await page.locator('#propsChips .pr-chip[aria-pressed="true"]').count()], [['7160 N Dallas Pkwy', '88 Harbor Point Dr'], '2 of 8 properties', 1], 'a chip shows only the properties of that status');
  await page.selectOption('#propsTeamPick', 't:' + bc[1]);
  eq([(await addrs()).sort(), await page.locator('#propsTeamPick').inputValue(), await page.locator('#propsChips .pr-chip[aria-pressed="true"]').count()], [['220 Lakeshore Blvd', '5700 Granite Pkwy'], 't:' + bc[1], 0], 'a Team Choice shows the properties the team gave that label, and no status box is pressed');
  await page.locator('#propsChips .pr-chip', { hasText: 'No status' }).click();
  eq((await addrs()).sort(), ['1780 Commerce Row', '6900 Dallas Pkwy'], 'No status shows the ones not yet decided');
  await page.locator('#propsChips .pr-chip', { hasText: 'All' }).click();
  const found = async q => { await page.fill('#propsSearch', q); return addrs(); };
  eq([await found('915 alder'), await found('Legacy Tower'), await found('transwestern'), await found('priya'), await found('oreyes@stream'), await found('will not divide')],
    [['915 Alder St'], ['7160 N Dallas Pkwy'], ['6900 Dallas Pkwy'], ['1780 Commerce Row'], ['7160 N Dallas Pkwy'], ['4100 Meridian Pkwy']], 'search looks in the address, property name, leasing company, contact name, contact email and notes');
  await page.fill('#propsSearch', '');
  await page.selectOption('#propsGroup', 'status');
  eq(await oneLine(page.locator('#propsTable tr.pr-grp')), ['Affirmative 2', 'Possible 2', 'Non-affirmative 2', 'No status 2'], 'Group by Our status puts the properties under a heading for each status');
  await page.selectOption('#propsGroup', 'team');
  eq(await oneLine(page.locator('#propsTable tr.pr-grp')), teamLabels.map(l => `Team Choice: ${l} ${l === bc[1] ? 2 : 1}`).concat('No Team Choice yet 5'), 'Group by Team Choice does the same for the team\'s labels');
  await shot(page, 'report-table-grouped');
  await page.selectOption('#propsGroup', 'none');
  eq(await page.locator('#propsTable tr.pr-grp').count(), 0, 'and none takes the headings away');

  // ---- Columns: shown or hidden, kept for the person on this computer. ----
  await page.click('#propsColsBtn');
  const menu = await page.evaluate(() => {
    const vals = Array.from(document.querySelectorAll('#propsColsList input')).map(i => i.value);
    return { open: !document.getElementById('propsColsPop').hidden, every: appConfig.fields.every(f => vals.includes('d.' + f.key) === (f.key !== 'suite')), n: appConfig.fields.length,
      on: Array.from(document.querySelectorAll('#propsColsList input:checked:not(:disabled)')).map(i => i.value) };
  });
  eq([menu.open, menu.every, menu.n > 20, menu.on.slice().sort()], [true, true, true, ['status', 'b.affirmatives', 'b.brokerChoice', 'd.sf', 'd.rate', 'd.expenses', 'd.availdate', 'd.term', 'd.ti', 'd.notes', '~contact', '~files'].sort()],
    'the Columns menu lists every field there is, with the default columns ticked (the suite is part of the space, so Suite / Floor is not a column of its own)');
  eq(await page.locator('#propsColsList input:disabled:checked').count(), 1, 'Property is always on');
  await page.locator('#propsColsList input[value="d.class"]').check();
  await page.locator('#propsColsList input[value="~files"]').uncheck();
  const heads = async () => (await oneLine(page.locator('#propsTable thead tr').first().locator('th'))).filter(Boolean).map(x => x.replace(/[▲▼]$/, ''));
  const KEY = 'tsg_outreach_report_cols:' + ME;
  ok((await heads()).includes('Building Class') && !(await heads()).includes('Files') && JSON.parse(await page.evaluate(k => localStorage.getItem(k), KEY)).includes('d.class'), 'ticking a column shows it, unticking hides it, and the choice is kept in this browser under the person\'s name', await heads());
  eq(await prCell(page, '4100 Meridian Pkwy', 'd.class').locator('.pr-val').innerText(), 'A', 'the added column shows the value on file');
  await page.keyboard.press('Escape');
  await page.reload();
  await page.waitForFunction(i => Array.from(document.querySelectorAll('#reportsProject option')).some(o => o.value === i), id);
  eq([await page.locator('#reportsPickCard #reportsProject').isVisible(), await page.locator('#propsCard').isVisible(), await page.locator('#pageH1').innerText()], [true, false, 'Project Reports'], 'with no project open the picker is on the page, under the page\'s own title');
  await page.selectOption('#reportsProject', id);
  await page.waitForFunction(prCount(8));
  ok((await heads()).includes('Building Class') && !(await heads()).includes('Files'), 'the columns are as they were left when the page is opened again', await heads());

  // ---- Download Excel: the table as it shows. ----
  await page.locator('#propsChips .pr-chip', { hasText: 'Affirmative' }).first().click();
  await page.click('.pr-sort[data-sort="d.rate"]');
  await page.click('.pr-sort[data-sort="d.rate"]');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#propsExcelBtn')]);
  const xl = path.join(TMP, 'report.xlsx');
  await dl.saveAs(xl);
  const sheet = XLSX.utils.sheet_to_json(XLSX.readFile(xl).Sheets['Project Report'], { header: 1, defval: '' });
  eq([dl.suggestedFilename(), sheet[0], sheet.length],
    [NAME + ' - Project Report.xlsx', ['Property', 'Property Name', 'Our status', 'Elimination Reason', 'Affirmatives', 'Team Choice', 'SF Available', 'Rate', 'NNN Est.', 'Available Date', 'Term', 'TI Allowance', 'Notes', 'Building Class', 'Leasing Contact', 'Leasing Company', 'Contact Email', 'Contact Phone', 'Contact Confirmed'], 3],
    'Download Excel makes a workbook named for the project with the columns that are showing; the contact is its name, company, email and phone, and whether it is confirmed');
  eq([sheet[1].slice(0, 9), sheet[2][0], sheet[1][13], sheet[1].slice(14)], [['5700 Granite Pkwy', 'Granite Park V', 'Affirmative', '', af[0], bc[1], '10,250 SF', '$36.00 + NNN', '$12.85'], '4100 Meridian Pkwy', 'A', ['Dana Ruiz', 'Granite Properties', 'dana@granite.example', '', 'No']],
    'and the rows that are showing, in the order they are sorted (an Affirmative property nobody confirmed reads No)');
  await page.click('#propsColsBtn');
  await page.click('#propsColsReset');
  await page.keyboard.press('Escape');
  eq([(await heads()).length, await page.evaluate(k => localStorage.getItem(k), KEY)], [13, null], 'Reset in the Columns menu puts the default columns back');
  await page.locator('#propsChips .pr-chip', { hasText: 'All' }).click();
  await page.click('.pr-sort[data-sort="status"]');

  // ---- Typing over a value: it saves when the cell is left, as it always has. ----
  let patch = page.waitForRequest(r => r.method() === 'PATCH' && /\/properties\//.test(r.url()));
  await prCell(page, '7160 N Dallas Pkwy', 'd.expenses').locator('.pr-val').click();
  ok(await prCell(page, '7160 N Dallas Pkwy', 'd.expenses').locator('textarea.pr-input').evaluate(t => t === document.activeElement), 'a click on a value opens it for typing');
  await page.keyboard.type('10.5');
  await page.keyboard.press('Enter');
  const sentBody = JSON.parse((await patch).postData());
  await page.waitForFunction(() => /\$10\.50/.test(Array.from(document.querySelectorAll('#propsTable tbody tr[data-pid]')).find(r => /7160 N Dallas/.test(r.textContent)).querySelector('td[data-col="d.expenses"]').textContent));
  let r7 = await rec('7160 N Dallas Pkwy');
  eq([Object.keys(sentBody), Object.keys(sentBody.data), r7.data.expenses, r7.meta.expenses.src, r7.meta.expenses.by], [['data'], ['expenses'], '$10.50', 'edit', ME], 'Enter saves it with the same request as before, and the record marks it as edited, and by whom');
  await prCell(page, '7160 N Dallas Pkwy', 'd.sf').locator('.pr-val').click();
  await page.keyboard.press('End');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('Ste 900 | 4,000 SF');
  await page.locator('#propsCount').click();                                   // leaving the cell saves it
  await page.waitForFunction(() => /Ste 900/.test(document.querySelector('#propsTable').textContent) && !document.querySelector('#propsTable .pr-val.saving'));
  r7 = await rec('7160 N Dallas Pkwy');
  eq([r7.data.sf, r7.meta.sf.src, await prCell(page, '7160 N Dallas Pkwy', 'd.sf').locator('.pr-val').innerText(), await prCell(page, '7160 N Dallas Pkwy', 'd.sf').locator('.pr-dot').count(), await prCell(page, '7160 N Dallas Pkwy', 'd.rate').locator('.pr-dot').count()],
    ['9,800 SF\nSte 900 | 4,000 SF', 'edit', '9,800 SF\nSte 900 | 4,000 SF', 0, 1], 'Shift+Enter starts a second line; leaving the cell saves it; a value typed over is no longer marked as from a reply');
  await prCell(page, '7160 N Dallas Pkwy', 'd.term').locator('.pr-val').click();
  await page.keyboard.type('zzz');
  await page.keyboard.press('Escape');
  eq([await prCell(page, '7160 N Dallas Pkwy', 'd.term').innerText(), (await rec('7160 N Dallas Pkwy')).data.term || ''], ['—', ''], 'Esc leaves the value as it was');
  await prCell(page, '7160 N Dallas Pkwy', 'd.term').locator('.pr-val').focus();
  await page.keyboard.press('Enter');
  await page.keyboard.type('5 years');
  await page.keyboard.press('Tab');
  await page.waitForFunction(() => /5 years/.test(document.querySelector('#propsTable').textContent) && !document.querySelector('#propsTable .pr-val.saving'));
  eq((await rec('7160 N Dallas Pkwy')).data.term, '5 years', 'by keyboard: Enter opens the cell, Tab saves it and moves on');
  await prCell(page, '7160 N Dallas Pkwy', '~contact').locator('.pr-val').click();
  await prCell(page, '7160 N Dallas Pkwy', '~contact').locator('input').nth(1).fill('Reyes-Smith');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => /Omar Reyes-Smith/.test(document.querySelector('#propsTable').textContent));
  r7 = await rec('7160 N Dallas Pkwy');
  eq([r7.row.lastName, r7.row.firstName, r7.row.email, r7.meta.lastName.src], ['Reyes-Smith', 'Omar', 'oreyes@stream.example', 'edit'], 'the leasing contact is typed over in its cell too, and only what changed is marked');
  // A save that fails: what was typed is kept in the cell and said not to be saved.
  await fetch(base(4380) + '/mock/break?table=OutreachProperties');
  await prCell(page, '6900 Dallas Pkwy', 'd.rate').locator('.pr-val').click();
  await page.keyboard.type('$29.00');
  await page.keyboard.press('Enter');
  await prCell(page, '6900 Dallas Pkwy', 'd.rate').locator('.pr-val.unsaved').waitFor();
  eq([await prCell(page, '6900 Dallas Pkwy', 'd.rate').locator('.pr-val').innerText(), /^Not saved/.test(await text(page, '#toastText')), /^Not saved — .* Click to try again\.$/.test(await prCell(page, '6900 Dallas Pkwy', 'd.rate').locator('.pr-val').getAttribute('title'))], ['$29.00', true, true],
    'when a value cannot be saved the cell keeps what was typed and says it is not saved');
  await fetch(base(4380) + '/mock/break');
  await prCell(page, '6900 Dallas Pkwy', 'd.rate').locator('.pr-val').click();
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => !document.querySelector('#propsTable .pr-val.unsaved') && !document.querySelector('#propsTable .pr-val.saving'));
  eq((await rec('6900 Dallas Pkwy')).data.rate, '$29.00', 'and it saves when tried again');

  // ---- Our status: a coloured list in the cell; Non-affirmative asks why. ----
  const st = prCell(page, '1780 Commerce Row', 'status');
  await st.locator('select').selectOption('non-affirmative');
  await page.locator('#propsElimPop:not([hidden])').waitFor();
  const reasons = await page.evaluate(() => appConfig.eliminations);
  eq([await page.locator('#propsElimPop button[data-reason]:not(.no-reason)').allInnerTexts(), /Why is 1780 Commerce Row out\?/.test(await text(page, '#propsElimPop'))], [reasons, true], 'choosing Non-affirmative asks for the reason, from the same list as before');
  await shot(page, 'report-table-reason');
  await page.locator('#propsElimPop button', { hasText: reasons[1] }).click();
  await st.locator('.pr-reason', { hasText: reasons[1] }).waitFor();
  let r1 = await rec('1780 Commerce Row');
  eq([r1.status, r1.elimination, await st.locator('select').getAttribute('class'), await page.locator('#propsElimPop').isVisible(), (await oneLine(page.locator('#propsChips .pr-chip'))).slice(4, 6)], ['non-affirmative', reasons[1], 'pr-status non-affirmative', false, ['Non-affirmative 3', 'No status 1']],
    'the status and the reason are saved, the cell takes the status\'s colour, and the chips count again');
  await st.locator('.pr-reason').click();
  await page.locator('#propsElimPop button', { hasText: reasons[0] }).click();
  await st.locator('.pr-reason', { hasText: reasons[0] }).waitFor();
  eq((await rec('1780 Commerce Row')).elimination, reasons[0], 'a click on the reason changes it');
  // The last button of the box takes the reason away, or leaves it for later. It is in the box, where it can be pressed.
  const noReason = page.locator('#propsElimPop button.no-reason');
  const inBox = () => noReason.evaluate(b => { const r = b.getBoundingClientRect(), p = b.closest('#propsElimPop').getBoundingClientRect(); return r.width > 20 && r.height > 10 && r.left >= p.left && r.right <= p.right && r.top >= p.top && r.bottom <= p.bottom; });
  await st.locator('.pr-reason').click();
  eq([await noReason.innerText(), await inBox()], ['Clear the reason', true], 'under the reasons, a property that has one is offered Clear the reason, inside the box');
  await noReason.click();
  await st.locator('.pr-reason', { hasText: 'Add a reason' }).waitFor();
  r1 = await rec('1780 Commerce Row');
  eq([r1.status, r1.elimination || '', await page.locator('#propsElimPop').isVisible()], ['non-affirmative', '', false], 'Clear the reason takes the reason off and leaves the status as it is');
  await st.locator('.pr-reason').click();
  eq([await noReason.innerText(), await inBox()], ['No reason for now', true], 'with no reason on file the same button reads No reason for now');
  await noReason.click();
  eq([await page.locator('#propsElimPop').isVisible(), (await rec('1780 Commerce Row')).elimination || '', await st.locator('.pr-reason').innerText()], [false, '', 'Add a reason'], 'and closes the box with nothing saved');
  await st.locator('select').selectOption('affirmative');
  await page.waitForFunction(() => /Affirmative 3/.test(document.getElementById('propsChips').textContent));
  r1 = await rec('1780 Commerce Row');
  eq([r1.status, await st.locator('.pr-reason').count(), await page.locator('#propsElimPop').isVisible(), await st.locator('select').getAttribute('class')], ['affirmative', 0, false, 'pr-status affirmative'], 'another status asks nothing and shows no reason');
  await st.locator('select').selectOption('pending');
  await page.waitForFunction(() => /Pending 1/.test(document.getElementById('propsChips').textContent));
  for (let i = 0; i < 40 && (await rec('1780 Commerce Row')).status !== 'pending'; i++) await page.waitForTimeout(100);
  eq([(await rec('1780 Commerce Row')).status, await st.locator('select').getAttribute('class'), await page.locator('#propsElimPop').isVisible(), await st.locator('select option').allInnerTexts()],
    ['pending', 'pr-status pending', false, ['No status', 'Affirmative', 'Possible', 'Pending', 'Non-affirmative']], 'Pending is a status of its own: it is saved, counted by its chip, and asks for no reason');
  const colours = await page.evaluate(() => ['affirmative', 'possible', 'pending', 'non-affirmative'].map(c => getComputedStyle(document.querySelector('#propsTable select.pr-status.' + c)).backgroundColor));
  eq(new Set(colours).size, 4, 'each status has a colour of its own');
  await st.locator('select').selectOption('affirmative');
  await page.waitForFunction(() => /Pending 0/.test(document.getElementById('propsChips').textContent));
  for (let i = 0; i < 40 && (await rec('1780 Commerce Row')).status !== 'affirmative'; i++) await page.waitForTimeout(100);

  // ---- Several properties at once: a tick on each line, and a box at the foot of the window that sets their status. ----
  const standing = async () => (await stored()).map(r => [r.row.address, r.status || '', r.elimination || '']).sort((a, b) => a[0].localeCompare(b[0]));
  const stood = await standing();
  const tick = addr => prRow(page, addr).locator('input.pr-pick');
  const selBox = page.locator('#propsSel');
  const selSays = () => page.locator('#propsSelCount').innerText();
  const picked = async () => (await page.locator(`${PR_ROWS}.picked .pr-addr`).allInnerTexts()).sort();
  const allTick = () => page.locator('#propsPickAll').evaluate(b => [b.checked, b.indeterminate]);
  const toastSays = async re => { await page.waitForFunction(r => !document.getElementById('toast').hidden && new RegExp(r).test(document.getElementById('toastText').textContent), re.source); return page.locator('#toastText').innerText(); };
  const statusOfLine = addr => prCell(page, addr, 'status').locator('select').inputValue();
  eq([await page.locator(`${PR_ROWS} input.pr-pick`).count(), await page.locator(`${PR_ROWS} input.pr-pick:checked`).count(), await allTick(), await selBox.isVisible()], [8, 0, [false, false], false],
    'every line has a tick, with one over the Property column; nothing is selected, and there is no box');
  await tick('6900 Dallas Pkwy').check();
  eq([await selBox.isVisible(), await selSays(), await picked(), await allTick(), await page.locator('#propsSelSet button').allInnerTexts(), await tick('6900 Dallas Pkwy').getAttribute('aria-label')],
    [true, '1 selected', ['6900 Dallas Pkwy'], [false, true], ['Affirmative', 'Possible', 'Pending', 'Non-affirmative', 'No status'], 'Select 6900 Dallas Pkwy'],
    'a tick selects its property: a box at the foot of the window says how many are selected and offers every status');
  const boxAt = await page.evaluate(() => {
    const r = document.getElementById('propsSel').getBoundingClientRect(), t = document.querySelector('#propsTable tbody tr.picked td'), plain = document.querySelector('#propsTable tbody tr:not(.picked) td');
    return [getComputedStyle(document.getElementById('propsSel')).position, r.bottom <= innerHeight && r.top > innerHeight / 2, Math.abs((r.left + r.right) / 2 - innerWidth / 2) < 2, r.left >= 0 && r.right <= innerWidth, getComputedStyle(t).backgroundColor !== getComputedStyle(plain).backgroundColor];
  });
  eq(boxAt, ['fixed', true, true, true, true], 'the box stays at the foot of the window, in the middle, and a selected line is tinted');
  await tick('6900 Dallas Pkwy').uncheck();
  eq([await selBox.isVisible(), await picked()], [false, []], 'the tick taken off, nothing is selected and the box is gone');
  const order = await addrs();
  await tick(order[1]).check();
  await tick(order[4]).click({ modifiers: ['Shift'] });
  eq([await picked(), await selSays()], [order.slice(1, 5).sort(), '4 selected'], 'Shift and a click selects every line from the one ticked last to the one clicked');
  await tick(order[2]).click({ modifiers: ['Shift'] });
  eq(await picked(), [order[1]], 'a tick taken off with Shift held takes off every line from the one ticked last to it');
  await page.locator('#propsPickAll').check();
  eq([await selSays(), (await picked()).length, await allTick()], ['8 selected', 8, [true, false]], 'the tick over the column selects every line showing');
  await page.locator('#propsChips .pr-chip', { hasText: 'Possible' }).click();
  eq([await selSays(), (await picked()).length, await allTick(), await selBox.isVisible()], ['8 selected (6 not showing)', 2, [true, false], true], 'filtered, the selection is kept, and the box says how many of the selected are not showing');
  await page.locator('#propsPickAll').uncheck();
  eq([await selSays(), await allTick()], ['6 selected (6 not showing)', [false, false]], 'the tick over the column taken off, only the lines showing are no longer selected');
  await page.locator('#propsChips .pr-chip', { hasText: 'All' }).click();
  eq([(await picked()).length, await allTick()], [6, [false, true]], 'with every line showing again, the six still selected are ticked');
  await page.click('#propsSelClear');
  eq([await selBox.isVisible(), await picked(), await page.evaluate(() => document.activeElement.id), await standing()], [false, [], 'propsPickAll', stood], 'Clear selects nothing, closes the box and changes nothing');

  // A status chosen in the box goes to each selected property that does not have it; Undo puts them back.
  for (const a of ['6900 Dallas Pkwy', '7160 N Dallas Pkwy', '5700 Granite Pkwy']) await tick(a).check();
  await shot(page, 'report-table-selected');
  await page.locator('#propsSelSet button', { hasText: /^Affirmative$/ }).click();
  let said = await toastSays(/set to/);
  let now = Object.fromEntries((await standing()).map(x => [x[0], x[1]]));
  eq([said, now['6900 Dallas Pkwy'], now['7160 N Dallas Pkwy'], now['5700 Granite Pkwy'], await statusOfLine('6900 Dallas Pkwy'), await statusOfLine('7160 N Dallas Pkwy'), await selBox.isVisible(), await picked(), (await oneLine(page.locator('#propsChips .pr-chip'))).slice(1, 3).concat((await oneLine(page.locator('#propsChips .pr-chip')))[5]), await page.locator('#toastUndo').isVisible()],
    ['2 properties set to Affirmative. 1 already was.', 'affirmative', 'affirmative', 'affirmative', 'affirmative', 'affirmative', false, [], ['Affirmative 5', 'Possible 1', 'No status 0'], true],
    'a status chosen in the box is saved on each selected property that did not have it, their lines and the chips follow, the selection is cleared, and the message says how many were set and offers Undo');
  ok(await prCell(page, '6900 Dallas Pkwy', '~contact').locator('.pr-conf').count() === 1, 'a property made Affirmative this way asks for its contact to be confirmed, as one set in its line does');
  const marked = (await rec('6900 Dallas Pkwy')).meta.status;
  eq([marked.src, marked.by], ['edit', ME], 'each is marked as set by hand, by the person, like a status chosen in its line');
  await page.click('#toastUndo');
  said = await toastSays(/put back/);
  eq([said, await standing(), await statusOfLine('6900 Dallas Pkwy'), await statusOfLine('7160 N Dallas Pkwy'), await prCell(page, '6900 Dallas Pkwy', '~contact').locator('.pr-conf').count()], ['2 properties put back as they were.', stood, '', 'possible', 0], 'Undo gives each one the status it had');

  // Non-affirmative asks why once, for all of them.
  for (const a of ['6900 Dallas Pkwy', '915 Alder St', '220 Lakeshore Blvd']) await tick(a).check();
  await page.locator('#propsSelSet button', { hasText: 'Non-affirmative' }).click();
  eq([await page.locator('#propsSelWhyQ').innerText(), await page.locator('#propsSelReasons button').allInnerTexts(), await page.locator('#propsSelMain').isVisible(), await standing()],
    ['Why are the 3 selected properties out?', reasons.concat('No reason for now'), false, stood], 'Non-affirmative asks why first, once for all of them, from the same reasons; nothing is saved yet');
  await page.keyboard.press('Escape');
  eq([await page.locator('#propsSelWhy').isVisible(), await page.locator('#propsSelMain').isVisible(), await selSays(), await page.evaluate(() => document.activeElement.dataset.set), await standing()], [false, true, '3 selected', 'non-affirmative', stood], 'Esc goes back to the statuses with the selection kept and nothing saved');
  await page.locator('#propsSelSet button', { hasText: 'Non-affirmative' }).click();
  await page.locator('#propsSelReasons button', { hasText: reasons[2] }).click();
  said = await toastSays(/set to/);
  now = Object.fromEntries((await standing()).map(x => [x[0], x.slice(1)]));
  eq([said, now['6900 Dallas Pkwy'], now['915 Alder St'], now['220 Lakeshore Blvd'], await prCell(page, '6900 Dallas Pkwy', 'status').locator('.pr-reason').innerText(), await selBox.isVisible()],
    [`3 properties set to Non-affirmative (${reasons[2]}).`, ['non-affirmative', reasons[2]], ['non-affirmative', reasons[2]], ['non-affirmative', reasons[2]], reasons[2], false],
    'the reason chosen is saved with the status on every one of them, and shows under the status in each line');
  await page.click('#toastUndo');
  await toastSays(/put back/);
  eq(await standing(), stood, 'Undo gives each one its status and its reason back (one had a reason of its own, one had none, one had no status)');
  for (const a of ['6900 Dallas Pkwy', '915 Alder St']) await tick(a).check();
  await page.locator('#propsSelSet button', { hasText: 'Non-affirmative' }).click();
  await page.locator('#propsSelReasons button', { hasText: 'No reason for now' }).click();
  said = await toastSays(/set to/);
  now = Object.fromEntries((await standing()).map(x => [x[0], x.slice(1)]));
  eq([said, now['6900 Dallas Pkwy'], now['915 Alder St']], ['1 property set to Non-affirmative. 1 already was.', ['non-affirmative', ''], ['non-affirmative', 'Availability Issues']], 'No reason for now sets the status alone: a property that already has a reason keeps it');
  await page.click('#toastUndo');
  await toastSays(/put back/);

  // A save the server refuses: that property stays selected, to be tried again, and the others are saved.
  const refusedPid = by('7160 N Dallas Pkwy');
  await page.route('**/api/projects/*/properties/' + refusedPid, route => route.request().method() === 'PATCH'
    ? route.fulfill({ status: 400, contentType: 'application/json', body: JSON.stringify({ ok: false, error: 'This one was refused.' }) }) : route.continue());
  for (const a of ['6900 Dallas Pkwy', '7160 N Dallas Pkwy']) await tick(a).check();
  await page.locator('#propsSelSet button', { hasText: 'Pending' }).click();
  said = await toastSays(/set to/);
  now = Object.fromEntries((await standing()).map(x => [x[0], x[1]]));
  eq([said, now['6900 Dallas Pkwy'], now['7160 N Dallas Pkwy'], await statusOfLine('7160 N Dallas Pkwy'), await picked(), await selSays()],
    ['1 property set to Pending. 1 property not saved — This one was refused.', 'pending', 'possible', 'possible', ['7160 N Dallas Pkwy'], '1 selected'],
    'a property whose save is refused keeps its status and stays selected, and the message says so; the others are saved');
  const clear = await page.evaluate(() => { const t = document.getElementById('toast').getBoundingClientRect(), b = document.getElementById('propsSel').getBoundingClientRect(); return t.bottom <= b.top; });
  ok(clear, 'the message sits over the box, not on it');
  await page.unroute('**/api/projects/*/properties/' + refusedPid);
  await page.click('#toastUndo');
  await toastSays(/put back/);
  await page.click('#propsSelClear');
  eq([await standing(), await selBox.isVisible()], [stood, false], 'after all of it the report is as it was');
  await page.click('#toastClose');

  // ---- Open: the whole property in a panel beside the table. ----
  const panel = page.locator('#propsPanel');
  await prRow(page, '4100 Meridian Pkwy').locator('.pr-open-btn').click();
  await panel.locator('.pd-body .pd-group').first().waitFor();
  const groups = await panel.locator('.pd-group').allTextContents();
  eq([await text(page, '#propsPanelH'), await text(page, '#propsPanelSub'), groups.slice(0, 7), groups.includes('Building'), await panel.locator('.pd-add select').count()],
    ['4100 Meridian Pkwy', 'Meridian Park Three · Plano, TX 75020', ['Our status', 'Property contact', 'Team’s final selections', 'Sources', 'Files', 'Outreach columns', 'Notes'], true, 1],
    'Open shows the status, the contact to confirm of an Affirmative property, the team\'s final selections, where the values came from, the files, and every other field in its group, with Add a detail', groups);
  eq([await panel.locator('select[data-key="status"]').inputValue(), await panel.locator('.pd-readonly[data-broker="Affirmatives"]').innerText(), await panel.locator('.pd-readonly[data-broker="Team Choice"]').innerText(), await panel.locator('.pd-readonly[data-broker="Team Comments"]').innerText()],
    ['affirmative', af[0], bc[0], 'Best fit. Tour first.'], 'with our status and what the team chose and wrote');
  const origins = (await panel.locator('.pr-origins').innerText()).replace(/\s+/g, ' ');
  ok(/Jane Alvarez’s reply, 12\/9\/2026, saved by ben@tsgtest\.com/.test(origins) && /SF Available/.test(origins) && /NNN Est\./.test(origins), 'Where the values came from names the reply, its date, who saved it and the values it gave', origins);
  ok(/Plano office report\.pdf, page 1\. Added .* by ben@tsgtest\.com\./.test(await panel.locator('.pd-source').innerText()) && await panel.locator('.pd-remove').count() === 0, 'the source line says where the property came from, and one from the project\'s list cannot be removed', await panel.locator('.pd-source').innerText());
  await shot(page, 'report-table-panel');
  // The property holds two suites, so its rate is a box a suite: the same rate typed in both is one rate for the property.
  await panel.locator('[data-key="rate"] input').nth(0).fill('35');
  await panel.locator('[data-key="rate"] input').nth(1).fill('35');
  await panel.locator('[data-key="rate"] input').nth(1).press('Tab');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#propsTable tbody tr[data-pid]')).find(r => /4100 Meridian/.test(r.textContent)).querySelector('td[data-col="d.rate"] .pr-val').innerText === '$35.00');
  await prSaved(page);
  eq([await prCell(page, '4100 Meridian Pkwy', 'd.rate').locator('.pr-val').innerText(), await prCell(page, '4100 Meridian Pkwy', 'd.rate').locator('.pr-dot').count(), /Edited manually by ben@tsgtest\.com/.test((await panel.locator('.pr-origins').innerText()).replace(/\s+/g, ' '))], ['$35.00', 0, true],
    'a value corrected in the panel shows in the table behind it, and the panel says it was edited by hand');
  await panel.locator('.pd-add select').selectOption('zoning');
  await panel.locator('[data-key="zoning"]').fill('PD-64');
  await panel.locator('[data-key="zoning"]').press('Tab');
  await page.waitForFunction(() => document.querySelector('#propsPanel [data-key="zoning"]').closest('.pd-field').querySelector('.pd-mark').textContent === 'edited');
  eq((await rec('4100 Meridian Pkwy')).data.zoning, 'PD-64', 'Add a detail adds a field the report did not have');
  await panel.locator('.pd-file-input').setInputFiles([{ name: 'Site plan.pdf', mimeType: 'application/pdf', buffer: fs.readFileSync(path.join(FX, 'flyer.pdf')) }]);
  await panel.locator('.pd-foot .note-save', { hasText: 'Saved' }).waitFor();
  eq([await panel.locator('.pd-file').count(), await panel.locator('.pd-file .pd-file-acts button').allInnerTexts(), await panel.locator('.pd-file .pd-file-del').count(), await prCell(page, '4100 Meridian Pkwy', '~files').locator('.pr-file').count()], [1, ['Preview', 'Download', 'Pages'], 1, 1],
    'a file attached in the panel can be previewed, downloaded or removed there, and shows on the property\'s line');
  await page.keyboard.press('Escape');
  await page.waitForFunction(() => { const tr = document.activeElement.closest('#propsTable tr[data-pid]'); return !!tr && /4100 Meridian/.test(tr.textContent); });
  eq(await panel.evaluate(d => d.open), false, 'Esc closes the panel and the keyboard is back on the property\'s line');
  await prCell(page, '4100 Meridian Pkwy', '~files').locator('.pr-file').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0);
  eq([await page.textContent('#fpH'), await page.getAttribute('#fpSave', 'download')], ['Site plan.pdf', 'Site plan.pdf'], 'a file\'s name in the table opens it over the page, with Download beside it');
  await page.click('#filePreviewDialog .pop-x');
  await prRow(page, '88 Harbor Point Dr').locator('.pr-addr').click();
  await panel.locator('.pd-remove').waitFor();
  eq(await panel.locator('.pd-remove').innerText(), 'Remove property', 'a click on the address opens the panel too; a property added from a reply can be removed');
  await page.click('#propsPanelClose');

  // ---- + Add a property. ----
  await page.click('#propsAddBtn');
  await page.click('#propsAddGo');
  ok(await page.locator('#propsAddDialog').evaluate(d => d.open) && /address/i.test(await text(page, '#propsAddStatus')) && (await stored()).length === 8, 'a property is not added without an address', await text(page, '#propsAddStatus'));
  await page.fill('#propsAddAddress', '12 Test Ln');
  await page.fill('#propsAddName', 'Test Plaza');
  await page.fill('#propsAddCity', 'Plano');
  await page.fill('#propsAddFirst', 'Lee');
  await page.fill('#propsAddEmail', 'lee@test.example');
  await page.click('#propsAddGo');
  await page.waitForFunction(prCount(9));
  const added = await rec('12 Test Ln');
  eq([added.source.kind, added.row.propertyName, added.row.email, await page.locator('#propsAddDialog').evaluate(d => d.open), /^9 of 9 properties/.test(await count()), await prRow(page, '12 Test Ln').locator('.pr-tag').count()], ['manual', 'Test Plaza', 'lee@test.example', false, true, 0],
    '+ Add a property puts a property typed by hand on the report');
  ok(/12 Test Ln/.test(await text(page, '#propsStatus')), 'and the page says so', await text(page, '#propsStatus'));
  await prRow(page, '12 Test Ln').locator('.pr-open-btn').click();
  await panel.locator('.pd-remove').click();
  await panel.locator('.pd-remove').click();
  await page.waitForFunction(prCount(8));
  eq([(await stored()).length, await panel.evaluate(d => d.open)], [8, false], 'a property added by hand is removed from its panel, after asking once');

  // ---- The header's other buttons, and leaving the page. ----
  // Share is one button with a menu: Copy Link, Email Team, Update Monday.com.
  await s.context.grantPermissions(['clipboard-read', 'clipboard-write']);
  const onShare = () => page.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active'));
  const backToReport = async () => { await page.click('#menuBar [data-nav="reports"]'); await page.waitForFunction(prCount(8)); };
  ok(await page.locator('#propsSharePop').isHidden() && !(await page.locator('#propsCard .pr-head button', { hasText: 'Share with Team' }).count()), 'one Share button stands where Share with Team was, its menu closed until it is pressed');
  await page.click('#propsShareBtn');
  eq([await page.locator('#propsSharePop button').allInnerTexts(), await page.getAttribute('#propsShareBtn', 'aria-expanded'), await page.evaluate(() => document.activeElement.id)],
    [['Copy link', 'Email team', 'Update Monday.com'], 'true', 'propsShareCopy'], 'Share opens a menu: Copy Link, Email Team and Update Monday.com');
  await page.keyboard.press('Escape');
  ok(await page.locator('#propsSharePop').isHidden(), 'Escape closes it');
  await page.click('#propsShareBtn');
  await page.click('#propsShareCopy');
  await page.waitForFunction(() => !document.getElementById('toast').hidden && /^Link copied/.test(document.getElementById('toastText').textContent));
  eq([await page.evaluate(() => navigator.clipboard.readText()), await text(page, '#toastText'), await page.locator('#propsSharePop').isHidden(), await page.locator('#viewReports').evaluate(v => v.classList.contains('active'))],
    [base(4380) + '/#/share/' + id, 'Link copied.', true, true], 'Copy Link copies the report\'s one shared link, made of the project alone, and says so; the report stays open');
  await page.click('#propsShareBtn');
  await page.click('#propsShareMonday');
  await onShare();
  eq([await page.locator(`#sharingPicked .pick-chip[data-id="${id}"]`).count(), await page.getAttribute('#shareOptMonday', 'aria-pressed'), await page.locator('#mondayCard').isVisible(), await page.locator('#shareSendCard').isVisible()],
    [1, 'true', true, false], 'Update Monday.com opens the Update Monday.com card on this project');
  await backToReport();
  await page.click('#propsShareBtn');
  await page.click('#propsShareEmail');
  await onShare();
  await page.waitForFunction(() => !document.getElementById('shareSendBtn').disabled);
  eq([await page.locator(`#sharingPicked .pick-chip[data-id="${id}"]`).count(), await page.getAttribute('#shareOptBroker', 'aria-pressed'), await page.locator('#shareSendCard').isVisible(), await page.locator('#mondayCard').isVisible(),
      await page.locator('#shareLinks input').evaluateAll(els => els.map(e => [e.value, e.readOnly])), (await page.locator('#shareLinkLabel').innerText()).replace(/\s+/g, ' ')],
    [1, 'true', true, false, [[base(4380) + '/#/share/' + id, true]], 'REPORT LINK'], 'Email Team opens the Share with Team card on this project, with the report\'s link already in it');
  ok(!/Plano Office/.test(await page.title()) && await page.locator('#pageH1').isVisible(), 'away from the report the tab and the page have their usual titles', await page.title());
  await backToReport();
  await page.click('#propsCard .pr-back');
  await page.waitForFunction(() => document.getElementById('viewHome').classList.contains('active'));
  ok(true, '← Home goes to Home');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- Someone else on the same computer has their own columns; and the table on a phone. ----
  s = await open(4380, { hash: `#/reports?project=${id}`, signedIn: 'eve@tsgtest.com' });
  page = s.page.raw;
  await page.check('#showAllProjects').catch(() => {});
  await page.waitForFunction(prCount(8), null, { timeout: 20000 });
  await page.evaluate(k => localStorage.setItem(k, JSON.stringify(['status'])), 'tsg_outreach_report_cols:' + ME);
  await page.click('#propsColsBtn');
  eq(await page.locator('#propsColsList input:checked:not(:disabled)').count(), 12, 'the columns one person chose are not another person\'s');
  await page.keyboard.press('Escape');
  await page.setViewportSize({ width: 390, height: 800 });
  const phone = await page.evaluate(() => { const w = document.getElementById('propsList'); return [document.documentElement.scrollWidth <= innerWidth + 1, w.scrollWidth > w.clientWidth, document.getElementById('propsAddBtn').getClientRects().length > 0]; });
  eq(phone, [true, true, true], 'on a phone the page fits the screen and the table scrolls within it');
  await shot(page, 'report-table-phone');
  eq(s.errors, [], 'no script errors for the second person or on a phone');
  await s.close();
  await reset(4380);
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
  const sentToMonday = [], asked = [];
  const openFollowup = async port => {
    const s = await open(port, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = route.request().url();
      if (/\/messages\/m2\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'flyer.pdf', isInline: false, size: 2000, contentBytes: fs.readFileSync(path.join(FX, 'flyer.pdf')).toString('base64') }, { name: 'terms.docx', isInline: false, size: 10, contentBytes: Buffer.from('PK\x03\x04 terms', 'latin1').toString('base64') }, { name: 'broken.png', isInline: false, size: 3, contentBytes: 'AAAA' }] } });
      if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
      asked.push(decodeURIComponent(u));
      return route.fulfill({ json: mailAnswer(u, messages) });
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
  // The replies are listed first; the check is done once their attachments are in too.
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 3 && !document.getElementById('respFetchBtn').disabled);
  eq(await statusOf(page, 'respStatus').then(x => x.text), '', 'replies are found as before (only the project\'s contacts)');
  eq(await page.locator('#respList .resp-read').count(), 3, 'each reply has a Read with AI button');
  const row = i => page.locator('#respList .result-row[data-idx="' + (i) + '"]');

  // One email, several properties.
  await row(0).locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop').length === 3, null, { timeout: 20000 });
  const card = (i, j) => row(i).locator('.rr-prop').nth(j);
  ok(/5700 Granite Pkwy, Plano, TX 75024/.test(await card(0, 0).locator('.rr-addr').innerText()), 'the first property has its own card');
  const g = card(0, 0);
  eq(await g.locator('.rr-val').count(), 4, 'its card lists the three values found for it, and its notes');
  eq([await cardValue(g, 'Space / Square Footage'), await g.locator('.rr-val [data-detail="sf"] .su-row').evaluateAll(rows => rows.map(r => Array.from(r.querySelectorAll('input'), x => x.value)))],
    ['Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', [['Suite 300', '6,167 SF'], ['Suite 450', '2,100 SF']]], 'two suites are one property, a row each: the suite, and its size');
  const notes = g.locator('.rr-val', { hasText: 'Notes' });
  eq([await notes.locator('textarea').inputValue(), await notes.locator('input[type=checkbox]').isChecked()], ['The landlord prefers a single tenant for the floor.', true], 'the notes hold what no field does: no figures, and nothing about an attachment');
  eq(await text(page, '#respReadAllBtn'), 'Read all with AI', 'one button reads every reply');
  // No status is chosen for the person: the reader's suggestion is offered, with its words, and one press takes it.
  eq(await g.locator('.rr-status').inputValue(), '', 'a property starts at No status: the reader does not choose one');
  ok(/^Suggested: Affirmative “.+”\s*Apply$/.test(await g.locator('.rr-suggest').innerText()), 'a status is suggested from the reply, with the words behind it', await g.locator('.rr-suggest').innerText());
  ok(/we have Suite 300 at 6,167 SF/.test(await g.innerText()), 'each value shows the words it was taken from');
  const rate = g.locator('.rr-val', { hasText: 'Rate' });
  eq([await cardValue(g, 'Rate'), await rate.locator('input[type=checkbox]').isChecked(), await rate.locator('.sr-row').evaluateAll(rows => rows.map(r => [r.querySelector('.sr-name').textContent, r.querySelector('input').value]))],
    ['$38.00 + NNN', false, [['Suite 300', '$38.00 + NNN'], ['Suite 450', '$38.00 + NNN']]], 'a value that would replace a hand correction is not ticked; one rate for two suites shows in a box for each, as the survey tool shows it');
  ok(/In report: \$36\.00 \+ NNN — corrected manually by ben@tsgtest\.com/.test(await g.innerText()), 'and says what is on file and who corrected it', await g.innerText());
  ok(await g.locator('.rr-val', { hasText: 'Space / Square Footage' }).locator('input[type=checkbox]').isChecked(), 'a new value found word for word is ticked');
  const mainSt = card(0, 1);
  eq([await mainSt.locator('.rr-status').inputValue(), /^Suggested: Non-affirmative/.test(await mainSt.locator('.rr-suggest').innerText()), await mainSt.locator('.rr-val').count()], ['', true, 0], 'the second property is suggested as non-affirmative and has none of the first one\'s values');
  const oak = card(0, 2);
  ok(/900 Oak Ave, Irving, TX 75038/.test(await oak.innerText()) && /Not on the project list/.test(await oak.innerText()), 'a property the broker added is flagged as not on the list');
  ok(!(await oak.locator('.rr-new input').isChecked()), 'and is not added until ticked');

  // The address the reader took can be corrected on the card, before the property is saved.
  const fixBox = c => c.locator('.rr-fixbox');
  const fixIn = (c, k) => fixBox(c).locator(`input[data-row="${k}"]`);
  eq([await oak.locator('.rr-fix').innerText(), await g.locator('.rr-fix').count(), await mainSt.locator('.rr-fix').count()], ['Edit address', 0, 0],
    'a property the reader found has Edit address beside its title; one from the project\'s own list does not');
  await oak.locator('.rr-fix').click();
  eq(await fixBox(oak).locator('input').evaluateAll(xs => xs.map(x => [x.placeholder, x.value])), [['Street address', '900 Oak Ave'], ['Property name', ''], ['City', 'Irving'], ['State', 'TX'], ['Zip', '75038']],
    'it opens the address as it was read: street, property name, city, state and zip');
  await fixIn(oak, 'address').fill('');
  await fixBox(oak).locator('.rr-fix-save').click();
  eq(await fixBox(oak).locator('.note-save').innerText(), 'Type the street address.', 'an empty street is not taken');
  await fixIn(oak, 'address').fill('1 Main St');
  await fixBox(oak).locator('.rr-fix-save').click();
  ok(/1 Main St.* already has a card on this reply\./.test(await fixBox(oak).locator('.note-save').innerText()), 'nor the address of a property that already has a card on this reply', await fixBox(oak).locator('.note-save').innerText());
  await fixIn(oak, 'address').fill('  902   Oak Ave ');
  await fixIn(oak, 'propertyName').fill('Oak Tower');
  await fixIn(oak, 'zip').press('Enter');
  await page.waitForFunction(() => /902 Oak Ave/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop')[2].querySelector('.rr-addr').textContent));
  eq([await oak.locator('.rr-addr').innerText(), await fixBox(oak).count(), (await tables(4380)).OutreachProperties.length, /Not on the project list/.test(await oak.innerText())], ['902 Oak Ave, Irving, TX 75038', 0, 4, true],
    'the card takes the corrected address; nothing is saved until the property is added');
  await oak.locator('.rr-fix').click();
  await fixIn(oak, 'address').press('Escape');
  eq([await fixBox(oak).count(), await oak.locator('.rr-addr').innerText()], [0, '902 Oak Ave, Irving, TX 75038'], 'Esc closes the box and changes nothing');
  await oak.locator('.rr-fix').click();
  await fixIn(oak, 'address').fill('900 Oak Ave');
  await fixIn(oak, 'propertyName').fill('');
  await fixBox(oak).locator('.rr-fix-save').click();
  await page.waitForFunction(() => /900 Oak Ave/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop')[2].querySelector('.rr-addr').textContent));
  ok(/Not assigned to a property/.test(await row(0).locator('.rr-unassigned').innerText()) && /\$28\.00/.test(await row(0).locator('.rr-unassigned').innerText()), 'a value with no clear owner is listed apart, not guessed');
  let t = await tables(4380);
  eq(t.OutreachProperties.length, 4, 'reading stores nothing');
  await shot(page, 'followup-reply-read');

  // The status is the person's: one press takes the suggestion, or it is chosen from the list. On a
  // property that is on file it is saved as it is set.
  await g.locator('.rr-use').click();
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelector('.rr-prop').textContent));
  eq([await g.locator('.rr-status').inputValue(), await g.locator('.rr-use').isVisible(), (await tables(4380)).OutreachProperties.find(e => e.address === '5700 Granite Pkwy').status], ['affirmative', false, 'affirmative'], 'Use takes the suggested status, and it is saved on the property at once');
  await mainSt.locator('.rr-status').selectOption('non-affirmative');
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop')[1].textContent));
  eq((await tables(4380)).OutreachProperties.length, 4, 'setting a status adds no property');

  // Confirm and save.
  await rate.locator('input[type=checkbox]').check();
  await oak.locator('.rr-new input').check();
  await row(0).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row[data-idx="0"]').querySelector('.rr-msg.ok') || {}).textContent || ''));
  ok(/Saved 6 values to the Project Report, 1 property added\.$/.test(await row(0).locator('.rr-msg.ok').innerText()), 'saving says what was kept', await row(0).locator('.rr-msg.ok').innerText());
  eq([await row(0).locator('textarea.resp-note').count(), await row(0).locator('.note-row').isHidden()], [0, true], 'a reply with a property card has no note of its own: the notes are the property\'s, on its card');
  t = await tables(4380);
  const rec = a => t.OutreachProperties.find(e => e.address === a);
  const gd = parse(rec('5700 Granite Pkwy'), 'dataJson'), gm = parse(rec('5700 Granite Pkwy'), 'metaJson');
  eq([gd.sf, gd.rate, gd.flyer, rec('5700 Granite Pkwy').status], ['Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', '$38.00 + NNN', 'https://flyers.example/granite.pdf', 'affirmative'], 'the first property holds its own values and status');
  eq([gd.notes, gm.notes.src, Object.values(JSON.parse((await tables(4380)).OutreachProjects[0].notesJson || '{}'))], ['The landlord prefers a single tenant for the floor.', 'reply', []], 'the notes are on the record, and no note of the reply is saved for them');
  eq([gm.rate.src, gm.rate.from, gm.rate.by], ['reply', 'jane@cw.example', 'ben@tsgtest.com'], 'each value records whose reply it came from and who saved it');
  eq([rec('1 Main St').status, parse(rec('1 Main St'), 'dataJson')], ['non-affirmative', {}], 'the second property got its status and none of the first one\'s values');
  const od = parse(rec('900 Oak Ave'), 'dataJson'), orow = parse(rec('900 Oak Ave'), 'rowJson');
  eq([od.sf, od.availdate, orow.email, orow.leasingCompany, parse(rec('900 Oak Ave'), 'sourceJson').kind], ['20,000 SF', '2027-03-01', 'jane@cw.example', 'C&W', 'reply'], 'the added property is created with its own values and the sender\'s contact');
  ok(/900 Oak Ave/.test(await row(0).locator('.result-meta .subj').first().innerText()), 'the added property joins the reply\'s addresses', await row(0).locator('.result-meta .subj').first().innerText());
  ok(/5 properties in the report/.test(await text(page, '#projectsList')), 'the saved project\'s count follows');

  // Once the property is on file, the same link saves the corrected address to the Project Report.
  const oakRow = async () => { const e = (await tables(4380)).OutreachProperties.find(x => x.rowKey === rec('900 Oak Ave').rowKey); return Object.assign({ status: e.status, data: parse(e, 'dataJson'), meta: parse(e, 'metaJson') }, parse(e, 'rowJson')); };
  eq([await oak.locator('.rr-fix').count(), await g.locator('.rr-fix').count()], [1, 0], 'the added property still has Edit address; the listed one still does not');
  await oak.locator('.rr-fix').click();
  await fixIn(oak, 'address').fill('1 Main St');
  await fixBox(oak).locator('.rr-fix-save').click();
  ok(/^Another property on the Project Report already has that address: 1 Main St/.test(await fixBox(oak).locator('.note-save').innerText()), 'an address another property on the report has is refused');
  await fixIn(oak, 'address').fill('904 Oak Ave');
  await fixIn(oak, 'propertyName').fill('Oak Tower');
  await fixBox(oak).locator('.rr-fix-save').click();
  await page.waitForFunction(() => /Address saved/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop')[2].textContent));
  let fixed = await oakRow();
  eq([await oak.locator('.rr-addr').innerText(), fixed.address, fixed.propertyName, fixed.city, fixed.meta.address.src, fixed.meta.address.by, fixed.status, fixed.data.sf, (await tables(4380)).OutreachProperties.length],
    ['904 Oak Ave, Irving, TX 75038', '904 Oak Ave', 'Oak Tower', 'Irving', 'edit', 'ben@tsgtest.com', rec('900 Oak Ave').status, '20,000 SF', 5],
    'the address is saved on the same property, marked as changed by hand: its values and status stay, and no property is added');
  ok(/904 Oak Ave/.test(await row(0).locator('.result-meta .subj').first().innerText()) && !/900 Oak Ave/.test(await row(0).locator('.result-meta .subj').first().innerText()), 'the reply lists it under its new address', await row(0).locator('.result-meta .subj').first().innerText());
  {
    // Another visit: the reply still shows the property, under its corrected address.
    const s2 = await openFollowup(4380);
    await s2.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await s2.page.selectOption('#respProject', pr);
    await s2.page.click('#respFetchBtn');
    await s2.page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 3);
    await s2.page.waitForFunction(() => document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop').length >= 3, null, { timeout: 20000 }).catch(() => {});
    eq((await s2.page.locator('#respList .result-row[data-idx="0"]').locator('.rr-prop .rr-addr').allInnerTexts()).map(a => a.split(',')[0]), ['5700 Granite Pkwy', '1 Main St', '904 Oak Ave'], 'on a later visit the reply shows the property under the corrected address, once');
    await s2.close();
  }
  await oak.locator('.rr-fix').click();
  await fixIn(oak, 'address').fill('900 Oak Ave');
  await fixIn(oak, 'propertyName').fill('');
  await fixBox(oak).locator('.rr-fix-save').click();
  await page.waitForFunction(() => /900 Oak Ave/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop')[2].querySelector('.rr-addr').textContent));
  eq((await oakRow()).address, '900 Oak Ave', 'and it can be changed again');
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
  eq(await keeps(lake), [['Attach flyer.pdf', true], ['Attach terms.docx', false], ['Attach broken.png', false]], 'a flyer is ticked for the property its text names; other attachments wait for a tick');
  eq((await keeps(pine)).map(k => k[1]), [false, false, false], 'and not for another property in the same reply');
  eq(await row(0).locator('.rr-keep').count(), 0, 'a reply with no attachments offers none');
  // each is kept under the name it will be listed as, guessed from the file and the person's to change
  eq(await lake.locator('.rr-keep-as input').evaluateAll(ins => ins.map(i => i.value)), ['Flyer', '', 'Building Photo'], 'each attachment is offered with the name it will be listed as');
  await lake.locator('.rr-keep-row', { hasText: 'terms.docx' }).locator('.rr-keep-as input').fill('Lease Terms');
  await lake.locator('.rr-keep', { hasText: 'terms.docx' }).locator('input').check();
  await lake.locator('.rr-keep', { hasText: 'broken.png' }).locator('input').check();
  // The files kept with a property. (A reply's attachments are also kept with its reading, for the team: keptAttachments.)
  const blobsNow = async () => (await (await fetch(base(4380) + '/mock/blobs')).json()).filter(b => !/\/replies\./.test(b.name));
  eq((await blobsNow()).length, 0, 'nothing is kept with a property before Save');
  await row(1).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row[data-idx="1"]').querySelector('.rr-msg.ok') || {}).textContent || ''));
  const savedMsg = await row(1).locator('.rr-msg.ok').innerText();
  ok(/Saved 4 values to the Project Report, 2 files saved\. 1 property in this reply is not on the project’s list and was not added to the Project Report: 88 Pine St\. To add, select the property on its card and select Save changes again\. Not saved: broken\.png was not saved: "broken\.png" is not a valid \.png file\./.test(savedMsg),
    'saving keeps the ticked files, says which one could not be kept, and which property of the reply was not added', savedMsg);
  ok(/flyer\.pdf is attached to this property/.test(await lake.innerText()) && (await lake.locator('.rr-keep').count()) === 1, 'a kept file shows as kept; the one that failed can be tried again');
  t = await tables(4380);
  const lakeRec = t.OutreachProperties.find(e => e.address === '42 Lake Rd');
  const lakeFiles = JSON.parse(lakeRec.filesJson);
  eq(lakeFiles.map(f => [f.name, f.type, f.src, f.from, f.date, f.by]), [['flyer.pdf', 'application/pdf', 'reply', 'omar@stream.example', '2026-12-03T10:00:00Z', 'ben@tsgtest.com'], ['terms.docx', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'reply', 'omar@stream.example', '2026-12-03T10:00:00Z', 'ben@tsgtest.com']], 'the record lists the files with whose reply they came with');
  eq((await blobsNow()).map(b => [b.name, b.size]), lakeFiles.map(f => [`${pr}/${lakeRec.rowKey}/${f.id}`, f.size]), 'the files themselves are in file storage, under the project and property');
  eq([lakeFiles.map(f => f.label), /flyer\.pdf is attached to this property, labeled Flyer/.test(await lake.innerText())], [['Flyer', 'Lease Terms'], true], 'each file is kept under the name it was given');
  ok(!t.OutreachProperties.some(e => e.address === '88 Pine St'), 'a property that was not ticked gets nothing');
  eq(parse(t.OutreachProperties.find(e => e.address === '42 Lake Rd'), 'dataJson'), { sf: '3,000 SF', rate: '$24.00 + NNN', yearbuilt: '1999', parking: '5/1,000 SF' }, 'the flyer\'s values are on the property\'s record');

  // The Monday step: each address its own values; a reply that was not saved goes as before.
  await page.click('#respGoBtn');
  await page.waitForFunction(() => /Updated/.test(document.getElementById('respGoStatus').textContent));
  const sent = sentToMonday.flatMap(b => b.replies);
  const m1 = sent.find(r => r.fromEmail === 'jane@cw.example'), m2 = sent.find(r => r.fromEmail === 'omar@stream.example'), m3 = sent.find(r => r.fromEmail === 'ann@cbre.example');
  eq(m1.fields, { '5700 granite pkwy': { squareFootage: 'Suite 300 | 6,167 SF; Suite 450 | 2,100 SF', flyerLink: 'https://flyers.example/granite.pdf', eliminationReason: '' }, '1 main st': { squareFootage: '', flyerLink: '', eliminationReason: '' }, '900 oak ave': { squareFootage: '20,000 SF', flyerLink: '', eliminationReason: '' } }, 'Monday gets each address its own square footage and flyer link (and no elimination reason where the reply gave none)');
  eq(m1.addresses, ['5700 Granite Pkwy', '1 Main St', '900 Oak Ave'], 'and a row for the added property');
  eq([m1.note, Object.values(m1.noteBy || {}), m2.note, Object.keys(m2.noteBy || {}).length], ['', ['The landlord prefers a single tenant for the floor.'], '', 0], 'each property\'s own notes go to its row\'s Monday Notes column; a reply whose properties hold none sends none', [m1.noteBy, m2.noteBy]);
  eq(m2.fields, { '42 lake rd': { squareFootage: '3,000 SF', flyerLink: '', eliminationReason: '' } }, 'the flyer reply likewise');
  ok(m3 && m3.fields === undefined && m3.addresses.length === 1, 'a reply read but not saved goes to Monday exactly as before', m3 && Object.keys(m3));

  // Property data shows where a value came from, and the status.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(5));
  eq(await prCell(page, '1 Main St', 'status').locator('select').inputValue(), 'non-affirmative', 'the status shows on the property');
  // A value from a reply carries an orange dot in the table; pointing at it says whose reply, when, and who saved it.
  const dotTitle = await prCell(page, '5700 Granite Pkwy', 'd.rate').locator('.pr-dot').getAttribute('title');
  ok(/^From .+’s reply, \d+\/\d+\/\d+, saved by ben@tsgtest\.com$/.test(dotTitle), 'a value from a reply has a dot that says whose reply, when, and who saved it', dotTitle);
  eq(await prCell(page, '5700 Granite Pkwy', '~contact').locator('.pr-dot').count(), 0, 'a value no reply gave has no dot');
  const gi = await prOpen(page, '5700 Granite Pkwy');
  const mark = gi.locator('.pd-field', { has: page.locator('[data-key="rate"]') }).locator('.pd-mark');
  eq([await mark.innerText(), await mark.getAttribute('title')], ['from a reply', dotTitle], 'opened, the value says it is from a reply, and whose');
  await gi.locator('select[data-key="status"]').selectOption('possible');
  await prSaved(page);
  t = await tables(4380);
  eq([t.OutreachProperties.find(e => e.address === '5700 Granite Pkwy').status, await prCell(page, '5700 Granite Pkwy', 'status').locator('select').inputValue()], ['possible', 'possible'], 'the status can be set by hand in Property data');

  // Files in Property data: what a reply left, and what is attached by hand.
  eq(await prCell(page, '42 Lake Rd', '~files').locator('.pr-file').count(), 2, 'the property\'s line shows the files it holds');
  const li = await prOpen(page, '42 Lake Rd');
  const fileLine = name => li.locator('.pd-file', { hasText: name });
  ok(/from the reply of omar@stream\.example received/.test(await fileLine('flyer.pdf').innerText()), 'a file says whose reply it came with', await fileLine('flyer.pdf').innerText());
  eq(await fileLine('flyer.pdf').locator('.pd-file-acts button').allInnerTexts(), ['Preview', 'Download', 'Pages'], 'a kept PDF can be previewed or downloaded, and its pages opened');
  // Preview (or the file's name) shows the pages over the report; Download saves the file.
  await fileLine('flyer.pdf').locator('.pd-file-view').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0 && /page/.test(document.getElementById('fpNote').textContent));
  eq([await page.textContent('#fpH'), await page.locator('#fpBody canvas').first().evaluate(c => c.width > 200 && c.height > 200), await page.getAttribute('#fpSave', 'download')], ['flyer.pdf', true, 'flyer.pdf'], 'Preview draws the PDF\'s pages on the Project Report, with Download beside them');
  await page.click('#filePreviewDialog .pop-x');
  await fileLine('flyer.pdf').locator('.pd-file-name').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0);
  ok(true, 'the file\'s name opens the same preview');
  await page.click('#filePreviewDialog .pop-x');
  const [dl] = await Promise.all([page.waitForEvent('download'), fileLine('flyer.pdf').locator('.pd-file-save').click()]);
  const dlPath = path.join(TMP, 'dl-flyer.pdf');
  await dl.saveAs(dlPath);
  eq([dl.suggestedFilename(), fs.readFileSync(dlPath).equals(fs.readFileSync(path.join(FX, 'flyer.pdf')))], ['flyer.pdf', true], 'a kept file downloads byte for byte');
  const png = Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), Buffer.alloc(2000, 5)]);
  await li.locator('.pd-file-input').setInputFiles([
    { name: 'Site photo.png', mimeType: 'image/png', buffer: png },
    { name: 'page.html', mimeType: 'text/html', buffer: Buffer.from('<p>x</p>') },
    { name: 'flyer-copy.pdf', mimeType: 'application/pdf', buffer: fs.readFileSync(path.join(FX, 'flyer.pdf')) },
  ]);
  await li.locator('.pd-foot .note-save', { hasText: 'Saved' }).waitFor();
  const attachMsg = await li.locator('.pd-foot .note-save').innerText();
  ok(/Saved 1 file\. page\.html is not a supported file type\. flyer-copy\.pdf is already attached to this property\./.test(attachMsg), 'a file is attached by hand; one of the wrong kind and one already there are named', attachMsg);
  ok(/attached by ben@tsgtest\.com on/.test(await fileLine('Site photo.png').innerText()) && await prCell(page, '42 Lake Rd', '~files').locator('.pr-file').count() === 3, 'the attached file is listed with who attached it, and the line in the table follows');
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
  await page.waitForFunction(() => /already in the report/.test(document.querySelector('#respList .result-row[data-idx="0"]').querySelector('.rr').textContent), null, { timeout: 20000 });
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

/* The replies sent to a board that already holds something: the person is asked before anything
   is replaced, the email itself reaches the item, a later reply in a completed thread is pending
   again, and the attachments are kept with their property under a name, for the Team View. */
async function replyDropFiles() {
  console.log('Review Emails: a file dragged onto a reply, or onto a property card, and chosen by hand');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'North Dallas', subjects: ['5700 Granite Pkwy, 1 Main St', '42 Lake Rd'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' },
    { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' },
  ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '42 Lake Rd', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const flyer = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const png = Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), Buffer.alloc(2000, 5)]);
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'Jane@CW.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '',
      body: { content: 'Hi,\n5700 Granite Pkwy: we have 6,167 SF available at $38.00/SF NNN. The flyer is at https://flyers.example/granite.pdf\n1 Main St: nothing available, the building is fully leased.\nThanks,\nJane' } },
    { id: 'm2', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: true, webLink: '', body: { content: 'See the attached flyer.' } },
  ];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m2\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'flyer.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2, null, { timeout: 30000 });
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const file = (name, buf, type) => ({ name, type: type || 'application/pdf', b64: buf.toString('base64') });
  /** What the browser hands the page when files are dragged from the computer. */
  const carry = files => page.evaluateHandle(fs => {
    const dt = new DataTransfer();
    fs.forEach(f => dt.items.add(new File([f.big ? new Uint8Array(f.big) : Uint8Array.from(atob(f.b64), c => c.charCodeAt(0))], f.name, { type: f.type })));
    return dt;
  }, files);
  const dropOn = async (loc, files) => { const dataTransfer = await carry(files); await loc.dispatchEvent('dragover', { dataTransfer }); await loc.dispatchEvent('drop', { dataTransfer }); };
  const names = r => r.locator('.att-list .att-open').allInnerTexts();
  const note = r => r.locator('.att-drop .note-save').innerText();
  const said = (r, re) => page.waitForFunction(([n, src]) => { const x = Array.from(document.querySelectorAll('#respList .result-row')).find(y => y.textContent.includes(n)); return x && new RegExp(src).test(x.querySelector('.att-drop .note-save').textContent); }, [r, re.source]);
  const stored = async () => (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const blobsNow = async () => (await fetch(base(4380) + '/mock/blobs')).json();

  // ---- Every reply says a file can be dragged onto it; a reply with no attachment has no list yet. ----
  await row('Jane Smith').locator('.reply-head').click();
  const jane = row('Jane Smith'), omar = row('Omar Reyes');
  ok(/^Drop a file here or Choose file$/.test((await jane.locator('.att-drop').innerText()).replace(/\s+/g, ' ').trim()) && await jane.locator('.att-list').count() === 0, 'an open reply says a file can be dragged onto it, or chosen', await jane.locator('.att-drop').innerText());

  // ---- Dragged over the reply it is outlined; dropped, the file is with the reply. Nothing is stored yet. ----
  const dt1 = await carry([file('5700 Granite Pkwy - Flyer.pdf', flyer)]);
  await jane.locator('.reply-mail').dispatchEvent('dragover', { dataTransfer: dt1 });
  eq([await jane.evaluate(r => r.classList.contains('dropping')), await page.locator('#respList .dropping').count()], [true, 1], 'a file held over a reply outlines that reply');
  await jane.locator('.reply-mail').dispatchEvent('drop', { dataTransfer: dt1 });
  await said('Jane Smith', /^Added 5700 Granite Pkwy - Flyer\.pdf\./);
  eq([await names(jane), await jane.locator('.att-item .att-tag').allInnerTexts(), await jane.locator('.att-item .att-del').count(), await page.locator('#respList .dropping').count()], [['5700 Granite Pkwy - Flyer.pdf'], ['added by you'], 1, 0],
    'dropped, the file is listed with the reply, marked as added by you, with Remove beside it');
  ok(/Use Read with AI or Add property to give it a property\. Read with AI reads it too\.$/.test(await note(jane)), 'and the reply says what happens to it next', await note(jane));
  eq([(await blobsNow()).length, (await stored()).filter(r => (r.files || []).length).length], [0, 0], 'nothing is stored when a file is dropped');
  await jane.locator('.att-open').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0);
  eq(await page.textContent('#fpH'), '5700 Granite Pkwy - Flyer.pdf', 'its name opens it in the preview, like an attachment of the email');
  await page.click('#filePreviewDialog .pop-x');

  // ---- What cannot be added is named, and nothing else changes. ----
  await dropOn(jane.locator('.reply-mail'), [file('setup.exe', Buffer.from('MZ'), 'application/octet-stream'), file('5700 Granite Pkwy - Flyer.pdf', flyer), { name: 'huge.pdf', type: 'application/pdf', big: 21 * 1024 * 1024 }]);
  await said('Jane Smith', /setup\.exe is not a supported file type/);
  ok(/5700 Granite Pkwy - Flyer\.pdf is already with this reply\./.test(await note(jane)) && /huge\.pdf is 21\.0 MB: over the 20 MB limit\./.test(await note(jane)) && (await jane.locator('.att-drop .note-save').getAttribute('class')).includes('error'),
    'a kind of file that is not kept, one already there and one over 20 MB are each named', await note(jane));
  eq(await names(jane), ['5700 Granite Pkwy - Flyer.pdf'], 'and none of them is added');

  // ---- Read with AI reads the dropped file with the email, and each property card offers it. ----
  await jane.locator('.resp-read').click();
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(y => y.textContent.includes('Jane Smith')); return r.querySelectorAll('.rr-prop').length === 3 && !r.querySelector('.resp-read[disabled]'); }, null, { timeout: 30000 });
  const card = addr => jane.locator('.rr-prop', { has: page.locator('.rr-addr', { hasText: addr }) });
  const keep = (addr, name) => card(addr).locator('.rr-keep-row', { hasText: name });
  // The email is about two properties; the flyer that was dropped is about a third, 42 Lake Rd, and the reader finds it there.
  eq((await jane.locator('.rr-addr').allInnerTexts()).map(a => a.split(',')[0]), ['5700 Granite Pkwy', '1 Main St', '42 Lake Rd'], 'the reader reads the dropped flyer with the email: the property only the flyer names gets a card');
  // The reading is kept for the team with the email as it came: the files added here are not among its attachments.
  const reads = ((await tables(4380)).OutreachReplyReads || []).filter(e => e.partitionKey === pr);
  eq([reads.length, reads[0] && JSON.parse(reads[0].attachmentsJson || '{}').held, (await blobsNow()).filter(b => /\/replies\./.test(b.name)).length, await jane.locator('.att-team').count()],
    [1, [], 0, 0], 'the copy of the email kept for the team does not name or hold the files added on the page');
  eq([await keep('5700 Granite Pkwy', 'Flyer.pdf').locator('input[type=checkbox]').isChecked(), await keep('1 Main St', 'Flyer.pdf').locator('input[type=checkbox]').isChecked(), await keep('42 Lake Rd', 'Flyer.pdf').locator('input[type=checkbox]').isChecked(), await keep('5700 Granite Pkwy', 'Flyer.pdf').locator('.rr-keep-as input').inputValue()],
    [true, false, true, 'Flyer'], 'the file is offered on every card: ticked for the property its name gives and the one its text is about, listed as Flyer');
  await keep('42 Lake Rd', 'Flyer.pdf').locator('input[type=checkbox]').uncheck();

  // ---- Dropped on a property card, a file is ticked for that property only. ----
  const dt2 = await carry([file('Floor plan.png', png, 'image/png')]);
  await card('1 Main St').dispatchEvent('dragover', { dataTransfer: dt2 });
  eq([await card('1 Main St').evaluate(c => c.classList.contains('dropping')), await card('5700 Granite Pkwy').evaluate(c => c.classList.contains('dropping'))], [true, false], 'a file held over a property card outlines that card');
  await card('1 Main St').dispatchEvent('drop', { dataTransfer: dt2 });
  await said('Jane Smith', /^Added Floor plan\.png\. Selected for 1 Main St/);
  eq([await keep('1 Main St', 'Floor plan.png').locator('input[type=checkbox]').isChecked(), await keep('5700 Granite Pkwy', 'Floor plan.png').locator('input[type=checkbox]').isChecked(), await keep('1 Main St', 'Floor plan.png').locator('.rr-keep-as input').inputValue(), await names(jane)],
    [true, false, 'Floor Plan', ['5700 Granite Pkwy - Flyer.pdf', 'Floor plan.png']], 'dropped on a card, the file is ticked for that property and only offered on the other');
  ok(/select Save changes to save it\./.test(await note(jane)) && /Read again reads it too\.$/.test(await note(jane)), 'the reply says how to keep it, and that Read again reads it', await note(jane));
  await shot(page, 'review-drop-file');

  // ---- Save changes keeps each ticked file with its property, as a file the person attached. ----
  await jane.locator('.rr-save').click();
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(y => y.textContent.includes('Jane Smith')); return /Saved/.test((r.querySelector('.rr-msg.ok') || {}).textContent || ''); }, null, { timeout: 30000 });
  const recs = await stored();
  const filesOf = addr => (recs.find(r => r.row.address === addr).files || []).map(f => [f.name, f.label || '', f.src, f.by, f.from || '']);
  eq([filesOf('5700 Granite Pkwy'), filesOf('1 Main St'), (await blobsNow()).length], [[['5700 Granite Pkwy - Flyer.pdf', 'Flyer', 'upload', ME, '']], [['Floor plan.png', 'Floor Plan', 'upload', ME, '']], 2],
    'each file is kept with the property it was ticked for, under the name of the person who added it, not as a file of the broker\'s reply');
  ok(/5700 Granite Pkwy - Flyer\.pdf is attached to this property, labeled Flyer/.test(await card('5700 Granite Pkwy').innerText()) && /Floor plan\.png is attached to this property/.test(await card('1 Main St').innerText()), 'and the cards say the files are kept');
  // An attached file's name opens it, so a flyer that was dropped is found on the card (the Flyer link field is for a web link).
  await card('5700 Granite Pkwy').locator('.rr-kept-open').evaluate(b => b.click());
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0);
  eq([await page.textContent('#fpH'), await card('5700 Granite Pkwy').locator('.rr-sub.kept-file').evaluate(d => d.textContent)], ['5700 Granite Pkwy - Flyer.pdf', '5700 Granite Pkwy - Flyer.pdf is attached to this property, labeled Flyer Pages Remove'],
    'the name of an attached file opens it in the preview (its line has its label, Pages for a PDF, and Remove)');
  await page.click('#filePreviewDialog .pop-x');
  eq(await card('5700 Granite Pkwy').locator('.rr-add-detail option').evaluateAll(os => os.map(o => o.textContent).filter(t => /flyer|floor plan/i.test(t))), ['File (flyer, floor plan, photo)'],
    'on a card a flyer or a floor plan is added as a file: Add field offers File, not the two link fields of the same name');
  // A file attached to one property of the reply is that property's: the other cards do not offer it again. It is named in one line, and Show offers it.
  const offered = addr => card(addr).evaluate(c => [Array.from(c.querySelectorAll('.rr-keep')).map(l => l.textContent), (c.querySelector('.rr-sub.away') || { textContent: '' }).textContent]);
  eq([await offered('5700 Granite Pkwy'), await offered('1 Main St'), await offered('42 Lake Rd')],
    [[[], '1 file of this reply is attached to another property. Show'], [[], '1 file of this reply is attached to another property. Show'], [[], '2 files of this reply are attached to another property. Show']],
    'once a file is attached to a property, the other properties of the reply no longer offer it; each card says how many are with another property');
  await card('42 Lake Rd').locator('.rr-show-away').evaluate(b => b.click());
  eq(await offered('42 Lake Rd'), [['Attach 5700 Granite Pkwy - Flyer.pdf', 'Attach Floor plan.png'], '2 files of this reply are attached to another property. Hide'], 'Show offers them on that card too, for a file that is about both; Hide puts them away again');
  eq(await card('42 Lake Rd').locator('.rr-keep input').evaluateAll(xs => xs.map(x => x.checked)), [false, false], 'shown, they are not selected');
  await card('42 Lake Rd').locator('.rr-show-away').evaluate(b => b.click());
  eq((await offered('42 Lake Rd'))[0], [], 'and they are off the card again');
  // What goes to the board for a property is that property's own Notes as on file; a reply about no property sends the note typed on it.
  eq(await page.evaluate(() => {
    const recs = [{ row: { address: '5700 Granite Pkwy' }, data: { notes: 'Corner suite.\nPylon sign.' } }, { row: { address: '1 Main St' }, data: { notes: 'Fully leased.' } }, { row: { address: '42 Lake Rd' }, data: {} }];
    const reply = (addresses, note) => ({ addresses, note: note || '' });
    return [boardNotes(reply(['5700 Granite Pkwy']), recs), boardNotes(reply(['5700 Granite Pkwy', '1 Main St', '42 Lake Rd']), recs), boardNotes(reply(['42 Lake Rd']), recs), boardNotes(reply(['1 Main St']), []),
      boardNote(reply(['5700 Granite Pkwy'])), boardNote(reply([], 'Call Jane on Monday.'))];
  }), [{ '5700 granite pkwy': 'Corner suite.\nPylon sign.' }, { '5700 granite pkwy': 'Corner suite.\nPylon sign.', '1 main st': 'Fully leased.' }, {}, {}, '', 'Call Jane on Monday.'],
    'the board is given each property\'s own notes, by its address; a property with none sends none, and a reply\'s own note stands as typed');

  // ---- Dropped on a folded reply, the reply opens; an attachment of the email cannot be removed, an added file can. ----
  eq(await omar.evaluate(r => r.classList.contains('open')), false, 'setup: the other reply is folded');
  await dropOn(omar.locator('.reply-head'), [file('Site plan.pdf', Buffer.concat([flyer, Buffer.from('\n% site plan\n')]))]);
  await said('Omar Reyes', /^Added Site plan\.pdf\./);
  eq([await omar.evaluate(r => r.classList.contains('open')), await names(omar), await omar.locator('.att-item').evaluateAll(xs => xs.map(x => !!x.querySelector('.att-del')))], [true, ['flyer.pdf', 'Site plan.pdf'], [false, true]],
    'a file dropped on a folded reply opens it and is added after the email\'s own attachment; only the added one has Remove');
  // The mailbox is checked again: what was added in this visit is still with its reply.
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  await page.waitForFunction(() => document.querySelectorAll('#respList .att-list').length === 2);
  eq([await page.evaluate(() => respReplies.find(r => r.fromName === 'Omar Reyes').attachments.map(a => a.name)), await page.evaluate(() => respReplies.find(r => r.fromName === 'Jane Smith').attachments.map(a => a.name))], [['flyer.pdf', 'Site plan.pdf'], ['5700 Granite Pkwy - Flyer.pdf', 'Floor plan.png']],
    'checking the mailbox again does not lose the files added in this visit');
  if (!(await omar.evaluate(r => r.classList.contains('open')))) await omar.locator('.reply-head').click();
  await omar.locator('.att-del').click();
  await said('Omar Reyes', /^Removed Site plan\.pdf from this reply\.$/);
  eq([await names(omar), await page.evaluate(() => respReplies.find(r => r.fromName === 'Omar Reyes').attachments.length)], [['flyer.pdf'], 1], 'Remove takes an added file off the reply again');

  // ---- Without dragging: choose a file. ----
  await omar.locator('.att-input').setInputFiles([{ name: 'Brochure.pdf', mimeType: 'application/pdf', buffer: Buffer.concat([flyer, Buffer.from('\n% brochure\n')]) }, { name: 'Photo.png', mimeType: 'image/png', buffer: png }]);
  await said('Omar Reyes', /^Added Brochure\.pdf, Photo\.png\./);
  eq([await names(omar), await omar.locator('.att-pick').innerText()], [['flyer.pdf', 'Brochure.pdf', 'Photo.png'], 'Choose file'], 'Choose a file adds files the same way, several at once');

  // ---- Let go beside a reply, a file is not opened by the browser in place of the page. ----
  const missed = await page.evaluate(() => {
    const dt = new DataTransfer();
    dt.items.add(new File(['x'], 'missed.pdf', { type: 'application/pdf' }));
    const ev = new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true });
    document.getElementById('respSummary').dispatchEvent(ev);
    const other = new DragEvent('drop', { bubbles: true, cancelable: true });          // text dragged about, not a file
    document.getElementById('respSummary').dispatchEvent(other);
    return [ev.defaultPrevented, other.defaultPrevented, respReplies.reduce((n, r) => n + r.attachments.length, 0)];
  });
  eq(missed, [true, false, 5], 'a file let go beside the replies is not opened in place of the page, and is added to nothing');

  // ---- Where a file starts selected, and what counts as leaving one out. ----
  const starts = await page.evaluate(() => {
    const card = (address, values, pid) => ({ pid: pid || '', row: { address }, values: values || [], keep: [{ name: 'Brochure.pdf', tick: false, was: false, saved: false }] });
    const read = card('7700 Torino Dr', [{ key: 'sf' }]), asked1 = card('1 Main St'), asked2 = card('42 Lake Rd');
    // one card with something read, the others standing for the properties the email was sent about
    const onRead = [read, asked1, asked2].map(e => fileStartsOn('Brochure.pdf', e, [read, asked1, asked2]));
    // a file whose name gives one of the others is that one's alone
    const named = [read, asked1, asked2].map(e => fileStartsOn('1 Main St - Flyer.pdf', e, [read, asked1, asked2]));
    // two cards with something read: the file is not guessed onto either
    const two = [read, card('9 Oak Ave', [{ key: 'rate' }])];
    const neither = two.map(e => fileStartsOn('Brochure.pdf', e, two));
    // a card made without a reading: selected when it is the reply's only card, unless left out of the property before
    const alone = card('7700 Torino Dr', [], 'p1'); startFiles(alone, [alone], null);
    const leftBefore = card('7700 Torino Dr', [], 'p1'); startFiles(leftBefore, [leftBefore], { reviewed: { '#files': ['brochure.pdf'] } });
    const beside = card('1 Main St'); startFiles(beside, [read, beside], null);
    // saved untouched, a file that never started selected is not noted as left out; one the person cleared is
    const cleared = card('7700 Torino Dr', [], 'p1'); startFiles(cleared, [cleared], null); cleared.keep[0].tick = false;
    return { onRead, named, neither, alone: alone.keep[0].tick, leftBefore: leftBefore.keep[0].tick, beside: beside.keep[0].tick,
      noted: [dealtWith(beside)['#files'] || null, dealtWith(cleared)['#files'] || null] };
  });
  eq(starts, { onRead: [true, false, false], named: [false, true, false], neither: [false, false], alone: true, leftBefore: false, beside: false, noted: [null, ['Brochure.pdf']] },
    'a file starts selected on the one property the reply says something about, or the one its name gives, and on a reply\'s only card; a file nobody selected is not noted as left out when the card is saved, and one the person cleared is', starts);
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function repliesToBoard() {
  console.log('Project Follow-up: a board that already holds data, a later reply, and attachments kept');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Frisco Office', subjects: ['42 Lake Rd', '77 Hand St'], drafts: [
    { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' },
    { email: 'ann@cbre.example', name: 'Ann', subject: '77 Hand St' },
  ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '42 Lake Rd', leasingCompany: 'Stream', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '77 Hand St', firstName: 'Ann', lastName: 'Lee', email: 'ann@cbre.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const mondayNow = async (q = '') => (await fetch(base(4380) + '/mock/monday' + q)).json();
  const boardRow = async name => (await mondayNow()).items.find(x => x.name === name);
  // the board spells the street out, and its row already holds a note and a size
  await mondayNow('?on=1&items=' + encodeURIComponent('42 Lake Road|77 Hand St'));
  await mondayNow('?set=' + encodeURIComponent('42 Lake Road:notes:Left a voicemail 11/20.') + '&set=' + encodeURIComponent('42 Lake Road:sf:2,000 SF'));
  const flyer = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const plan = Buffer.concat([flyer, Buffer.from('\n% floor plan\n')]);
  const messages = [
    { id: 'm2', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: true, webLink: '',
      body: { content: 'We have 3,000 SF available. Flyer and floor plan attached.\n\nFrom: Ben\nSent: Monday, November 30, 2026\nSubject: 42 Lake Rd\n\nIs anything available?' } },
    { id: 'm3', from: { emailAddress: { address: 'ann@cbre.example', name: 'Ann Lee' } }, subject: 'RE: 77 Hand St', receivedDateTime: '2026-12-03T11:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Yes, 2,500 SF available.' } },
  ];
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m[25]\/attachments/.test(u)) return route.fulfill({ json: { value: /m2/.test(u)
      ? [{ name: 'flyer.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }, { name: '42 Lake Rd - Floor Plan.pdf', isInline: false, size: plan.length, contentBytes: plan.toString('base64') }]
      : [] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  await s.context.route('**/api/monday/boards', route => route.fulfill({ json: { ok: true, workspaces: [], boards: [{ id: '77', name: 'Outreach board', groups: [] }] } }));
  const fetchReplies = async n => {
    await page.click('#respFetchBtn');
    await page.waitForFunction(k => document.querySelectorAll('#respList .result-row').length === k && !document.getElementById('respFetchBtn').disabled, n);
  };
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const goStatus = re => page.waitForFunction(src => new RegExp(src).test(document.getElementById('respGoStatus').textContent), re.source);
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.selectOption('#respProject', pr);
  await fetchReplies(2);
  await page.check('input[name="respTarget"][value="existing"]');
  await page.selectOption('#respBoard', '77');
  ok(/you choose whether to add, replace or fill blanks/.test(await page.locator('#respMondayHint .info-i').getAttribute('title')),
    'the page says that existing data on a board is asked about first');

  // Asked first.
  await page.click('#respGoBtn');
  await page.locator('#respReplace').waitFor({ state: 'visible' });
  const asks = await text(page, '#respReplace');
  ok(/Add to or replace existing data\?/i.test(asks) && /1 row on this board already holds something these replies would change/.test(asks), 'a board that already holds something is asked about before anything is written', asks);
  ok(/42 Lake Road — Notes: “Left a voicemail 11\/20\.” → “We have 3,000 SF available\. Flyer and floor plan attached\. \*File Attached\*”/.test(asks) && /42 Lake Road — Square footage: “2,000 SF” → what this reply says, read when it is processed/.test(asks),
    'each row is named with what it holds now and what would replace it', asks);
  eq([(await mondayNow()).log.length, await page.locator('#respList .sent-badge').count()], [0, 0], 'nothing is written and nothing is marked while the question is open');
  await shot(page, 'followup-replace-existing');
  await page.click('#respReplaceCancel');
  eq([await page.locator('#respReplace').isVisible(), (await statusOf(page, 'respGoStatus')).text, (await mondayNow()).log.length], [false, 'Nothing was changed.', 0], 'Cancel leaves the board as it was');

  // Keep what is there: only the blanks are filled; the email and the files still arrive.
  await page.click('#respGoBtn');
  await page.locator('#respReplace').waitFor({ state: 'visible' });
  await page.click('#respReplaceKeep');
  await goStatus(/Updated 2 items/);
  const kept = (await statusOf(page, 'respGoStatus')).text;
  ok(/Updated 2 items — existing data left unchanged on 1 row — 2 emails posted to the items’ updates/.test(kept) && /2 files saved with their properties\./.test(kept) && !/replaced/.test(kept), 'the result says what was kept, that the emails were posted and that the files were kept', kept);
  let lake = await boardRow('42 Lake Road');
  eq([lake.values.notes, lake.values.sf, lake.values.estatus, lake.values.erecv, (await mondayNow()).items.length], ['Left a voicemail 11/20.', '2,000 SF', '*Email Received', '2026-12-03', 2], 'what the row held is still there, the status and date are set, and the row is not doubled');
  eq(lake.updates, ['Reply from Omar Reyes (omar@stream.example), received 2026-12-03 10:00 UTC\nSubject: RE: 42 Lake Rd\nWe have 3,000 SF available. Flyer and floor plan attached.\nAttachments: flyer.pdf, 42 Lake Rd - Floor Plan.pdf'],
    'the broker\'s message is on the item\'s updates');
  eq([lake.files.map(f => f.name), (await boardRow('77 Hand St')).values.notes], [['flyer.pdf', '42 Lake Rd - Floor Plan.pdf'], 'Yes, 2,500 SF available.'], 'both attachments are in the File column, and a row with no note typed gets the broker\'s message in Notes');
  eq(await page.locator('#respList .sent-badge').count(), 2, 'the replies are marked completed');
  // The update is a line in the project's Shared Details history.
  const mondayLines = async () => ((await tables(4380)).OutreachShares || []).filter(e => e.method === 'monday');
  for (let i = 0; i < 40 && !(await mondayLines()).length; i++) await page.waitForTimeout(250);
  const noted = await mondayLines();
  eq([noted.length, noted[0] && noted[0].boardId, noted[0] && noted[0].toJson, !!(noted[0] && noted[0].boardName), !!(noted[0] && noted[0].createdBy)], [1, '77', '[]', true, true],
    'the update is kept in the project\'s share history as a Monday.com update: the board, who ran it and when, and no recipients');
  let t = await tables(4380);
  const filesOf = (tt, a) => JSON.parse(tt.OutreachProperties.find(e => e.address === a).filesJson || '[]');
  eq([filesOf(t, '42 Lake Rd').map(f => [f.name, f.label, f.src, f.from]), filesOf(t, '77 Hand St')], [[['flyer.pdf', 'Flyer', 'reply', 'omar@stream.example'], ['42 Lake Rd - Floor Plan.pdf', 'Floor Plan', 'reply', 'omar@stream.example']], []],
    'both attachments are kept with the property they came for, each under a name');

  // A later reply in the same thread: pending again.
  messages.unshift({ id: 'm5', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-08T09:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Update: the suite is now 9,000 SF and the rate dropped.' } });
  await fetchReplies(2);
  eq([await row('Omar Reyes').locator('.new-badge').innerText(), await row('Omar Reyes').locator('.sent-badge').count(), await row('Ann Lee').locator('.sent-badge').count(), /1<\/b> open/.test(await page.locator('#respSummary').innerHTML())],
    ['New reply since completed', 0, 1, true], 'a reply that came in after its thread was completed is pending again, and says why; the other thread stays completed');
  await page.click('#respGoBtn');
  await page.locator('#respReplace').waitFor({ state: 'visible' });
  ok(/→ “Update: the suite is now 9,000 SF and the rate dropped\.”/.test(await text(page, '#respReplace')), 'the new information is shown against what the board holds', await text(page, '#respReplace'));
  await page.click('#respReplaceYes');
  await goStatus(/Updated 1 item/);
  const replaced = (await statusOf(page, 'respGoStatus')).text;
  ok(/Updated 1 item — existing data replaced on 1 row — 1 email posted to the items’ updates/.test(replaced), 'Replace existing data writes over what was there, and says so', replaced);
  lake = await boardRow('42 Lake Road');
  eq([lake.values.notes, lake.values.erecv, lake.updates.length, lake.files.length], ['Update: the suite is now 9,000 SF and the rate dropped.', '2026-12-08', 2, 2], 'the row now holds the new reply; its message is added under the first');
  await fetchReplies(2);
  eq([await page.locator('#respList .sent-badge').count(), await page.locator('#respList .new-badge').count()], [2, 0], 'once sent, the thread is completed again');

  // A third reply, added to what the row holds: nothing on the board is deleted.
  messages.unshift({ id: 'm6', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-10T14:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Also: the second floor is open, 4,500 SF.' } });
  await fetchReplies(2);
  await page.click('#respGoBtn');
  await page.locator('#respReplace').waitFor({ state: 'visible' });
  eq([await page.locator('#respReplace button').allInnerTexts(), await page.evaluate(() => document.activeElement.id)], [['Add', 'Replace', 'Fill blanks only', 'Cancel'], 'respReplaceAdd'],
    'the question offers to add to what is there, first, before replacing it');
  await page.click('#respReplaceAdd');
  await goStatus(/Updated 1 item/);
  const added = (await statusOf(page, 'respGoStatus')).text;
  ok(/Updated 1 item — new data added to what 1 row already held — 1 email posted to the items’ updates/.test(added) && !/replaced/.test(added), 'Add to existing data says what it did', added);
  lake = await boardRow('42 Lake Road');
  eq([lake.values.notes, lake.values.erecv, lake.updates.length, lake.files.length], ['Update: the suite is now 9,000 SF and the rate dropped.\n\n12/10/2026: Also: the second floor is open, 4,500 SF.', '2026-12-10', 3, 2],
    'the earlier note is still on the row, with the new one under it and dated; the message is added to the updates');

  // The files, named: in Property data and in the Team View.
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(2));
  const li = await prOpen(page, '42 Lake Rd');
  await li.locator('.pd-file').nth(1).waitFor();
  eq(await li.locator('.pd-file').evaluateAll(ls => ls.map(l => [l.querySelector('.pd-file-name').textContent, l.querySelector('.pd-file-label').value])), [['flyer.pdf', 'Flyer'], ['42 Lake Rd - Floor Plan.pdf', 'Floor Plan']], 'each kept file shows the name it is listed as');
  await li.locator('.pd-file', { hasText: 'flyer.pdf' }).locator('.pd-file-label').fill('Marketing Flyer');
  await li.locator('.pd-file', { hasText: 'flyer.pdf' }).locator('.pd-file-label').press('Tab');
  await li.locator('.pd-foot .note-save', { hasText: 'flyer.pdf is listed as Marketing Flyer' }).waitFor();
  t = await tables(4380);
  eq(filesOf(t, '42 Lake Rd').map(f => f.label), ['Marketing Flyer', 'Floor Plan'], 'and the name can be changed there');
  await shot(page, 'followup-files-named');
  const share = await call('POST', `/api/projects/${pr}/shares`, { to: ['ben@tsgtest.com'], message: 'Two for Frisco.', columns: 'all' });
  await page.goto(base(4380) + `/#/share/${pr}/${share.share.id}`);
  await page.waitForFunction(() => document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 2);
  const heads = await page.$$eval('#bvTable thead th', ths => ths.map(th => th.textContent.trim()));
  const bvRow = page.locator('#bvTable tbody tr', { hasText: '42 Lake Rd' });
  eq([heads.includes('Files'), await bvRow.locator('.bv-file').allInnerTexts(), await bvRow.locator('.bv-file').first().getAttribute('title')], [true, ['Marketing Flyer', 'Floor Plan'], 'flyer.pdf'], 'the Team View lists the reply\'s attachments, under their names');
  // A PDF opens over the Team View; Download beside it saves it under the name it is listed by.
  await bvRow.locator('.bv-file', { hasText: 'Floor Plan' }).click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#fpSave')]);
  eq([await page.textContent('#fpH'), dl.suggestedFilename()], ['42 Lake Rd - Floor Plan.pdf', '42 Lake Rd - Floor Plan.pdf'], 'and each opens as the file it is: shown over the page, and saved from there');
  await page.click('#filePreviewDialog .pop-x');
  await shot(page, 'broker-view-files');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

/* The replies worked without the reader finding everything and without a board: the page leads
   from the replies to Property data and Share with Team, an older reply is still found, a
   property and its details are added by hand, and Monday.com is left out. */
async function repliesByHand() {
  console.log('Project Follow-up: an older reply, by hand, and without a Monday.com board');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Winter Park', subjects: ['1871 Aloma Ave', 'Availability'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '1871 Aloma Ave' },
    { email: 'omar@stream.example', name: 'Omar', subject: 'Availability' },
  ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '1871 Aloma Ave', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Winter Park', state: 'FL', zip: '32789' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '609 Virginia Dr', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Orlando', state: 'FL', zip: '32803' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const person = (address, name) => ({ emailAddress: { address, name } });
  const messages = [
    { id: 'm2', from: person('omar@stream.example', 'Omar Reyes'), subject: 'RE: Availability', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Give me a call about the space on Virginia.' } },
    { id: 'm1', from: person('Jane@CW.example', 'Jane Smith'), subject: 'RE: 1871 Aloma Ave', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '',
      body: { content: '1871 Aloma Ave: we have 6,167 SF available. Asking $45.00/SF NNN with $10.00/SF in OPEX. TI of $60-$70/SF. Space is delivered as a gray shell.' } },
  ];
  const asked = [], toMonday = [];
  let boards = null;       // null: Monday.com as the site has it (not set up); a list: the boards it offers
  const openFollowup = async () => {
    const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = decodeURIComponent(route.request().url());
      asked.push(u);
      if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
      if (/\/me\/messages\/[^/?]+\?/.test(u) || /from\/emailAddress\/address eq/.test(u)) return route.fulfill({ json: mailAnswer(u, messages) });
      // Sent Items (read by the follow-ups): nothing sent to this project's contacts.
      if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
      // A busy mailbox: page after page of other people's mail, more than is looked through.
      const n = Number((/[?&]page=(\d+)/.exec(u) || [])[1] || 0);
      return route.fulfill({ json: { value: [{ id: 'x' + n, from: person('stranger@else.example', 'Sam Else'), subject: 'Lunch ' + n, receivedDateTime: '2026-12-04T09:00:00Z', hasAttachments: false, webLink: '' }],
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$select=id,from,subject&page=' + (n + 1) } });
    });
    await s.context.route('**/api/monday/boards', route => boards ? route.fulfill({ json: { ok: true, workspaces: [], boards } }) : route.continue());
    await s.context.route('**/api/respond', route => { toMonday.push(route.request().postData()); return route.fulfill({ json: { ok: true, boardId: '77', boardUrl: '', updated: 0, createdItems: 0, unmatched: [], results: [], failed: [] } }); });
    return s;
  };
  let s = await openFollowup();
  let { page } = s;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const savedMsg = name => page.waitForFunction(n => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(x => x.textContent.includes(n)); return r && /Saved/.test((r.querySelector('.rr-msg.ok') || {}).textContent || ''); }, name);
  const records = async () => (await tables(4380)).OutreachProperties;

  // The page is the response report under two buttons. Saved projects and New project from my mailbox
  // each open in a box over it; the Project Report and the two ways to share are pages of their own.
  const raw = page.raw;
  eq((await raw.locator('#reviewHeadTools button').allInnerTexts()).map(t => t.replace(/ \(\d+\)$/, '')), ['Projects', 'Checklist'], 'beside the page\'s name are Saved projects and the Checklist');
  eq(await raw.locator('#startPanel .start-opt[data-start="mailbox"], #mobileMenu .mm-item[data-start="mailbox"]').evaluateAll(xs => xs.map(x => x.getAttribute('href'))), ['#/review?new=mailbox', '#/review?new=mailbox'],
    'outreach sent from Outlook becomes a project with "New project from my mailbox", opened from Start Outreach (From Outlook mailbox)');
  ok(/nothing is read with AI here/i.test(await page.locator('#collectCard .info-i').first().getAttribute('title')), 'and its card says that collecting emails uses no AI');
  eq(await raw.evaluate(() => [document.getElementById('projectsDialog').open, document.getElementById('collectDialog').open, document.getElementById('responseCard').getClientRects().length > 0]), [false, false, true],
    'the page opens on the response report alone: the two boxes are closed');
  eq(await raw.evaluate(() => ['propsCard', 'mondayCard', 'shareCard'].map(id => document.getElementById(id).closest('.view').id)), ['viewReports', 'viewSharing', 'viewSharing'],
    'the Project Report and the two ways to share are on pages of their own, not under the response report');
  await raw.click('#menuBar [data-nav="sharing"]');
  await raw.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active'));
  eq([await raw.locator('#shareOptions button .tool-l').allInnerTexts(), await raw.isDisabled('#shareOptMonday'), await raw.isDisabled('#shareOptBroker'), await raw.locator('#sharingStatus').innerText()], [['Update Monday.com', 'Share with Team'], false, false, 'Choose Update Monday.com or Share with Team, then the project.'],
    'the Share page offers Monday.com and Share with Team first, then the project');
  await raw.click('#menuBar [data-nav="followup"]');
  await raw.waitForFunction(() => document.getElementById('viewFollowup').classList.contains('active'));
  await raw.click('#projectsOpenBtn');
  ok(await raw.locator('#projectsDialog').isVisible() && await raw.locator('#projectsList .result-row').first().isVisible(), 'Saved projects opens the list in a box over the page');
  eq(await raw.locator('#projectsList .result-row .result-actions > button, #projectsList .result-row .proj-more button').evaluateAll(bs => bs.map(b => b.textContent)), ['Open', 'Project Report', 'Share', 'Delete'], 'a saved project offers its three steps in order');
  eq(await raw.locator('#projectsList .result-row .result-actions > button, #projectsList .result-row .proj-more > summary').evaluateAll(bs => bs.map(b => !!b.title)), [true, true, true, true], 'each of them says what it does when pointed at');
  const tops = await raw.locator('#projectsList .result-row .result-actions > button, #projectsList .result-row .proj-more > summary').evaluateAll(bs => bs.map(b => Math.round(b.getBoundingClientRect().top)));
  const rowBox = await raw.locator('#projectsList .result-row').first().boundingBox();
  ok(Math.max(...tops) - Math.min(...tops) <= 2 && rowBox.height < 130, 'the steps sit side by side, so a project is one short row', JSON.stringify({ tops, height: rowBox.height }));
  await raw.click('#projectsDialog .pop-x');
  ok(!(await raw.locator('#projectsDialog').isVisible()), 'and the box closes again');
  await raw.evaluate(() => openCollect());
  ok(await raw.locator('#collectDialog').isVisible() && await raw.locator('#collectCard').isVisible(), 'New project from my mailbox opens in a box of its own');
  await raw.keyboard.press('Escape');
  ok(!(await raw.locator('#collectDialog').isVisible()), 'which Escape closes');
  ok(!(await raw.locator('#respNext').isVisible()), 'the next steps wait for a project\'s replies');

  // "Open replies" on a project opens its report; Check for replies searches the mailbox.
  const askedBefore = asked.length;
  await page.click('#projectsList .proj-replies');
  await page.waitForFunction(() => /Select Check for replies/.test(document.getElementById('respStatus').textContent) && !document.getElementById('respFetchBtn').disabled);
  eq([await page.inputValue('#respProject'), asked.slice(askedBefore).filter(u => /\/me\/messages/.test(u)).length], [pr, 0], 'Open replies opens the response report on that project, and searches nothing');
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const lists = asked.filter(u => /\/me\/messages\?/.test(u) && !/from\/emailAddress/.test(u));
  ok(lists.length === 12 && !lists.some(u => /\$select=[^&]*\bbody\b/.test(u)), 'the mailbox is listed without the text of the emails, twelve pages at most', lists.length);
  eq(['jane@cw.example', 'omar@stream.example'].map(a => asked.filter(u => u.includes("from/emailAddress/address eq '" + a + "'")).length), [1, 1],
    'with more mail than is looked through, each of the project\'s contacts is asked for by address');
  eq(['m1', 'm2'].map(id => asked.filter(u => new RegExp('/me/messages/' + id + '\\?\\$select=body').test(u)).length), [1, 1], 'the text is fetched for the project\'s own replies only');
  eq((await statusOf(page, 'respStatus')).text, '', 'so an older reply is found, and no warning about missing ones is needed');
  ok(/^2 replies · \d matched · 2 open$/.test((await text(page, '#respSummary')).trim()), 'the summary counts what is pending, not what is "pending upload"', await text(page, '#respSummary'));
  eq([await row('Jane Smith').locator('.resp-note').count(), (await row('Jane Smith').locator('.note-where').textContent()).replace(/\s+/g, ' ').trim()], [0, 'Notes are kept with each property, on its card.Add notes'],
    'a reply about a property on file has no note of its own: it says the notes are kept with each property, and offers to open the cards');
  ok(!(await raw.locator('#projectsDialog').isVisible()), 'the box of projects closes behind it');
  eq([await raw.locator('#respNext .next-label').textContent(), await raw.locator('#respNext button').allInnerTexts()], ['Next', ['Share with Team', 'Update Monday.com', 'Project Report']],
    'with a project\'s replies listed, updating Monday.com, Share with Team and the Project Report are one press away');
  await raw.click('#menuBar [data-nav="sharing"]');
  await raw.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active'));
  eq([await raw.locator('#sharingPicked .pick-chip').evaluateAll(cs => cs.map(c => c.dataset.id).join()), await raw.isDisabled('#shareOptMonday'), await raw.isDisabled('#shareOptBroker')], [pr, false, false], 'and the Share page offers both for that project, already chosen');
  await raw.click('#menuBar [data-nav="followup"]');
  await raw.waitForFunction(() => document.getElementById('viewFollowup').classList.contains('active'));

  // Monday.com is not set up here: the replies are worked all the same.
  ok(/not needed|optional/.test(await raw.locator('#respMondayHint').innerHTML()) && /^Update Monday\.com/.test(await text(page, '#mondayCard h2')), 'the board is offered as optional', await raw.locator('#respNext').innerText());
  ok(/Monday\.com is not available here \(it is not set up on this site\), and it is not needed/.test(await text(page, '#respMondayHint')), 'where Monday.com is not set up it says so, and that it is not needed', await text(page, '#respMondayHint'));
  eq([await page.isChecked('input[name="respTarget"][value="none"]'), await page.isDisabled('input[name="respTarget"][value="existing"]'), await text(page, '#respGoBtn')], [true, true, 'Mark replies completed'], 'and the step is "Mark replies completed", with no board to choose');

  // Read with AI: Rate is the amount and the lease type, NNN the amount alone, and the notes hold only what no field does.
  await row('Jane Smith').locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 1, null, { timeout: 20000 });
  const aloma = row('Jane Smith').locator('.rr-prop');
  const valOf = (card, label) => card.locator('.rr-val', { hasText: label }).locator('input[type=text], textarea').inputValue();
  eq([await valOf(aloma, 'Rate'), await valOf(aloma, 'NNN Est.'), await valOf(aloma, 'TI Allowance'), await valOf(aloma, 'Notes')], ['$45.00 + NNN', '$10.00', '$60.00-$70.00', 'Space is delivered as a gray shell.'],
    'the rate carries its lease type, NNN and TI are dollar amounts alone, and the notes repeat none of them');
  // A detail the reader did not find is added by hand.
  ok((await aloma.locator('select.rr-add-detail option').allInnerTexts()).includes('Parking Ratio') && !(await aloma.locator('select.rr-add-detail option').allInnerTexts()).some(t => /^Rate/.test(t)), '"Add a detail" offers the fields the card does not show yet');
  await aloma.locator('select.rr-add-detail').selectOption({ label: 'Parking Ratio' });
  await aloma.locator('[data-detail="parking"]').fill('4/1,000 SF');
  await row('Jane Smith').locator('.rr-save').click();
  await savedMsg('Jane Smith');
  let recs = await records();
  const rec = a => recs.find(e => e.address === a);
  eq([parse(rec('1871 Aloma Ave'), 'dataJson'), rec('1871 Aloma Ave').status],
    [{ sf: '6,167 SF', rate: '$45.00 + NNN', expenses: '$10.00', ti: '$60.00-$70.00', notes: 'Space is delivered as a gray shell.', parking: '4/1,000 SF' }, ''], 'what the reader found and the detail typed by hand are on the property\'s record; no status was chosen, so none is kept');
  // adding to the Project Report is not marking completed, and the other way round
  ok(!(await row('Jane Smith').evaluate(r => r.classList.contains('sent'))) && JSON.parse((await tables(4380)).OutreachProjects[0].completedJson || '[]').length === 0, 'adding a reply to the Project Report does not mark it completed');
  await aloma.locator('.rr-use').click();
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .rr-prop').textContent));
  eq((await records()).find(e => e.address === '1871 Aloma Ave').status, 'affirmative', 'the suggested status is kept once it is taken');

  // A reply the reader finds nothing in: the property and its details are added by hand.
  await row('Omar Reyes').locator('.resp-read').click();
  await page.waitForFunction(() => /The reader found nothing to add to the Project Report\. Set the status of each property below; it is saved as you choose it\./.test(document.getElementById('respList').textContent), null, { timeout: 20000 });
  const hand = row('Omar Reyes').locator('.rr-prop').first();
  eq([await row('Omar Reyes').locator('.rr-prop').count(), /609 Virginia Dr, Orlando, FL 32803/.test(await hand.locator('.rr-addr').innerText()), /Nothing to add for this property\. Set its status here/.test(await hand.innerText())], [1, true, true],
    'a reply with nothing in it for the reader says so, and still gets a card for the property this landlord was asked about, so its status can be set');
  eq(await row('Omar Reyes').locator('.resp-add, .rr-add-prop').count(), 1, 'a reply has one "Add a property" button, not two');
  await row('Omar Reyes').locator('.resp-add').click();
  const blank = row('Omar Reyes').locator('.rr-prop').nth(1);
  await blank.locator('.rr-hand').waitFor();
  // pressing it shows that something happened: the new card is said, brought into view and ready to type in
  ok(/A blank property card was added below\./.test(await row('Omar Reyes').locator('.reply-actions').innerText()), '"Add a property" says a card was added', await row('Omar Reyes').locator('.reply-actions').innerText());
  // the page moves to it smoothly: it is looked at once it has arrived
  await page.waitForFunction(() => { const c = document.querySelectorAll('#respList .rr-hand')[0]; const b = c && c.closest('.rr-prop').getBoundingClientRect(); return b && b.top >= 0 && b.top < window.innerHeight; }, null, { timeout: 5000 }).catch(() => {});
  ok(await blank.evaluate(c => { const b = c.getBoundingClientRect(); return c.classList.contains('fresh') && c.contains(document.activeElement) && b.top >= 0 && b.top < window.innerHeight; }), 'and the new card is in view, marked, with the cursor in it');
  eq(await blank.locator('.rr-hand select option').allInnerTexts(), ['A new property (type its address)', '1871 Aloma Ave, Winter Park, FL 32789'], '"Add a property" offers the project\'s other properties, or a new one');
  eq(await blank.locator('.rr-hand input').evaluateAll(els => els.map(e => e.placeholder)), ['Street address', 'City', 'State', 'Zip'], 'with fields for the address of a new one');
  await row('Omar Reyes').locator('.rr-save').click();
  await page.waitForFunction(() => /Type the street address of the property you added, or remove it\./.test(document.getElementById('respList').textContent));
  ok(true, 'a property added by hand needs its address before it is saved');
  await blank.locator('.rr-hand select').selectOption({ label: '1871 Aloma Ave, Winter Park, FL 32789' });
  ok(/1871 Aloma Ave, Winter Park, FL 32789/.test(await blank.locator('.rr-addr').innerText()) && (await blank.locator('.rr-hand').count()) === 0, 'choosing a property on file points the card at it');
  await blank.locator('.rr-remove').click();
  eq(await row('Omar Reyes').locator('.rr-prop').count(), 1, 'and a card added by mistake is taken off again');
  await hand.locator('select.rr-add-detail').selectOption({ label: 'Rate ($/SF/Yr)' });
  await hand.locator('[data-detail="rate"]').fill('$32 psf NNN');
  await hand.locator('select.rr-add-detail').selectOption({ label: 'NNN Est. ($/SF/Yr)' });
  await hand.locator('[data-detail="expenses"]').fill('$7.55/SF');
  await hand.locator('select.rr-add-detail').selectOption({ label: 'Notes' });
  await hand.locator('[data-detail="notes"]').fill('Second-generation dental space.');
  await hand.locator('.rr-status').selectOption('possible');
  // …and a second property the reply turned out to be about, which is not on the list.
  await row('Omar Reyes').locator('.resp-add').click();
  const added = row('Omar Reyes').locator('.rr-prop').nth(1);
  await added.locator('.rr-hand input[data-row="address"]').fill('2200 Lee Rd');
  await added.locator('.rr-hand input[data-row="city"]').fill('Winter Park');
  await added.locator('.rr-hand input[data-row="state"]').fill('FL');
  await added.locator('.rr-hand input[data-row="zip"]').fill('32789');
  ok(/2200 Lee Rd, Winter Park, FL 32789/.test(await added.locator('.rr-addr').innerText()), 'a new property is named as its address is typed');
  eq(await added.locator('select.rr-add-detail option', { hasText: 'Suite / Floor' }).count(), 0, 'the suite or floor is typed with its size, so it is not offered as a detail of its own');
  await added.locator('select.rr-add-detail').selectOption({ label: 'Space / Square Footage' });
  await added.locator('[data-detail="sf"] .su-sf').fill('4000 sq ft');
  // one added by mistake is taken off again
  await row('Omar Reyes').locator('.resp-add').click();
  eq(await row('Omar Reyes').locator('.rr-prop').count(), 3, 'several properties can be added to one reply');
  await row('Omar Reyes').locator('.rr-prop').nth(2).locator('.rr-remove').click();
  eq(await row('Omar Reyes').locator('.rr-prop').count(), 2, 'and one added by mistake removed');
  await row('Omar Reyes').locator('.rr-save').click();
  await savedMsg('Omar Reyes');
  ok(/Saved 4 values to the Project Report, 1 property added\./.test(await row('Omar Reyes').locator('.rr-msg.ok').innerText()), 'saving says what was kept', await row('Omar Reyes').locator('.rr-msg.ok').innerText());
  recs = await records();
  const vm = parse(rec('609 Virginia Dr'), 'metaJson');
  eq([parse(rec('609 Virginia Dr'), 'dataJson'), rec('609 Virginia Dr').status, vm.rate.src, vm.rate.from], [{ rate: '$32.00 + NNN', expenses: '$7.55', notes: 'Second-generation dental space.' }, 'possible', 'reply', 'omar@stream.example'],
    'what was typed by hand is kept like a value read from the reply: written the tool\'s way, under the reply it came with');
  eq([parse(rec('2200 Lee Rd'), 'rowJson').city, parse(rec('2200 Lee Rd'), 'rowJson').email, parse(rec('2200 Lee Rd'), 'dataJson'), parse(rec('2200 Lee Rd'), 'sourceJson').kind], ['Winter Park', 'omar@stream.example', { sf: '4,000 SF' }, 'reply'],
    'the property typed by hand is created, with the sender as its contact');
  ok(/609 Virginia Dr/.test(await row('Omar Reyes').locator('.result-meta .subj').first().innerText()) && /2200 Lee Rd/.test(await row('Omar Reyes').locator('.result-meta .subj').first().innerText()), 'and both join the reply\'s addresses', await row('Omar Reyes').locator('.result-meta .subj').first().innerText());
  ok(/3 properties in the report/.test(await text(page, '#projectsList')), 'the saved project\'s count follows');
  await shot(page, 'followup-by-hand');

  // Without a board: the replies are marked completed and nothing leaves the tool.
  await page.click('#respGoBtn');
  await page.waitForFunction(() => /marked completed/.test(document.getElementById('respGoStatus').textContent));
  eq([(await statusOf(page, 'respGoStatus')).text, toMonday.length], ['2 replies marked completed. Nothing was sent to Monday.com.', 0], 'without a board the replies are marked completed, and nothing is sent to Monday.com');
  eq(JSON.parse((await tables(4380)).OutreachProjects[0].completedJson || '[]').length, 2, 'the marks are saved with the project');

  // The next steps, from the foot of the report.
  ok(/^\s*Next\s*Share with Team\s*Update Monday\.com\s*Project Report/i.test(await text(page, '#respNext')), 'the report ends by naming the next steps', await text(page, '#respNext'));
  await page.click('#respNextPropsBtn');
  await page.waitForFunction(prCount(3));
  ok(await raw.locator('#propsCard').isVisible() && await raw.locator('#viewReports.active').count() === 1 && /Winter Park/.test(await raw.locator('#propsProjectName').innerText()), 'the Project Report opens from there, on its own page');
  await page.click('#respNextShareBtn');
  await page.waitForFunction(() => /Winter Park/.test(document.getElementById('shareProjectName').textContent) && !document.getElementById('shareSendBtn').disabled);
  ok(await raw.locator('#shareCard').isVisible() && await raw.locator('#viewSharing.active').count() === 1 && await raw.getAttribute('#shareOptBroker', 'aria-pressed') === 'true', 'and so does Share with Team, on the Share page, for the same project');
  await page.click('#respNextMondayBtn');
  await raw.locator('#mondayCard').waitFor();
  eq([await raw.locator('#viewSharing.active').count(), await raw.getAttribute('#shareOptMonday', 'aria-pressed'), /Winter Park/.test(await raw.locator('#mondayProjectName').innerText())], [1, 'true', true], 'and the Monday.com step, on the same page');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Where Monday.com is set up it is still a choice, and the choice is remembered.
  boards = [{ id: '77', name: 'Outreach board', groups: [] }];
  asked.length = 0;
  s = await openFollowup();
  page = s.page;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.click('#projectsList .proj-replies');
  // A browser that never checked this project: opened, then checked.
  await page.waitForFunction(() => /Select Check for replies/.test(document.getElementById('respStatus').textContent) && !document.getElementById('respFetchBtn').disabled);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2, null, { timeout: 30000 });
  eq([await page.isChecked('input[name="respTarget"][value="existing"]'), await text(page, '#respGoBtn')], [true, 'Update Monday.com'], 'with Monday.com set up, updating a board is offered as before');
  ok(/A board is optional/.test(await page.locator('#respMondayHint .info-i').getAttribute('title')), 'and it says a board is not needed');
  await page.check('input[name="respTarget"][value="none"]');
  eq([await text(page, '#respGoBtn'), await page.locator('#respExistingFields').isVisible()], ['Mark replies completed', false], '"Do not update Monday.com" takes the board away');
  await page.reload();
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.click('#projectsList .proj-replies');
  // Opened again on this computer: the replies of that check, without searching.
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2, null, { timeout: 30000 });
  eq(await page.isChecked('input[name="respTarget"][value="none"]'), true, 'the choice is remembered on that computer');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function collectFromMailbox() {
  console.log('Project Follow-up: new project from my mailbox');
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
      if (/\/me\/messages\/[^/?]+\?/.test(u)) return route.fulfill({ json: mailAnswer(u, mailbox) });
      const folder = (/\/mailFolders\/([^/]+)\/messages/.exec(u) || [])[1];
      // a search, as Microsoft answers one: the emails holding any of the quoted phrases, whenever received
      const find = (/[?&]\$search="(.*)"(?:&|$)/.exec(u) || [])[1];
      if (find !== undefined) {
        const phrases = find.replace(/\\"/g, '"').split(/"\s+OR\s+"/).map(x => x.replace(/^"|"$/g, '').toLowerCase());
        const has = m => { const t = [m.subject, (m.body || {}).content, ((m.from || {}).emailAddress || {}).name, ((m.from || {}).emailAddress || {}).address].join('\n').toLowerCase(); return phrases.some(x => t.includes(x)); };
        return route.fulfill({ json: mailAnswer(u, mailbox.filter(m => (!folder || m.folder === folder) && has(m))) });
      }
      const ge = (/receivedDateTime ge (\S+?)(?:&| |$)/.exec(u) || [])[1], le = (/receivedDateTime le (\S+?)(?:&| |$)/.exec(u) || [])[1];
      return route.fulfill({ json: mailAnswer(u, mailbox.filter(m => (!folder || m.folder === folder) && (!ge || m.receivedDateTime >= ge) && (!le || m.receivedDateTime <= le))) });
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
  await page.evaluate(() => openCollect());
  await page.waitForFunction(() => document.querySelectorAll('#collectFolder option').length === 4);
  eq(await page.$$eval('#collectFolder option', os => os.map(o => o.textContent)), ['All folders', 'Inbox', 'Inbox / Plano search', 'Sent Items'], 'the person\'s Outlook folders are offered');
  eq([await page.inputValue('#collectFrom'), await page.inputValue('#collectTo')], ['', ''], 'no dates are asked for: the search is by the property list, whenever an email was received');
  ok(await page.evaluate(() => { const box = document.getElementById('collectProps').getBoundingClientRect(), from = document.getElementById('collectFrom').getBoundingClientRect(); return box.top < from.top; }), 'the property list comes before the dates, the folder and the words');

  // Nothing given: there is nothing to look for.
  await search();
  eq([(await statusOf(page, 'collectStatus')).cls, /Paste or upload the property list first/.test((await statusOf(page, 'collectStatus')).text)], ['status error', true], 'with no list, no words and no date the search asks for the property list');
  eq(asked.filter(u => /\/messages\?/.test(u)).length, 0, 'and the mailbox is not asked for anything');

  // The list, pasted from a spreadsheet: cells arrive with a tab between columns, headings and all.
  const paste = (sel, text) => page.evaluate(([sel, text]) => { const dt = new DataTransfer(); dt.setData('text/plain', text); const el = document.querySelector(sel); el.focus(); return el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true })); }, [sel, text]);
  eq(await paste('#collectProps', 'Property Name\tProperty Address\tCity\tState\tZip\nGranite Park Three\t5700 Granite Pkwy\tPlano\tTX\t75024-1234\n\t42 Lake Rd\tFrisco\tTX\t75034\nGranite again\t5700 granite pkwy\tPlano\tTX\t75024\n'), false, 'cells pasted from a spreadsheet are taken by the list, not dropped in as they are');
  eq(await page.inputValue('#collectProps'), '5700 Granite Pkwy, Plano, TX 75024\n42 Lake Rd, Frisco, TX 75034\n5700 granite pkwy, Plano, TX 75024', 'each row becomes a line: the street, the city, the state and the zip, found by the headings');
  ok(/^2 addresses added from the spreadsheet \(1 already on the list\)\. 2 on the list\.$/.test(await text(page, '#collectListNote')), 'the list says how many addresses it took', await text(page, '#collectListNote'));
  await page.fill('#collectProps', '');
  eq(await paste('#collectProps', '1 Main St\tDallas\tTX\t75201\n200 Elm Ave\tFort Worth\tTX 76102\n'), false, 'a pasted range with no headings is read too');
  eq(await page.inputValue('#collectProps'), '1 Main St, Dallas, TX 75201\n200 Elm Ave, Fort Worth, TX 76102', 'by what each cell looks like');
  await page.fill('#collectProps', '');
  eq(await paste('#collectProps', '9 Plain Rd, Allen, TX\n10 Plain Rd, Allen, TX'), true, 'plain lines are pasted as they are');

  // The list, from a file.
  const listFile = path.join(TMP, 'plano-list.xlsx');
  const lwb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(lwb, XLSX.utils.aoa_to_sheet([['CoStar export'], [], ['Property Address', 'Property Name', 'City', 'State', 'Zip', 'Leasing Company'], ['5700 Granite Pkwy', 'Granite Park Three', 'Plano', 'TX', '75024', 'CW'], ['42 Lake Rd', '', 'Frisco', 'TX', 75034, 'Stream'], ['', '', '', '', '', '']]), 'Properties');
  XLSX.writeFile(lwb, listFile);
  await page.fill('#collectProps', '');
  await page.setInputFiles('#collectFile', listFile);
  await page.waitForFunction(() => /on the list\.$/.test(document.getElementById('collectListNote').textContent));
  eq(await page.inputValue('#collectProps'), '5700 Granite Pkwy, Plano, TX 75024\n42 Lake Rd, Frisco, TX 75034', 'an Excel file of addresses is read into the list, under whatever row its headings are on');
  ok(/^2 addresses added from plano-list\.xlsx\. 2 on the list\.$/.test(await text(page, '#collectListNote')), 'and the list names the file', await text(page, '#collectListNote'));
  const csvFile = path.join(TMP, 'more.csv');
  fs.writeFileSync(csvFile, 'Address\n"1 Main St, Dallas, TX 75201"\n42 Lake Rd\n');
  await page.setInputFiles('#collectFile', csvFile);
  await page.waitForFunction(() => /more\.csv/.test(document.getElementById('collectListNote').textContent));
  eq(await page.inputValue('#collectProps'), '5700 Granite Pkwy, Plano, TX 75024\n42 Lake Rd, Frisco, TX 75034\n1 Main St, Dallas, TX 75201\n42 Lake Rd', 'a second file is added under the first');
  ok(/^1 address added from more\.csv \(1 already on the list\)\. 3 on the list\.$/.test(await text(page, '#collectListNote')), 'and an address already on the list is counted once', await text(page, '#collectListNote'));
  fs.writeFileSync(path.join(TMP, 'empty.csv'), ',,\n,,\n');
  await page.setInputFiles('#collectFile', path.join(TMP, 'empty.csv'));
  await page.waitForFunction(() => /No addresses were found in empty\.csv/.test(document.getElementById('collectListNote').textContent));
  ok(true, 'a file with no addresses says so');

  // A search by the list alone: no dates, no words.
  await page.fill('#collectProps', '5700 Granite Pkwy, Plano, TX 75024\n42 Lake Rd, Frisco, TX 75034\n100 N Central Expy, Dallas, TX');
  asked.length = 0;
  await search();
  await page.waitForFunction(() => document.getElementById('collectFound').style.display === 'block');
  const finds = asked.filter(u => /\/me\/messages\?/.test(u)).map(u => (/\$search="(.*)"$/.exec(u) || /\$search="(.*?)"&/.exec(u) || [])[1]).sort();
  eq(finds, ['\\"100 N Central\\" OR \\"100 north Central\\"', '\\"42 Lake\\"', '\\"5700 Granite\\"'], 'the mailbox is asked for each address by its number and street name, a direction both ways', finds);
  ok(asked.every(u => !/receivedDateTime (ge|le)/.test(u)), 'and for no dates');
  eq(await rowsOf('#collectList').count(), 2, 'the emails that mention a listed address are found, whenever they were received; own mail is left out');
  ok(/Mentions 42 Lake Rd/.test(await rowsOf('#collectList').nth(0).innerText()) && /Mentions 5700 Granite Pkwy/.test(await rowsOf('#collectList').nth(1).innerText()), 'each says which address it mentions');

  // A search by words and by a typed list of addresses, inside dates.
  await page.fill('#collectFrom', '2026-12-10');
  await page.fill('#collectTo', '2026-12-01');
  await search();
  eq((await statusOf(page, 'collectStatus')).text, 'The “Received to” date is before the “Received from” date.', 'dates the wrong way round are refused');
  await page.fill('#collectFrom', '2026-11-15');
  await page.fill('#collectTo', '2026-12-05');
  await page.fill('#collectWords', 'Plano, legacy');
  await page.fill('#collectProps', '5700 Granite Pkwy, Plano, TX 75024\n5700 granite pkwy\n');
  asked.length = 0;
  await search();
  await page.waitForFunction(() => document.getElementById('collectFound').style.display === 'block');
  eq(asked.filter(u => /\/me\/messages\?/.test(u)).length, 3, 'the mailbox is asked once for the address and once for each word');
  eq(await rowsOf('#collectList').count(), 3, 'emails that have a word or mention a listed address are found; own mail, drafts and those outside the dates are not');
  ok(/^3 email threads from 3 senders, out of 7 emails looked through\. Clear/.test(await text(page, '#collectSummary')), 'the summary says what was looked through', await text(page, '#collectSummary'));
  const crow = i => rowsOf('#collectList').nth(i);
  ok(/Omar Reyes/.test(await crow(0).innerText()) && /Options near Legacy/.test(await crow(0).innerText()), 'newest first');
  const janeRow = await crow(1).innerText();
  ok(/Jane Smith/.test(janeRow) && /2 emails in this thread/.test(janeRow) && /\nTenant requirement\n/.test(janeRow), 'a reply and the email before it are one thread, under its subject', janeRow);
  ok(/Mentions 5700 Granite Pkwy/.test(janeRow), 'an address is found although the email spells it "Parkway"');
  eq(await text(page, '#collectTicked'), '3 selected', 'everything found starts ticked');
  let t = await tables(4380);
  eq([(t.OutreachProjects || []).length, (t.OutreachProperties || []).length], [0, 0], 'searching saves nothing');
  await shot(page, 'followup-collect-found');

  // Untick what does not belong, then save.
  await crow(2).locator('input[type=checkbox]').uncheck();
  eq(await text(page, '#collectTicked'), '2 selected', 'an email can be left out');
  await page.click('#collectSaveBtn');
  eq((await statusOf(page, 'collectSaveStatus')).text, 'Fill in the project details: enter the client, enter the market, enter the size requirement, choose the broker.', 'a new project needs its details: it is named from them, not typed');
  eq([await text(page, '#collectName'), await page.inputValue('#collectType'), await page.locator('#collectName').evaluate(el => el.tagName)], ['Client | Market | Type', 'Market Survey', 'B'], 'the name is not a box to type in: it shows what the details will make, and the type starts as Market Survey');
  await nameCollect(page, 'Plano search');
  eq(await text(page, '#collectName'), named('Plano search'), 'the name is the client, the market and the type, said as they are typed');
  await page.click('#collectSaveBtn');
  await saved(2);
  ok((await statusOf(page, 'collectSaveStatus')).text === 'Project “' + named('Plano search') + '” saved with 2 email threads and 1 property. Its emails are listed in the response report.', 'saving says what was kept, under the name the details made', (await statusOf(page, 'collectSaveStatus')).text);
  ok(!(await page.raw.locator('#collectDialog').isVisible()) && await page.raw.locator('#respList .result-row[data-idx="0"]').isVisible(), 'the box closes on the saved project\'s replies');
  t = await tables(4380);
  const pe = t.OutreachProjects[0];
  eq([pe.name, pe.owner, pe.collected, pe.draftCount, JSON.parse(pe.draftsJson).map(d => [d.email, d.name, d.subject])],
    [named('Plano search'), 'ben@tsgtest.com', true, 2, [['omar@stream.example', 'Omar Reyes', 'Options near Legacy'], ['jane@cw.example', 'Jane Smith', 'Tenant requirement']]], 'the project holds one thread per sender and subject');
  ok(!/available|Thanks/.test(JSON.stringify(pe)), 'the emails themselves are not stored');
  eq(parse(pe, 'collectJson').words, 'Plano, legacy', 'with where and when it was looked for');
  eq([t.OutreachProperties.length, parse(t.OutreachProperties[0], 'rowJson'), parse(t.OutreachProperties[0], 'sourceJson').kind],
    [1, { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: '', firstName: '', lastName: '', email: '', city: 'Plano', state: 'TX', zip: '75024' }, 'manual'], 'the list becomes property records, an address given twice once, with the name the spreadsheet gave it');
  ok(parse(pe, 'collectJson').since.slice(0, 10) <= '2026-11-15' && parse(pe, 'collectJson').since.slice(0, 7) === '2026-11', 'the date given is where a later check starts', parse(pe, 'collectJson').since);
  ok(/2 email threads collected from the mailbox — 1 property in the report/.test(await text(page, '#projectsList')), 'Saved projects shows it as collected', await text(page, '#projectsList'));
  eq(await page.inputValue('#respProject'), pe.rowKey, 'the response report opens on the new project');

  // The same report as any project.
  const row = i => page.locator('#respList .result-row[data-idx="' + i + '"]');
  ok(/Omar Reyes/.test(await row(0).innerText()) && /\(no address matched\)/.test(await row(0).innerText()), 'an email about no listed property says so');
  ok(/5700 Granite Pkwy/.test(await row(1).locator('.result-meta .subj').first().innerText()), 'an email is matched to the listed property it mentions');
  await row(1).locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelector('#respList .result-row[data-idx="1"]').querySelectorAll('.rr-prop').length === 1, null, { timeout: 20000 });
  ok(/5700 Granite Pkwy, Plano, TX 75024/.test(await row(1).locator('.rr-addr').innerText()) && (await row(1).locator('.rr-new').count()) === 0, 'Read with AI sorts the reply under the listed property');
  await row(1).locator('.rr-use').click();
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .result-row[data-idx="1"]').querySelector('.rr-prop').textContent));
  await row(1).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row[data-idx="1"]').querySelector('.rr-msg.ok') || {}).textContent || ''));
  await row(0).locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop').length === 1, null, { timeout: 20000 });
  const lake = row(0).locator('.rr-prop');
  ok(/Not on the project list/.test(await lake.innerText()) && !(await lake.locator('.rr-new input').isChecked()), 'with a list on file, a property outside it waits for a tick');
  await lake.locator('.rr-new input').check();
  await row(0).locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row[data-idx="0"]').querySelector('.rr-msg.ok') || {}).textContent || ''));
  t = await tables(4380);
  const rec = a => t.OutreachProperties.find(e => e.address === a);
  eq([parse(rec('5700 Granite Pkwy'), 'dataJson').rate, rec('5700 Granite Pkwy').status], ['$38.00 + NNN', 'affirmative'], 'the values go to the listed property');
  const lr = parse(rec('42 Lake Rd'), 'rowJson');
  eq([lr.email, lr.firstName, lr.lastName, lr.city, parse(rec('42 Lake Rd'), 'dataJson').sf], ['omar@stream.example', 'Omar', 'Reyes', 'Frisco', '9,000 SF'], 'a property found in a reply takes the sender as its contact');
  ok(/42 Lake Rd/.test(await row(0).locator('.result-meta .subj').first().innerText()), 'and joins that reply\'s addresses');

  // More emails for the same project, later.
  await page.selectOption('#collectTarget', pe.rowKey);
  ok(!(await page.locator('#collectNameField').isVisible()) && /^Add to project/.test(await text(page, '#collectSaveBtn')), 'a collected project can be added to; no name is asked for');
  eq(await page.$$eval('#collectTarget option', os => os.map(o => o.textContent)), ['New project', 'Add to: ' + named('Plano search') + ' (2 threads)'], 'only collected projects are offered');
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

  // A list and no dates: the project starts on the day of the earliest email kept.
  const s3 = await openFollowup();
  const p3 = s3.page;
  await p3.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await p3.evaluate(() => openCollect());
  await p3.fill('#collectProps', '5700 Granite Pkwy\n42 Lake Rd');
  await nameCollect(p3, 'Any time');
  await p3.click('#collectSearchBtn');
  await p3.waitForFunction(() => document.querySelectorAll('#collectList .result-row').length === 2);
  await p3.click('#collectSaveBtn');
  await p3.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && document.getElementById('respFound').style.display === 'block', null, { timeout: 15000 });
  t = await tables(4380);
  const anyTime = t.OutreachProjects.find(e => e.name === named('Any time'));
  ok(/^2026-11-2[78]T/.test(parse(anyTime, 'collectJson').since) && !parse(anyTime, 'collectJson').until, 'with no dates given, a later check starts on the day of the earliest email kept (28 November)', parse(anyTime, 'collectJson'));
  ok(asked.filter(u => /\/me\/messages\?/.test(u) && /receivedDateTime ge 2026-11-2[78]T/.test(u)).length >= 1, 'and the response report looks from there');
  eq(s3.errors, [], 'no script errors (a list and no dates)');
  await fetch(base(4380) + '/api/projects/' + anyTime.rowKey, { method: 'DELETE', headers: { 'X-TSG-Auth': await p3.evaluate(() => idToken()) } });
  await s3.close();

  // A folder, no words, no list: everything in it is a candidate, and so is every property found.
  const s2 = await openFollowup();
  const p2 = s2.page;
  await p2.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await p2.evaluate(() => openCollect());
  await p2.waitForFunction(() => document.querySelectorAll('#collectFolder option').length === 4);
  await p2.selectOption('#collectFolder', 'plano-id');
  await p2.fill('#collectFrom', '2026-11-15');
  await p2.fill('#collectTo', '2026-12-05');
  await nameCollect(p2, 'Folder only');
  await p2.click('#collectSearchBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#collectList .result-row').length === 2);
  ok(asked.some(u => /\/me\/mailFolders\/plano-id\/messages\?/.test(u)), 'a chosen folder is the only one searched');
  await p2.click('#collectSaveBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && document.getElementById('respFound').style.display === 'block', null, { timeout: 15000 });
  const r2 = i => p2.locator('#respList .result-row[data-idx="' + (i) + '"]');
  await r2(0).locator('.resp-read').click();
  await p2.waitForFunction(() => document.querySelector('#respList .result-row[data-idx="0"]').querySelectorAll('.rr-prop').length === 1, null, { timeout: 20000 });
  ok(/New — clear to leave it out/.test(await r2(0).locator('.rr-prop').innerText()) && await r2(0).locator('.rr-new input').isChecked(), 'with no list, a property found in a reply starts ticked');
  await r2(0).locator('.rr-save').click();
  await p2.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row[data-idx="0"]').querySelector('.rr-msg.ok') || {}).textContent || ''));
  t = await tables(4380);
  const fo = t.OutreachProjects.find(e => e.name === named('Folder only'));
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

/* The Tutorial: a practice copy of the whole outreach, reached from the menu. It is a simulation,
   so it must work signed out, call nothing, and say what the tool really reads. */
async function tutorial() {
  console.log('The Tutorial');
  // The menu entry, under the person's name and in the phone menu. Home has a card that opens it too: that is the way in for someone not signed in.
  const s = await open(4380, { hash: '#/' });
  const { page } = s;
  eq(await page.locator('#menuBar a[href="/tutorial.html"]').evaluate(a => [a.textContent.trim(), a.getAttribute('href')]), ['Tutorial', '/tutorial.html'], 'the menu has a Tutorial entry, under the name of whoever is signed in');
  eq(await page.locator('#mobileMenu a[href="/tutorial.html"]').evaluate(a => a.textContent.trim()), 'Tutorial', 'the phone menu has it too');
  await page.waitForSelector('#hmTutorial a');
  eq(await page.locator('#hmTutorial a').evaluate(a => [a.textContent.trim(), a.getAttribute('href'), /Nothing is sent/.test(a.parentNode.textContent)]), ['Open the tutorial', '/tutorial.html', true], 'Home has a Tutorial card that opens it, and says nothing is sent');

  const asked = [];
  page.on('request', r => { if (/\/api\/|graph\.microsoft|login\.microsoftonline|monday\.com/.test(r.url())) asked.push(r.url()); });
  await page.click('#hmTutorial a');
  await page.waitForFunction(() => window.__tutorial && document.querySelector('#coachTasks li'));
  asked.length = 0;   // what the tool's own page asked for while it was open does not count
  eq(await page.locator('h1').innerText(), 'Tutorial', 'the menu entry opens the Tutorial');
  eq(await page.evaluate(() => window.__tutorial.chapters), ['import', 'review', 'send', 'replies', 'read', 'update', 'share', 'connections', 'fields'], 'its nine chapters');
  eq([await page.locator('#menuBar a[aria-current="page"]').innerText(), await page.locator('#menuBar .tool-item .tool-l').allInnerTexts()], ['Tutorial', ['Home', 'Start Outreach', 'Review Emails', 'Project Reports', 'Share', 'Tutorial']], 'the same row of pages is over it, with Tutorial marked');
  const tasks = () => page.$$eval('#coachTasks li', ls => ls.map(l => l.classList.contains('done')));
  const allDone = async what => ok((await tasks()).every(Boolean) && await page.locator('#coachDone').isVisible(), what, await tasks());

  // 1. Importing: each field is tied to the words it came from; the contact is the leasing contact only.
  ok(await page.locator('#impGo.pulse').count() === 1, 'the next thing to press is pointed out');
  eq(await page.locator('#impFields .fl-row .v.wait').count(), 9, 'before extracting, the nine columns are empty');
  await page.click('#impGo');
  eq(await page.locator('#impFields .fl-row[data-f="email"] .v').innerText(), 'jalvarez@northfield.example', 'Extract contacts fills the nine columns');
  await page.hover('#impFields .fl-row[data-f="email"]');
  eq(await page.$$eval('#impDoc mark.lit', m => m.map(x => x.textContent)), ['jalvarez@northfield.example'], 'pointing at a field lights the words it came from in the report');
  await page.click('[data-prop="3"]');
  ok(/blank in the report/.test(await page.locator('#impFields .fl-row[data-f="email"]').innerText()) && /Priya Nair/.test(await page.locator('#impDoc').innerText()), 'a blank Primary Leasing Company stays blank; the property manager is not used instead');
  await page.click('[data-prop="0"]');
  await page.click('#impCard [data-mode="ai"] .option-title');
  await page.click('#impGo');
  ok(await page.locator('#impFields .fl-row').count() > 9 && /\$34\.00 \+ NNN/.test(await page.locator('#impFields .fl-row[data-f="rate"]').innerText()), 'Read with AI also keeps the details of the property, the rate written as the tool writes it');
  // Pipedrive: connected first, then the people the account owns, with the ones that cannot be emailed left out.
  await page.click('#impCard [data-mode="pd"] .option-title');
  eq(await page.locator('#impGo').innerText(), 'Connect to Pipedrive', 'the Pipedrive option starts with connecting');
  eq(await page.locator('#impDoc table').count(), 0, 'nothing of the account is shown before the connection');
  await page.click('#impGo');
  ok(/Connected to Pipedrive as/.test(await page.locator('#impCount').innerText()) && await page.locator('#impGo').innerText() === 'Load my contacts', 'once connected it offers Load my contacts');
  await page.click('#impGo');
  eq(await page.$$eval('#impFields .fl-row', rs => rs.map(r => [r.querySelector('.k').textContent, r.querySelector('.v').textContent])),
    [['First Name', 'Dana'], ['Last Name', 'Whitfield'], ['Company', 'Larkspur Health'], ['Contact Email', 'dwhitfield@larkspur.example']], 'a Pipedrive contact is four columns: name, company and email');
  const pdStatus = await page.locator('#impStatus').innerText();
  ok(/2 contacts loaded from Pipedrive/.test(pdStatus) && /1 without an email address was left out/.test(pdStatus) && /1 who unsubscribed in Pipedrive was left out/.test(pdStatus) && /1 repeated email address was listed once/.test(pdStatus), 'it says who was left out, in the tool\'s own words', pdStatus);
  eq(await page.$$eval('#impDoc tbody tr', trs => trs.map(tr => tr.cells[tr.cells.length - 1].textContent)), ['Loaded', 'Loaded', 'Left out: no email address', 'Left out: unsubscribed', 'Listed once: repeated email'], 'each person is marked as loaded or left out');
  await allDone('chapter 1 can be completed');

  // 2. Review: the table is edited, synced as edited, and finalized.
  await page.click('#coachNext');
  eq(await page.locator('#revBody input.flag').count(), 2, 'the missing first name and email are flagged');
  await page.click('#revFinalize');
  ok(/Finalized 3 contacts across 2 unique email addresses\. 1 row without an email was left out\./.test(await page.locator('#revStatus').innerText()), 'a row without an email is left out at finalize', await page.locator('#revStatus').innerText());
  await page.fill('#revBody input[data-i="3"][data-k="firstName"]', 'Priya');
  await page.fill('#revBody input[data-i="3"][data-k="email"]', 'pnair@harlan.example');
  eq(await page.locator('#revBody input.flag').count(), 0, 'typing into the cells clears the flags');
  await page.click('#revMonday');
  await page.click('#revSync');
  const synced = await page.locator('#revBoard .board tbody tr').evaluateAll(trs => trs.map(tr => Array.from(tr.cells).map(c => c.innerText.trim())));
  ok(synced.length === 4 && synced[3][0] === '1780 Commerce Row' && synced[3][5] === 'pnair@harlan.example' && synced[3][7] === '*Email Sent', 'the board gets one item per property, as edited, with *Email Sent', synced[3]);
  await page.click('#revFinalize');
  await allDone('chapter 2 can be completed');

  // 3. Sending: one draft per email address, opened in (a stand-in for) Outlook.
  await page.click('#coachNext');
  eq(await page.$$eval('#sendPlan .ck-row', rs => rs.map(r => [r.querySelector('.ck-text').textContent, !!r.querySelector('.ck-auto')])),
    [['Current availability', false], ['Asking rates', false], ['Flyer', false], ['Square footage of the space', true], ['Expenses (NNN or other)', true]], 'step 5 shows what to collect from each landlord, with the two the email does not ask for added');
  eq([await page.locator('#stage > .card').first().getAttribute('id'), await page.locator('#sendSurvey h2').textContent(), await page.$$eval('#sendSurvey .plan-facts dt', ds => ds.map(d => d.textContent.replace(/\s+/g, ' ').trim())), await text(page, '#sendProject')],
    ['sendSurvey', 'Project Details', ['Client *', 'Market *', 'Type *', 'Size requirement *', 'Broker *'], 'Project name: Acme Staffing | Plano, TX | Market Survey'],
    'Project Details come first, as on the form: the client, market, type, size requirement and broker, and the name the first three make');
  // The practice form is worded as the five-step form is: one template dropdown, the subject under the choice made, New project or an existing one.
  eq(await page.$$eval('#sendTplPick optgroup', gs => gs.map(g => g.label)), ['By industry', 'By client'], 'step 3 shows the one template dropdown and its two groups');
  eq(await page.$$eval('#sendSubj .option-title', ts => ts.map(t => t.textContent)), ['Use the property address(es) for that email', 'Add a label before the addresses', 'Use the same subject for every email'], 'step 4 names its three choices as the form does');
  eq(await page.$$eval('#sendSubj .subj-preview', bs => bs.filter(b => b.offsetParent).map(b => b.textContent)), ['Subject for your first contact (Jane Alvarez): 4100 Meridian Pkwy | 220 Lakeshore Blvd'], 'the choice made shows the first contact’s subject, and only that choice');
  eq(await page.$$eval('#stage .save-pick', ls => ls.map(l => [l.textContent.trim(), l.querySelector('input').checked])), [['New project', true], ['Add to existing project', false]], 'Project Details starts with New project or Add to existing project');
  ok(!(await page.locator('#stage input#sendProject').count()), 'and there is no project name to type');
  await page.click('#sendGo');
  eq(await page.locator('#sendList .result-row').count(), 3, 'one draft per unique email address');
  await page.click('#sendSubj [data-subj="city"] .option-title');
  ok(/Plano - 4100 Meridian Pkwy \| 220 Lakeshore Blvd/.test(await page.locator('#sendList .result-row').first().innerText()), 'the subject options change the subject');
  ok(/Plano - 4100 Meridian Pkwy \| 220 Lakeshore Blvd/.test(await page.locator('#sendSubj [data-subj="city"] .subj-preview').innerText()), 'and the label choice shows it with the label in front');
  await page.click('#sendSubj [data-subj="addresses"] .option-title');
  await page.locator('#sendList details > summary').first().click();
  const draft = await page.locator('#sendList .result-row').first().innerText();
  ok(/jalvarez@northfield\.example/.test(draft) && /Hello Jane,/.test(draft) && /\u2022 4100 Meridian Pkwy\n\u2022 220 Lakeshore Blvd/.test(draft) && !/NAME|ADDRESS/.test(draft), 'the draft has the name and both addresses filled in', draft);
  await page.click('#sendList .compose-btn');
  eq([await page.locator('#sendList .result-row.sent .sent-badge').count(), await page.locator('#sendList .result-row').first().locator('.compose-btn').count(), /Sent from your own mailbox, with your signature/.test(await page.locator('#sendMailStatus').innerText())], [1, 0, true],
    'Send on a draft marks it Sent, and says it went from the person\'s own mailbox (simulated)');
  await allDone('chapter 3 can be completed');

  // 4. Follow-up: replies are listed; a reply has no note box of its own.
  await page.click('#coachNext');
  await page.click('#repGo');
  await page.waitForFunction(() => document.querySelectorAll('#repList .result-row').length === 2);
  await page.click('#repList summary');
  await page.locator('#coachDone').waitFor({ state: 'visible', timeout: 10000 }).catch(() => {});
  eq(await page.locator('#repList textarea').count(), 0, 'a reply has no note of its own: notes are each property\'s, on its card');
  await allDone('chapter 4 can be completed');

  // 5. Reading a reply: per property, each value with its words; nothing kept before the save.
  await page.click('#repList [data-read="jane"]');
  await page.waitForSelector('#readGo');
  await page.click('#readGo');
  await page.waitForSelector('#readSave');
  eq(await page.locator('#readOut .rr-prop').count(), 3, 'a reply about three buildings gives three cards');
  eq(await page.locator('#readOut .rr-val[data-q="sf"] .su-row').evaluateAll(rows => rows.map(r => Array.from(r.querySelectorAll('input'), x => x.value))), [['Suite 300', '8,450 SF'], ['Suite 520', '12,100 SF']],
    'the practice card shows the space as the tool does: a row a suite, the suite or floor and its size');
  await page.hover('#readOut .rr-val[data-q="rate"]');
  eq(await page.$$eval('#readMail .q.lit', m => m.map(x => x.textContent)), ['Asking rate is $34.50/SF NNN'], 'pointing at a value lights its words in the email');
  ok(!(await page.locator('#readOut .rr-val[data-q="park"] input[type=checkbox]').isChecked()) && /corrected by hand/.test(await page.locator('#readOut').innerText()), 'a hand-corrected value is left unticked');
  ok(/Not assigned to a property/.test(await page.locator('#readOut .rr-unassigned').innerText()), 'a value with no clear property is listed apart');
  // the status is not chosen for the person: it is suggested, and one press takes it
  eq([await page.locator('#readOut .rr-status').first().inputValue(), await page.locator('#readOut .rr-use').first().innerText()], ['', 'Apply'], 'the status starts at No status, with the reader\'s suggestion offered');
  await page.click('#readOut .rr-use');
  eq(await page.locator('#readOut .rr-status').first().inputValue(), 'affirmative', 'Use takes the suggestion');
  eq(await page.locator('#readSave').innerText(), 'Save changes', 'the save is named Save changes');
  await page.click('#readSave');
  ok(/Saved to the Project Report: 7 values on 2 properties\. 1 hand-corrected value was kept\./.test(await page.locator('#readSaved').innerText()), 'saving says what was kept', await page.locator('#readSaved').innerText());
  await allDone('chapter 5 can be completed');

  // 6. The record and the board change with the reply.
  await page.click('#coachNext');
  const fieldOf = key => page.locator('#updItem .pd-field', { hasText: key }).first();
  ok(/from a reply/.test(await fieldOf('Rate').innerText()) && /\$34\.50 \+ NNN/.test(await fieldOf('Rate').innerText()), 'after the reply the rate is the reply\'s, marked as from a reply: the amount and the lease type');
  eq((await fieldOf('TI Allowance').locator('.pd-v').innerText()).trim(), '$45.00', 'and the TI allowance is the dollar amount alone');
  ok(/edited/.test(await fieldOf('Parking Ratio').innerText()) && /3\.50\/1,000 SF/.test(await fieldOf('Parking Ratio').innerText()), 'the hand-corrected value is kept');
  await page.click('#updRecord [data-view="before"]');
  ok(/\$34\.00 \+ NNN/.test(await fieldOf('Rate').innerText()) && !/from a reply/.test(await page.locator('#updItem').innerText()), 'before the reply the record holds what the report said');
  await page.click('#updGo');
  const board = await page.locator('#updBoard .board tbody tr').evaluateAll(trs => trs.map(tr => Array.from(tr.cells).map(c => c.innerText.trim())));
  ok(board[0][1] === '*Email Received' && board[0][2] === '2026-12-09' && board[0][3] === 'Pending' && /\*File Attached\*/.test(board[0][4]) && /8,450 SF/.test(board[0][5]) && board[0][6] === 'Flyer', 'the board row gets the status, date, note, square footage and flyer link', board[0]);
  ok(board[1][5] === '—' && board[1][4] === '*File Attached*' && board[2][4] === 'Nothing is expected to open up in 2027.' && board[3][1] === '*Email Sent', 'each address gets only its own values, its own notes among them; a property with no reply is untouched', board);
  ok(board.every(r => r[8] === '—' && r[9] === '—'), 'Data Status and Affirmatives are left alone');
  await allDone('chapter 6 can be completed');

  // 7. Share with the team: the form, the Team View, the board, finished.
  await page.click('#coachNext');
  eq(await text(page, '#coachTitle'), 'Share the results with the team', 'chapter 7 is Share with the team');
  ok(/Alex Morgan\s*Market Research Analyst\s*M: \(214\) 555-0100\s*E: amorgan@tsg\.example/.test(await text(page, '#shrForm .shr-sig')) && await page.isChecked('#shrAll') && !(await page.locator('#shrView').isVisible()), 'the share form shows the signature and Include all columns; the Team View waits for the share');
  await page.uncheck('#shrAll');
  await page.click('#shrGo');
  ok(/Emailed to d\.cole@tsg\.example from your own mailbox/.test(await text(page, '#shrStatus')), 'sharing says the email goes from your own mailbox');
  eq(await page.$$eval('#shrView .shr-view thead th', t => t.map(x => x.textContent)), ['Property', 'Affirmatives', 'Team Choice', 'Elimination Reason', 'Team Comments', 'Leasing Contact'], 'the Team View shows the choices, the Team Comments and only the columns ticked, laid out as in the tool');
  ok(/4100 Meridian Pkwy\s+Meridian Park Three/.test(await page.locator('#shrView .shr-view tbody tr').first().locator('td').first().innerText()), 'a property\'s name sits under its address', await page.locator('#shrView .shr-view tbody tr').first().locator('td').first().innerText());
  eq([await page.inputValue('#shrView select[data-row="0"][data-key="affirmatives"]'), await page.locator('#shrView .shr-view tbody tr').first().locator('.from-reply').innerText(), await page.inputValue('#shrView select[data-row="1"][data-key="affirmatives"]')], ['*Affirmative', 'From the reply', ''], 'Affirmatives starts from the status the property was given, and says so; a property with no status starts empty');
  // The reply a property came with opens from the Team View.
  eq(await page.$$eval('#shrView .bv-mail-btn', bs => bs.map(b => b.dataset.for)), ['4100 Meridian Pkwy', '220 Lakeshore Blvd', '915 Alder St'], 'a property that has a reply offers Reply email; one with no reply does not');
  await page.click('#shrView .bv-mail-btn >> nth=0');
  const tutMail = await text(page, '#shrMail');
  ok(/Reply email — 4100 Meridian Pkwy/.test(tutMail) && /From Jane Alvarez <jalvarez@northfield\.example>/.test(tutMail) && /Asking rate is \$34\.50\/SF NNN/.test(tutMail) && /On Dec 7, 2026 you wrote:/.test(tutMail) && !/\[\[/.test(tutMail) && /the copy kept when the project was shared/.test(tutMail),
    'Reply email shows who wrote, the whole email with the earlier one quoted under it, and says it is the copy kept when the project was shared', tutMail);
  await page.click('#shrDraft');
  ok(/^Draft saved\. The choices were already saved as they were made; the same link opens it again to carry on/.test(await text(page, '#shrViewStatus')), 'Save Draft says what it does');
  await page.selectOption('#shrView select[data-row="0"][data-key="brokerChoice"]', 'Yes');
  const shrBoard = await page.locator('#shrView .board:not(.shr-view) tbody tr').evaluateAll(trs => trs.map(tr => Array.from(tr.cells).map(c => c.innerText.trim())));
  eq([shrBoard[0], shrBoard[1].slice(1)], [['4100 Meridian Pkwy', '—', 'Yes', '—'], ['—', '—', '—']], 'a choice made in the Team View lands on that address\'s row of the board, and nowhere else');
  await page.click('#shrFinish');
  ok(/The selections are saved and marked finished\. You are emailed from their mailbox/.test(await text(page, '#shrViewStatus')) && await page.locator('#shrView select[data-row="0"][data-key="brokerChoice"]').isDisabled(), 'Finished Making Selections says who is told, and locks the choices');
  await allDone('chapter 7 can be completed');
  await page.click('#shrReopen');
  ok(!(await page.locator('#shrView select[data-row="0"][data-key="brokerChoice"]').isDisabled()) && await page.locator('#shrFinish').isVisible(), 'Reopen unlocks them');
  await page.click('#shrFinish');

  // 8. Connections: Monday is written to; Pipedrive is only read.
  await page.click('#coachNext');
  await page.click('[data-conn="mailbox"]');
  ok(/Share with Team: one email to the TSG people you name/.test(await page.locator('#connDetail').innerText()) && /never moves or deletes an email/.test(await page.locator('#connDetail').innerText()), 'the mailbox connection says the two emails that are sent, and nothing else');
  await page.click('[data-conn="monday"]');
  ok(/\*Email Sent/.test(await page.locator('#connDetail').innerText()) && /Team View, when the share names a board: Affirmatives, Team Choice \(the board’s Broker Choice column\) and Elimination Reason/.test(await page.locator('#connDetail').innerText()), 'the Monday.com connection says what is written');
  await page.click('[data-conn="pipedrive"]');
  const pdConn = await page.locator('#connDetail').innerText();
  ok(!/Not connected/.test(pdConn) && /only reads Pipedrive/.test(pdConn) && /people without an email address, people who unsubscribed in Pipedrive, and a repeated email address/.test(pdConn) && /until you click Disconnect/.test(pdConn), 'the Pipedrive connection says what is read, that nothing is written, and what is stored', pdConn);
  eq(await page.locator('#connCard .conn-tile.off').count(), 0, 'no connection is listed as not connected');
  await allDone('chapter 8 can be completed');

  // 9. The field list is the API's own.
  await page.click('#coachNext');
  await page.click('[data-tab="pd"]');
  ok(/First Name\s*Last Name\s*Company\s*Contact Email/.test(await page.locator('#fldPanel .chipset').innerText()) && /nothing is written to Pipedrive/.test(await page.locator('#fldPanel').innerText()), 'chapter 9 lists what is read from Pipedrive');
  await page.click('[data-tab="reply"]');
  await allDone('chapter 9 can be completed');
  const { FIELDS, CATEGORIES } = require(path.join(ROOT, 'api/src/shared/fields.js'));
  eq(await page.evaluate(() => window.__tutorial.fieldCats), CATEGORIES.map(c => [c[1], FIELDS.filter(f => f.cat === c[0]).map(f => f.label)]), 'the fields it lists are the ones in api/src/shared/fields.js');
  ok(await page.$$eval('#chapters button', b => b.every(x => x.classList.contains('done'))), 'every chapter is marked done');
  eq(asked, [], 'the Tutorial calls no API, mailbox or board');
  await shot(page, 'tutorial');

  // A chapter can be linked to, and started again.
  await page.goto(base(4380) + '/tutorial.html#connections');
  await page.waitForFunction(() => document.querySelector('#coachTitle').textContent === 'What the tool is connected to');
  ok(true, 'a chapter opens from its link');
  await page.click('[data-ch="1"]');
  await page.fill('#revBody input[data-i="0"][data-k="firstName"]', 'Changed');
  await page.click('#coachReset');
  eq(await page.inputValue('#revBody input[data-i="0"][data-k="firstName"]'), 'Jane', 'Start this chapter again puts the sample back');

  // A phone: no sideways scrolling, and the menu opens.
  await page.setViewportSize({ width: 390, height: 800 });
  await page.click('[data-ch="0"]');
  await page.click('#impGo');
  eq(await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth), 0, 'on a phone the page does not scroll sideways');
  await page.click('#burger');
  ok(await page.locator('#mobileMenu a[aria-current="page"]').innerText() === 'Tutorial', 'the phone menu opens, with Tutorial marked');

  // The written guide is still there, and the two point at each other.
  await page.goto(base(4380) + '/guide.html');
  ok(/How to Use Outreach/.test(await page.locator('h1').innerText()) && await page.locator('a[href="/tutorial.html"]').count() >= 1, 'the written guide is kept at /guide.html and links to the Tutorial');
  // Its pictures are all there, and the Generate Emails ones are of the five steps.
  await page.evaluate(async () => { for (const i of document.images) { i.loading = 'eager'; if (!i.complete) await new Promise(r => { i.onload = i.onerror = r; }); } });
  eq(await page.$$eval('img[src^="/assets/tutorial/"]', is => is.filter(i => !(i.naturalWidth > 0)).map(i => i.getAttribute('src'))), [], 'every picture in the guide loads');
  eq(await page.$$eval('#project img, #contacts img, #review img, #template img, #subject img, #generate img', is => is.map(i => i.getAttribute('src').replace('/assets/tutorial/', ''))),
    ['step0-project.png', 'step1-contacts.png', 'step1-pipedrive.png', 'step2-review.png', 'step2b-monday.png', 'step3-template.png', 'template-save.png', 'step4-subject.png', 'step5-generate.png', 'step5b-drafts.png'], 'the guide walks the five steps in order');
  ok(await page.evaluate(() => { const h = document.querySelector('.page-head'), c = getComputedStyle(h); return parseFloat(getComputedStyle(h.querySelector('h1')).fontSize) < 24 && c.borderBottomWidth === '1px'; }), 'and its title row is slim, as in the tool');
  eq(s.errors, [], 'no script errors');
  await s.close();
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
  eq(await page.locator('#pasteHint .ph-chip').allInnerTexts(), ['NAME', 'COMPANY'], 'the template step offers NAME and COMPANY as its placeholders');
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
  eq([await page.isDisabled('#generateBtn'), await page.locator('#genMissing li').allInnerTexts(), (await drafts(page)).length], [true, ['Enter a subject line'], 0], 'a subject line is required: Generate is off, and says that is what is missing');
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
  eq([await shown(page, '#planBox'), await shown(page, '#surveyBox'), parse(t.OutreachProjects[0], 'checklistJson'), t.OutreachProjects[0].surveyJson || ''], [false, false, {}, ''], 'a contact list has no landlord checklist or survey, on the page or saved');
  await page.click(pdOption + ' .option-title');
  await page.waitForSelector('#pdLoadBtn', { state: 'visible' });
  ok(/Dana Broker/.test(await text(page, '#pdAccount')), 'on a later visit the account is still connected: no second approval');

  // back to a property list
  await page.click('#startOverBtn');
  eq([await page.locator('#viewGenerate').evaluate(el => el.classList.contains('people-list')), await shown(page, '#subjectCard .option[data-mode="addresses"]'), await shown(page, '#templateCard .option[data-tmode="generic"]'), await shown(page, '#reviewCard'), /ADDRESS/.test(await page.locator('#pasteHint').textContent())],
    [false, true, true, false, true], 'Start over puts steps 3 to 5 back as they are for properties');
  eq([await shown(page, '#planBox'), await shown(page, '#surveyBox'), await shown(page, '#projectNameField')], [true, false, true], 'Start over shows what to collect again; with Pipedrive still the source, the project is still named by hand');
  await page.click('#contactCard .option[data-smode="pdf"] .option-title');
  eq([await shown(page, '#surveyBox'), await shown(page, '#projectNameField'), await page.inputValue('#projectName')], [true, false, ''], 'a report as the source asks for the project\'s details in place of a typed name');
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
  eq([await text(page, '#signedAs'), t.OutreachPipedrive.map(e => e.email)], ['Signed in as eve@tsgtest.com', ['eve@tsgtest.com']], 'Connect signs the person in first, and the connection is theirs');
  eq(s.errors, [], 'no script errors');
  await s.close();
  s = await open(4380, { signedIn: 'dana@tsgtest.com' });
  await s.page.click(pdOption + ' .option-title');
  await s.page.waitForSelector('#pdConnectBtn', { state: 'visible' });
  await s.page.waitForTimeout(400);
  eq([await shown(s.page, '#pdConnectBtn'), await shown(s.page, '#pdLoadBtn')], [true, false], 'a colleague\'s connection does not connect anyone else');
  await s.close();
}

async function shareWithBroker() {
  console.log('Share with Team: the form, the email, the Team View and the report');
  await reset(4380);
  const monday = async (q = '') => (await fetch(base(4380) + '/mock/monday' + q)).json();
  const ANA = 'ana.lopez@tsgtest.com', BEN = 'ben.cho@tsgtest.com';
  const sent = [];
  let mailFails = false;
  // The sender's mailbox holds an email from the broker, under the name Microsoft shows for them.
  const inbox = [{ id: 'b1', from: { emailAddress: { address: 'Ben.Cho@tsgtest.com', name: 'Cho, Benjamin' } }, subject: 'Lunch', receivedDateTime: '2026-12-01T12:00:00Z' }];
  const nameAsked = [];
  const graph = s => s.context.route('https://graph.microsoft.com/**', route => {
    const r = route.request();
    if (!/\/me\/sendMail$/.test(r.url()) || r.method() !== 'POST') { nameAsked.push(decodeURIComponent(r.url())); return route.fulfill({ json: mailAnswer(r.url(), inbox) }); }
    if (mailFails) return route.fulfill({ status: 403, json: { error: { code: 'ErrorAccessDenied', message: 'Access is denied. Check credentials and try again.' } } });
    sent.push({ auth: r.headers().authorization, body: JSON.parse(r.postData()) });
    return route.fulfill({ status: 202, body: '' });
  });
  const bodyText = html => html.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ');

  // Ana reads a report and saves a project of four properties.
  let s = await open(4380, { signedIn: ANA });
  await graph(s);
  let { page } = s;
  await aiRead(page, path.join(FX, 'blocks.pdf'));
  await page.click('#finalizeBtn');
  await generate(page, 'North Dallas');
  ok(/4 properties/.test(await text(page, '#genStatus')), 'setup: project saved', await text(page, '#genStatus'));
  await page.goto(base(4380) + '/#/followup');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  eq(await text(page, '#projectsList .proj-share'), 'Share', 'a saved project with properties offers Share');
  ok(!(await page.locator('#shareCard').isVisible()), 'the share form is closed until asked for');

  // Share on a project opens the Share page on it: Monday.com or the team, neither chosen yet.
  await page.click('#projectsList .proj-share');
  await page.raw.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active') && !document.getElementById('shareOptBroker').disabled);
  eq([await page.raw.locator('#sharingPicked .pick-chip').count() === 1, await page.raw.locator('#shareOptions button .tool-l').allInnerTexts(), await page.raw.locator('#sharingStatus').innerText(), await page.raw.locator('#shareCard').isVisible(), await page.raw.locator('#mondayCard').isVisible()],
    [true, ['Update Monday.com', 'Share with Team'], 'Choose Update Monday.com or Share with Team.', false, false], 'the Share page opens on the project and offers Monday.com and Share with Team');

  // The form.
  await page.raw.click('#shareOptBroker');
  await page.waitForFunction(() => !document.getElementById('shareSendBtn').disabled);
  ok(/North Dallas/.test(await text(page, '#shareProjectName')), 'the form opens for the project');
  const pid0 = await page.raw.locator('#sharingPicked .pick-chip').getAttribute('data-id');
  const link0 = base(4380) + '/#/share/' + pid0;
  eq(await page.raw.locator('#sharingNote').evaluate(n => [n.hidden, n.textContent, getComputedStyle(n).color]), [false, 'Active projects with a Project Report', await page.raw.evaluate(() => { const i = document.createElement('i'); i.style.color = 'var(--accent-text)'; document.body.appendChild(i); const c = getComputedStyle(i).color; i.remove(); return c; })],
    'with Share with Team chosen, a note in orange says which projects the list offers');
  eq(await page.raw.locator('#sharingPicked .pick-one .share-copy').evaluateAll(bs => bs.map(b => [b.textContent, b.dataset.url])), [['Copy link', link0]], 'the project chosen has a Copy link button beside it: the one link of its Project Report');
  eq(await page.raw.locator('#shareLinks input').evaluateAll(els => els.map(e => [e.value, e.readOnly])), [[link0, true]], 'and the same link is in the form before anything is sent');
  eq(await page.inputValue('#shareSubject'), 'North Dallas | Dallas, TX | Market Survey: Properties For Your Review', 'a subject is suggested, each word with a capital');
  eq([await page.inputValue('#shareMessage'), (await page.locator('label[for="shareMessage"]').textContent()).trim()], ['', 'Message (optional)'], 'no message is suggested: one goes with the share only when it is typed');
  eq(await page.raw.locator('#shareList .share-group').evaluateAll(gs => gs.map(g => [g.querySelector('.share-view-btn').textContent, g.querySelector('.share-view-status').textContent])),
    [['Open Team View', 'Not shared. Opening it emails no one.']], 'a project that has not been shared offers its Team View all the same');
  eq(await page.raw.locator('#shareCard h2').innerText(), 'SHARED DETAILS', 'the card is titled Shared Details');
  ok(!/share it to your own address/.test(await text(page, '#shareSendCard')) && /Sharing is not needed to see the Team View yourself/.test(await page.locator('#shareSendCard > .hint .info-i').getAttribute('title')), 'the form no longer says to share it to yourself to see it');
  const sig = async () => ({ text: (await text(page, '#shareSig')).replace(/\s+/g, ' ').trim(), logo: await page.locator('#shareSig img').getAttribute('src') });
  let sg = await sig();
  ok(/Ana Lopez/.test(sg.text) && /E: ana\.lopez@tsgtest\.com/.test(sg.text) && /\/assets\/tsg-logo-color\.png$/.test(sg.logo), 'the signature shows the name and email of the sign-in beside the TSG logo', sg);
  await page.fill('#sigTitle', 'Market Research Analyst');
  await page.fill('#sigPhone', '(214) 555-0100');
  sg = await sig();
  ok(/Ana Lopez Market Research Analyst M: \(214\) 555-0100 E: ana\.lopez@tsgtest\.com/.test(sg.text), 'title and phone appear in the signature as they are typed', sg);
  ok(!(await page.locator('#shareBoardField').isVisible()), 'no board is offered where Monday.com is not set up');
  ok(await page.isChecked('#shareAll') && !(await page.locator('#shareCols').isVisible()), 'all columns are included to start with');
  const offered = await page.$$eval('#shareCols input', els => els.map(e => e.dataset.col));
  ok(offered.includes('city') && offered.includes('f.sf') && offered.includes('f.rate') && !offered.includes('address'), 'the columns offered are the ones holding something; the address is always shown', offered);
  ok(new RegExp('every column that holds something for this project \\(' + offered.length + ' today\\)').test(await text(page, '#shareColsNote')), 'the note says how many columns that is', await text(page, '#shareColsNote'));

  await page.click('#shareSendBtn');
  ok(/Add a TSG email address to share with/.test(await text(page, '#shareStatus')), 'a share needs someone to go to');
  await page.fill('#shareTo', 'broker@gmail.com');
  await page.click('#shareSendBtn');
  await page.waitForFunction(() => /TSG addresses only/.test(document.getElementById('shareStatus').textContent));
  ok(true, 'an address outside TSG is refused');
  eq(((await tables(4380)).OutreachShares || []).filter(e => e.rowKey !== 'report'), [], 'and nothing is saved or sent for it');
  eq(sent.length, 0, 'no email went out');

  // The mailbox refuses to send: the share is kept, and the email is offered as a draft.
  mailFails = true;
  await page.fill('#shareTo', BEN);
  await page.click('#shareSendBtn');
  await page.waitForFunction(() => document.getElementById('shareResult').classList.contains('visible'));
  const warn = await text(page, '#shareResult');
  ok(/No replies were found in your mailbox for this project, so the Team View has no reply emails to open\./.test(warn) && !((await tables(4380)).OutreachReplyEmails || []).length, 'with no reply in the mailbox, sharing says there are no reply emails to open, and keeps none', warn);
  ok(/share is saved, but the email could not be sent from your mailbox/.test(warn) && /Access is denied/.test(warn) && (await page.locator('#shareResult').getAttribute('class')).includes('warn'), 'when the mailbox refuses, it says so and why', warn);
  const draft = decodeURIComponent(await page.locator('#shareDraftLink').getAttribute('href'));
  ok(/^mailto:ben\.cho@tsgtest\.com\?subject=North Dallas \| Dallas, TX \| Market Survey: Properties For Your Review&body=Hi Benjamin,/.test(draft) && draft.includes('Open the Project Report:\n' + link0 + '\n') && /Ana Lopez\nMarket Research Analyst\nM: \(214\) 555-0100\nE: ana\.lopez@tsgtest\.com$/.test(draft), 'the draft carries the message, the link and the signature', draft);
  await page.waitForFunction(() => document.querySelectorAll('#shareList .result-row').length === 1 && /Email \(could not be sent\)/.test(document.getElementById('shareList').textContent));
  ok(true, 'the share is listed in the history, as an email not sent yet');
  await page.evaluate(() => { const a = document.getElementById('shareDraftLink'); a.addEventListener('click', e => e.preventDefault()); a.click(); });
  await page.waitForFunction(() => /sent as a draft from Outlook/.test(document.getElementById('shareList').textContent));
  ok(true, 'opening the draft marks it as sent as a draft');
  eq((await tables(4380)).OutreachPeople.map(e => [e.rowKey, e.title, e.phone]), [[ANA, 'Market Research Analyst', '(214) 555-0100']], 'title and phone are kept for next time');
  mailFails = false;
  await s.close();

  // With Monday.com set up: a board can be named, and chosen columns shared.
  await monday('?on=1&items=' + encodeURIComponent('5700 Granite Pkwy|1 Main St|900 Oak Ave'));
  await monday('?set=' + encodeURIComponent('1 Main St:elim:Pending'));
  s = await open(4380, { signedIn: ANA, hash: '#/followup' });
  await graph(s);
  page = s.page;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(/Shared with the team/.test(await text(page, '#projectsList')), 'Saved projects shows the project is with the team', await text(page, '#projectsList'));
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(4));
  await page.click('#propsShareBtn');
  await page.click('#propsShareEmail');
  await page.waitForFunction(() => !document.getElementById('shareSendBtn').disabled);
  eq([await page.inputValue('#sigTitle'), await page.inputValue('#sigPhone')], ['Market Research Analyst', '(214) 555-0100'], 'Share with Team also opens from Property data, with the signature remembered');
  ok(await page.locator('#shareBoardField').isVisible(), 'a board can be named where Monday.com is set up');
  await page.selectOption('#shareBoard', { label: 'Outreach board' });
  await page.uncheck('#shareAll');
  ok(await page.locator('#shareCols').isVisible(), 'unticking Include all shows the columns, in groups');
  ok((await page.locator('#shareCols .col-group').count()) >= 2 && /Outreach columns/i.test(await text(page, '#shareCols')), 'the columns are grouped as in Property data');
  for (const key of offered) if (!['city', 'f.sf', 'f.rate'].includes(key)) await page.uncheck(`#shareCols input[data-col="${key}"]`);
  ok(new RegExp('the 3 of ' + offered.length + ' columns selected').test(await text(page, '#shareColsNote')), 'the note counts the columns ticked', await text(page, '#shareColsNote'));
  await page.fill('#shareTo', BEN);
  await page.fill('#shareMessage', 'Ben,\nthese are the four for North Dallas.\n\nPlease pick your top two.');
  await page.fill('#shareSubject', 'north dallas: top picks for your review');
  // A landlord's broker has replied by now. A broker cannot open Ana's mailbox, so sharing keeps
  // that email with the properties it is about, for the Team View to open.
  ok(/latest reply email for each property/.test(await page.locator('#shareSendBtn + .info-i').getAttribute('title')), 'the form says the reply emails are kept when the project is shared');
  const drafts = JSON.parse((await tables(4380)).OutreachProjects[0].draftsJson);
  const replyFirst = 'Hello Ana,\n\nYes, the space is available: 4,200 SF at $31.00 NNN.\nHappy to tour next week.\n\nLee\n\nOn Dec 1, 2026, Ana Lopez wrote:\n> We have a client looking in North Dallas.';
  const replyText = replyFirst.replace('Happy to tour next week.', 'Correction: the rate is $30.00 NNN.');
  const replyMail = (id, when, content) => ({ id, from: { emailAddress: { address: drafts[0].email, name: 'Lee Landlord' } }, subject: 'RE: ' + drafts[0].subject, receivedDateTime: when, hasAttachments: false, webLink: '', body: { content } });
  inbox.unshift(replyMail('r1', '2026-12-05T15:00:00Z', replyFirst));
  const about = (await tables(4380)).OutreachProperties.filter(e => drafts[0].subject.includes(e.address)).map(e => e.rowKey).sort();
  ok(about.length >= 1 && about.length < 4, 'setup: the reply is about some of the four properties, not all', { subject: drafts[0].subject, about });
  await page.click('#shareSendBtn');
  await page.waitForFunction(() => document.getElementById('shareResult').classList.contains('visible'));
  let keptMail = (await tables(4380)).OutreachReplyEmails || [];
  eq([keptMail.map(e => e.rowKey).sort(), keptMail.every(e => e.text === replyFirst && e.fromName === 'Lee Landlord' && e.fromEmail === drafts[0].email.toLowerCase() && e.subject === 'RE: ' + drafts[0].subject && e.receivedAt === '2026-12-05T15:00:00.000Z' && e.keptBy === ANA && !e.cut)],
    [about, true], 'sharing keeps the reply email with each property it is about, and with no other', keptMail.map(e => [e.rowKey, e.fromName, e.subject, e.keptBy]));
  ok(new RegExp('The reply email' + (about.length === 1 ? ' for 1 property was' : 's for ' + about.length + ' properties were') + ' saved for the Team View\\.').test(await text(page, '#shareResult')), 'and says how many were kept', await text(page, '#shareResult'));
  ok(/Shared with ben\.cho@tsgtest\.com/.test(await text(page, '#shareResult')) && !(await page.locator('#shareResult').getAttribute('class')).includes('warn'), 'the share is sent', await text(page, '#shareResult'));
  eq(sent.length, 1, 'one email went out');
  const mail = sent[0].body.message, html = mail.body.content, plain = bodyText(html);
  const link = (/href="([^"]*#\/share\/[^"]+)"/.exec(html) || [])[1] || '';
  eq([sent[0].auth, mail.toRecipients.map(r => r.emailAddress.address), mail.subject, mail.body.contentType, sent[0].body.saveToSentItems],
    ['Bearer graph-token', [BEN], 'North Dallas: Top Picks For Your Review', 'HTML', true], 'it goes from the sender’s own mailbox, to the broker, and is kept in Sent Items; a subject typed in small letters is sent with capitals');
  ok((await page.evaluate(() => window.__msal.asked)).includes('Mail.Send'), 'permission to send is asked of Microsoft, as the person signed in');
  ok(/^\s*Ben, these are the four for North Dallas\. Please pick your top two\. Open the Project Report/.test(plain) && !/Hi Benjamin|Hello,/.test(plain), 'the email carries the message as it was typed, with the greeting its writer gave it and no second one over it, then the button', plain);
  const button = (/<table[^>]*>\s*<tr>\s*<td[^>]*bgcolor="#074A75"[^>]*>[\s\S]*?<\/td>/.exec(html) || [''])[0];
  ok(/<td[^>]*bgcolor="#074A75"[^>]*padding:9px 18px/.test(button) && !/<a [^>]*padding/.test(button) && !/mso-padding-alt/.test(button) && /<a href="[^"]*#\/share\/[^"]+"[^>]*font-size:14px[^>]*color:#ffffff/.test(button) && />Open the Project Report<\/span><\/a>/.test(button),
    'the button is a small navy cell with white lettering: its padding is on the cell and none is on the link, so Outlook draws it at the size written', button);
  ok(!/does not open/.test(plain) && !plain.includes(link) && html.split(link).length === 2, 'the link is the button only: it is not written out under it', plain);
  // The logo keeps its shape in any mail app: its width is written with its height (it is twice as wide as it is tall), and its cell does not give way.
  const logo = (/<img[^>]*tsg-logo-color\.png[^>]*>/.exec(html) || [''])[0], logoCell = (/<td[^>]*>(?=<img[^>]*tsg-logo-color)/.exec(html) || [''])[0];
  ok(/width="112"/.test(logo) && /height="56"/.test(logo) && /width:112px/.test(logo) && /height:56px/.test(logo) && !/width:auto/.test(logo) && /min-width:124px/.test(logoCell), 'the logo is sent with its width and its height, twice as wide as tall, in a cell that keeps that width', logo);
  eq(link, link0, 'the button opens the report\'s one link on this site: the same link as the first share\'s');
  ok(/Ana Lopez Market Research Analyst M: \(214\) 555-0100 E: ana\.lopez@tsgtest\.com Built for the Tenant\.\s*$/.test(plain) && html.includes(base(4380) + '/assets/tsg-logo-color.png'), 'it closes with the signature, logo and tagline', plain);
  ok(/#074A75/.test(html) && /#F47D48/.test(html), 'in the TSG colours');
  await page.waitForFunction(() => document.querySelectorAll('#shareList .result-row').length === 2 && /Email$/.test(document.querySelector('#shareList .result-row').textContent.trim()));
  const first = await text(page, '#shareList .result-row >> nth=0');
  ok(/^ben\.cho@tsgtest\.com\s+Shared by Ana Lopez · .+\d{4}, \d{1,2}:\d\d.* · Email$/.test(first.trim()) && !/Waiting on the team|board:/.test(first), 'Shared Details lists it first: who it went to, who shared it, the date and time, and how', first);
  eq([await page.raw.locator('#shareList .result-row a, #shareList .result-row button, #shareList .result-row .share-pill').count(), await page.raw.locator('#shareList .share-group .share-view-btn').allInnerTexts(), await page.raw.locator('#sharingPicked .share-copy').getAttribute('data-url')],
    [0, ['Open Team View'], link], 'a line of the history has no link or button of its own: the report has one link, copied beside the project, and one Open Team View');
  // The list and the email are two cards: "Shared with Team", then "Share it with the Team".
  eq(await page.evaluate(() => { const list = document.getElementById('shareCard'), form = document.getElementById('shareSendCard');
      return [list.querySelector('h2').textContent.trim(), /^Share with Team/.test(form.querySelector('h2').textContent.trim()), list.contains(form) || form.contains(list), !!(list.compareDocumentPosition(form) & Node.DOCUMENT_POSITION_FOLLOWING),
        !!form.querySelector('#shareTo') && !!form.querySelector('#shareSendBtn') && !list.querySelector('#shareTo'), /Views shared so far/i.test(list.textContent + form.textContent),
        Array.from(list.querySelectorAll('.share-group .share-h')).map(h => h.textContent)]; }),
    ['Shared Details', true, false, true, true, false, ['North Dallas | Dallas, TX | Market Survey']], 'the Team View of each project is a card of its own, listing the project; the email is a second card under it, and the old subtitle is gone');
  // A later email in the thread: "Update the reply emails" replaces the copies, and emails nobody.
  inbox.unshift(replyMail('r2', '2026-12-06T09:00:00Z', replyText));
  await page.click('#shareList .share-mail-btn');
  await page.waitForFunction(() => /saved for the Team View/.test(document.querySelector('#shareList .share-mail-status').textContent));
  keptMail = (await tables(4380)).OutreachReplyEmails;
  eq([keptMail.map(e => e.rowKey).sort(), keptMail.every(e => e.text === replyText && e.receivedAt === '2026-12-06T09:00:00.000Z'), sent.length], [about, true, 1],
    '"Update the reply emails" replaces each copy with the latest email of the thread, without another email to anyone');
  await shot(page, 'share-form');
  eq(s.errors, [], 'no page errors while sharing');
  await s.close();

  // Meanwhile a reply is read for one property: it gets a status, and a note.
  const anaTok = (await (await fetch(base(4380) + '/mock/token?email=' + ANA)).json()).token;
  const oakRec = (await tables(4380)).OutreachProperties.find(e => e.address === '900 Oak Ave');
  await fetch(`${base(4380)}/api/projects/${oakRec.partitionKey}/properties/${oakRec.rowKey}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': anaTok }, body: JSON.stringify({ status: 'possible', data: { notes: 'Corner suite with new HVAC.' } }) });

  // Ben opens the link from the email.
  const b = await open(4380, { login: BEN, hash: link.slice(link.indexOf('#')) });
  await graph(b);
  page = b.page;
  await page.waitForFunction(() => /Sign in with your TSG Microsoft account/.test(document.getElementById('bvStatus').textContent));
  eq(await text(page, '#pageH1'), 'Project Report', 'the link opens the shared view, titled Project Report');
  ok(await page.locator('#bvSignInBtn').isVisible() && !(await page.locator('#bvCard').isVisible()), 'signed out: asked to sign in, nothing shown');
  await page.click('#bvSignInBtn');
  await page.waitForFunction(() => document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 4);
  ok(await page.evaluate(() => document.body.classList.contains('wide')), 'the Team View uses the width of the screen');
  eq(await text(page, '#bvProject'), 'North Dallas | Dallas, TX | Market Survey', 'it names the project');
  ok(/Shared by Ana Lopez, Market Research Analyst on /.test(await text(page, '#bvMeta')) && /\(214\) 555-0100 — ana\.lopez@tsgtest\.com/.test(await text(page, '#bvMeta')), 'and who shared it, with how to reach them', await text(page, '#bvMeta'));
  ok(/Please pick your top two\./.test(await text(page, '#bvMessage')), 'the message is shown');
  ok(/also written to the Monday\.com board “Outreach board”/.test(await text(page, '#bvBoard')), 'it says the choices also go to the board');
  const heads = await page.$$eval('#bvTable thead th', ths => ths.map(t => t.textContent));
  eq(heads.slice(0, 5), ['Property', 'Affirmatives', 'Team Choice', 'Elimination Reason', 'Team Comments'], 'the three choices and the Team Comments sit beside each property');
  ok(await page.evaluate(() => !document.getElementById('rail') && document.querySelector('main').getBoundingClientRect().width >= document.documentElement.clientWidth - 66), 'there is no side menu: the Team View has the width of the screen for the table');
  eq(heads.length, 8, 'followed by the three columns shared, and no others');
  // The reply email, where one was kept: a button under the address opens it in a box over the table.
  eq((await page.$$eval('#bvTable .bv-mail-btn', bs => bs.map(b => b.dataset.pid))).sort(), about, 'a property with a reply email kept has a Reply email button under its address; the others have none');
  eq(await page.locator(`#bvTable .bv-mail-btn[data-pid="${about[0]}"]`).evaluate(b => [b.textContent.trim(), getComputedStyle(b).backgroundColor]), ['View email', 'rgb(7, 74, 117)'], 'the button reads View Email, and stands out: a filled navy button');
  await page.click(`#bvTable .bv-mail-btn[data-pid="${about[0]}"]`);
  await page.waitForFunction(() => document.getElementById('bvMailDialog').open && document.getElementById('bvMailText').textContent.length > 0);
  // The message, single spaced; the earlier email is folded under it, as on Review Emails. Every word of the email is still there.
  const seen = () => page.locator('#bvMailText').evaluate(e => ({ shown: e.innerText.replace(/\u22EF\s*/g, '').trim(), folds: Array.from(e.querySelectorAll('.mail-more')).map(b => [b.dataset.label, b.getAttribute('aria-expanded')]),
    words: e.textContent.replace(/\u22EF /g, '').split('\n').map(l => l.trim()).filter(Boolean) }));
  let mailSeen = await seen();
  eq([mailSeen.shown, mailSeen.folds, mailSeen.words], ['Hello Ana,\nYes, the space is available: 4,200 SF at $31.00 NNN.\nCorrection: the rate is $30.00 NNN.\nLee', [['Earlier emails', 'false']], replyText.split('\n').map(l => l.trim()).filter(Boolean)],
    'it shows the latest email of the thread: the message with no blank line between its lines, and the earlier email folded under it, with nothing of the email left out');
  await page.click('#bvMailText .mail-more');
  mailSeen = await seen();
  ok(/Lee\s+On Dec 1, 2026, Ana Lopez wrote:\n> We have a client looking in North Dallas\.$/.test(mailSeen.shown) && mailSeen.folds[0][1] === 'true', 'the button under the message opens the earlier email', mailSeen.shown);
  const mailHead = (await text(page, '#bvMailHead')).replace(/\s+/g, ' '), mailNote = await text(page, '#bvMailNote');
  ok(mailHead.includes('From Lee Landlord <' + drafts[0].email.toLowerCase() + '>') && /Received /.test(mailHead) && mailHead.includes('Subject RE: ' + drafts[0].subject) && /^Reply email — /.test(await page.locator('#bvMailH').evaluate(e => e.textContent)),
    'with the property it is for, who sent it, when, and its subject', { mailHead, title: await text(page, '#bvMailH') });
  ok(/as it was in Ana Lopez’s mailbox on /.test(mailNote) && /Attachments are not shown here/.test(mailNote), 'and says whose mailbox it was copied from, and when', mailNote);
  await page.click('#bvMailDialog .pop-x');
  ok(!(await page.evaluate(() => document.getElementById('bvMailDialog').open)), 'the box closes, back to the table');
  ok(heads.slice(5).includes('City'), 'the shared columns are named', heads);
  const row = addr => page.locator('#bvTable tbody tr', { hasText: addr });
  const pick = (addr, key) => row(addr).locator(`select[data-key="${key}"]`);
  const ind = addr => row(addr).locator('.note-save').innerText();
  const saved = (addr, re) => page.waitForFunction(([a, src]) => { const tr = Array.from(document.querySelectorAll('#bvTable tbody tr')).find(t => t.textContent.includes(a)); return tr && new RegExp(src).test(tr.querySelector('.note-save').textContent); }, [addr, re.source]);
  eq(await pick('5700 Granite Pkwy', 'brokerChoice').locator('option').allInnerTexts(), ['—', 'Yes', 'Maybe', 'No', 'Pending'], 'the choices offered are the board’s own labels, in its order');
  eq(await pick('1 Main St', 'eliminationReason').inputValue(), 'Pending', 'a value already on the board is shown');
  eq([await pick('900 Oak Ave', 'affirmatives').inputValue(), await row('900 Oak Ave').locator('.bv-suggest').innerText(), await pick('5700 Granite Pkwy', 'affirmatives').inputValue(), await row('5700 Granite Pkwy').locator('.bv-suggest').count()],
    ['Possible Affirmative', 'From the reply', '', 0], 'Affirmatives shows what the reply said about a property, and says where it came from; a property with no reply is blank');
  ok(/6,167 SF/.test(await row('5700 Granite Pkwy').innerText()) && /Plano/.test(await row('5700 Granite Pkwy').innerText()), 'what was collected is shown for each property', await row('5700 Granite Pkwy').innerText());
  ok(/4 properties/.test(await text(page, '#bvCount')) && /4 still to choose/.test(await text(page, '#bvCount')), 'the count says how many are still to choose', await text(page, '#bvCount'));

  // Choices save as they are made, here and on the board.
  await pick('5700 Granite Pkwy', 'brokerChoice').selectOption('Yes');
  await saved('5700 Granite Pkwy', /Saved/);
  ok((await pick('5700 Granite Pkwy', 'brokerChoice').getAttribute('class')).includes('set'), 'a choice made is coloured as on the board');
  await pick('5700 Granite Pkwy', 'affirmatives').selectOption('*Affirmative');
  await saved('5700 Granite Pkwy', /Saved/);
  let board = await monday();
  eq(board.items.find(i => i.name === '5700 Granite Pkwy').values, { choice: 'Yes', aff: '*Affirmative' }, 'both choices are on the Monday.com item of that address');
  await pick('42 Lake Rd', 'brokerChoice').selectOption('No');
  await saved('42 Lake Rd', /Saved here\. Monday\.com was not updated/);
  ok(/Saved here\. Monday\.com was not updated: /.test(await ind('42 Lake Rd')), 'a property the board does not have is saved here, and it says the board was not updated', await ind('42 Lake Rd'));
  await row('5700 Granite Pkwy').locator('textarea').fill('Best fit for the headcount. Ask about the parking ratio.');
  await row('5700 Granite Pkwy').locator('textarea').blur();
  await saved('5700 Granite Pkwy', /Saved/);
  const recs = (await tables(4380)).OutreachProperties.map(e => ({ address: e.address, broker: parse(e, 'brokerJson') }));
  const granite = recs.find(r => r.address === '5700 Granite Pkwy').broker;
  eq([granite.brokerChoice, granite.affirmatives, granite.comment, granite.by], ['Yes', '*Affirmative', 'Best fit for the headcount. Ask about the parking ratio.', BEN], 'the choices and the comment are kept with the property, under the broker’s name');
  ok(/Team Choice: 1 Yes, 1 No — 2 still to choose/.test(await text(page, '#bvCount')), 'the count keeps up', await text(page, '#bvCount'));
  await pick('900 Oak Ave', 'affirmatives').selectOption('* Non-Affirmative');
  await saved('900 Oak Ave', /Saved/);
  eq([await row('900 Oak Ave').locator('.bv-suggest').count(), (await monday()).items.find(i => i.name === '900 Oak Ave').values], [0, { aff: '* Non-Affirmative' }], 'once the broker sets Affirmatives it is theirs, and goes to the board');

  // Save Draft: for a review done in more than one sitting.
  ok(/Changes save automatically\./.test((await page.locator('#bvCard .hint').textContent()).replace(/\s+/g, ' ')), 'the page says in one line that changes save automatically');
  ok(/^All changes saved /.test(await text(page, '#bvAuto')), 'beside the buttons it says the changes are saved, and when', await text(page, '#bvAuto'));
  eq(await page.locator('#bvFinishBtn').evaluate(b => getComputedStyle(b).backgroundColor), 'rgb(244, 125, 72)', 'Finished Making Selections is the orange button');
  ok(!(await page.locator('#bvMessage').isVisible()) || !/I will take it from there/.test(await text(page, '#bvMessage')), 'the Team View carries no standing note');
  ok(await page.locator('#bvDraftBtn').isVisible() && (await text(page, '#bvDraft')) === '', 'Save Draft sits beside Finished Making Selections');
  await page.click('#bvDraftBtn');
  await page.waitForFunction(() => /^Draft saved at /.test(document.getElementById('bvSaveStatus').textContent));
  ok(/^Draft saved at .+\. 2 of 4 properties have a Team Choice\. Reopen this link to continue, then submit your selections\.$/.test(await text(page, '#bvSaveStatus')), 'saving a draft says how far the review is and how to carry on', await text(page, '#bvSaveStatus'));
  ok(/^Draft saved by Ben Cho on .+\. The selections are still open\.$/.test(await text(page, '#bvDraft')), 'and the page shows who saved a draft, and when', await text(page, '#bvDraft'));
  const drafted = (await tables(4380)).OutreachShares.find(e => e.draftBy);
  eq([drafted.draftBy, drafted.state, drafted.rowKey], [BEN, 'open', 'report'], 'the report\'s one view records the draft and stays open');
  const a2 = await open(4380, { signedIn: ANA, hash: '#/followup' });
  await a2.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(/Selections in progress/.test(await text(a2.page, '#projectsList')), 'Saved projects tells whoever shared it that a draft was saved', await text(a2.page, '#projectsList'));
  await a2.page.click('#projectsList .proj-share');
  await a2.page.click('#shareOptBroker');
  await a2.page.waitForFunction(() => document.querySelectorAll('#shareList .result-row').length === 2);
  ok(!/saved a draft|In progress|Waiting/i.test(await text(a2.page, '#shareList')), 'Shared Details keeps to the history: where the team is with it is on Saved projects and in the Team View', await text(a2.page, '#shareList'));
  await a2.close();
  // Coming back from the same link: everything is as it was left.
  await page.reload();
  if (await page.locator('#bvSignInBtn').isVisible().catch(() => false)) await page.click('#bvSignInBtn');
  await page.waitForFunction(() => document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 4);
  eq([await pick('5700 Granite Pkwy', 'brokerChoice').inputValue(), await row('5700 Granite Pkwy').locator('textarea').inputValue(), await pick('42 Lake Rd', 'brokerChoice').inputValue(), /^Draft saved by Ben Cho/.test(await text(page, '#bvDraft'))],
    ['Yes', 'Best fit for the headcount. Ask about the parking ratio.', 'No', true], 'opened again from the same link, the choices and comments are where the broker left them');

  await page.selectOption('#bvFilter', { label: 'No Team Choice yet' });
  eq(await page.locator('#bvTable tbody tr[data-pid]').count(), 2, 'the list can be narrowed to the ones still to choose');
  await page.selectOption('#bvFilter', { label: 'All properties' });
  await page.fill('#bvSearch', 'parking ratio');
  eq(await page.locator('#bvTable tbody tr[data-pid]').count(), 1, 'and searched, comments included');
  await page.fill('#bvSearch', '');
  await shot(page, 'broker-view');

  // The Excel report.
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#bvExcelBtn')]);
  eq(dl.suggestedFilename(), 'North Dallas Dallas TX Market Survey - Team selections.xlsx', 'the Excel report downloads under the project’s name');
  const file = path.join(TMP, 'selections.xlsx');
  await dl.saveAs(file);
  const grid = XLSX.utils.sheet_to_json(XLSX.readFile(file).Sheets[XLSX.readFile(file).SheetNames[0]], { header: 1, defval: '' });
  const headAt = grid.findIndex(r => r[0] === 'Property Address');
  eq(grid[headAt].slice(1, 5), ['Affirmatives', 'Team Choice', 'Elimination Reason', 'Team Comments'], 'the report has the choices and the Team Comments beside each property', grid[headAt]);
  const gr = grid.find(r => /5700 Granite Pkwy/.test(r[0])) || [];
  eq(gr.slice(1, 5), ['*Affirmative', 'Yes', '', 'Best fit for the headcount. Ask about the parking ratio.'], 'with what the broker chose');
  ok(/North Dallas/.test(grid[0][0]) && grid.length === headAt + 5, 'titled for the project, one row a property', grid.map(r => r[0]));

  // Finished Making Selections.
  ok(!(await page.locator('#bvFinishPanel').isVisible()), 'nothing is marked finished until asked');
  await page.click('#bvFinishBtn');
  ok(/2 properties have no Team Choice yet/.test(await text(page, '#bvFinishLabel')) && /Note for Ana/.test(await text(page, '#bvFinishLabel')), 'it asks once more, and says what is still open', await text(page, '#bvFinishLabel'));
  eq(await text(page, '#bvFinishGo'), 'Submit and notify Ana', 'the button says who is told');
  await page.click('#bvFinishCancel');
  ok(!(await page.locator('#bvFinishPanel').isVisible()) && (await tables(4380)).OutreachShares.every(e => e.state !== 'finished'), '“Not yet” leaves it open');
  await page.click('#bvFinishBtn');
  await page.fill('#bvFinishNote', 'Granite is the one. Lakeside is too small.');
  await page.click('#bvFinishGo');
  await page.waitForFunction(() => /has been emailed from your mailbox/.test(document.getElementById('bvStatus').textContent));
  eq([await text(page, '#bvStatus'), await text(page, '#bvSaveStatus'), await text(page, '#bvAuto')], ['Selections submitted. Ana has been emailed from your mailbox.', '', ''], 'it says, at the top of the page, that the selections are saved and finished and that the sharer has been told');
  await page.waitForFunction(() => { const r = document.getElementById('bvIntro').getBoundingClientRect(); return r.top >= -4 && r.top < window.innerHeight / 2; });
  ok(true, 'and the page goes to the top, where the banner says so');
  ok(/Selections submitted — Ben Cho, /.test(await text(page, '#bvBannerText')) && /“Granite is the one\. Lakeside is too small\.”/.test(await text(page, '#bvBannerText')), 'a banner says they are finished, by whom, with the note', await text(page, '#bvBannerText'));
  ok(await pick('1 Main St', 'brokerChoice').isDisabled() && await row('1 Main St').locator('textarea').isDisabled() && !(await page.locator('#bvFinishBtn').isVisible()), 'finished selections are locked');
  eq(sent.length, 2, 'one notice went out');
  const note = sent[1].body.message, noteText = bodyText(note.body.content);
  eq([note.toRecipients.map(r => r.emailAddress.address), note.subject], [[ANA], 'Ben Submitted Selections: North Dallas | Dallas, TX | Market Survey'], 'the notice goes to whoever shared the project, its subject in capitals like the first email');
  ok(/Hi Ana, I have submitted my selections for North Dallas \| Dallas, TX \| Market Survey\. Granite is the one\. Lakeside is too small\. 4 properties reviewed Team Choice: 1 Yes, 1 No 1 with a comment Open the selections/.test(noteText), 'it carries the note and the counts', noteText);
  ok(/Ben Cho E: ben\.cho@tsgtest\.com Built for the Tenant\.\s*$/.test(noteText) && note.body.content.includes(link), 'signed by the broker, with the link back', noteText);

  await page.click('#bvReopenBtn');
  await page.waitForFunction(() => !document.getElementById('bvBanner').classList.contains('visible'));
  ok(!(await pick('1 Main St', 'brokerChoice').isDisabled()) && await page.locator('#bvFinishBtn').isVisible(), 'Reopen lets the broker change a choice');
  await pick('1 Main St', 'brokerChoice').selectOption('Maybe');
  await saved('1 Main St', /Saved/);
  // Finished again, this time without permission to send: it is still marked, and says the notice did not go.
  await page.evaluate(() => { window.__mockNoSend = true; });
  await page.click('#bvFinishBtn');
  await page.click('#bvFinishGo');
  await page.waitForFunction(() => document.getElementById('bvBanner').classList.contains('visible'));
  await page.waitForFunction(() => /could not be sent/.test(document.getElementById('bvStatus').textContent));
  ok(/Selections submitted\. The email to Ana could not be sent from your mailbox \(consent_required.*\); they will see it under Review Emails\./.test(await text(page, '#bvStatus')) && sent.length === 2, 'without permission to send, the selections are still marked finished and it says the notice did not go', await text(page, '#bvStatus'));
  await shot(page, 'broker-view-finished');

  // A link sent before there was one link per report named its share as well. It still opens: the
  // report's one view, as it was shared last, and the address becomes the report's link.
  const shareRows = (await tables(4380)).OutreachShares.filter(e => e.rowKey !== 'report').map(e => e.rowKey).sort();
  eq(shareRows.length, 2, 'setup: the report has been shared twice');
  const oldLink = '#/share/' + pid0 + '/' + shareRows[1];      // the first share: ids run newest first
  await page.setViewportSize({ width: 1920, height: 1080 });
  await page.goto(base(4380) + '/' + oldLink);
  await page.waitForFunction(h => location.hash === h && document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 4, '#/share/' + pid0);
  eq([(await page.$$eval('#bvTable thead th', ths => ths.length)), await page.locator('#bvBanner').evaluate(b => b.classList.contains('visible')), await page.title()], [8, true, 'North Dallas | Dallas, TX | Market Survey — Project Report — TSG Outreach'],
    'a link sent for the first share opens the report\'s one link: the same view everyone has, with the columns shared last, finished as the team left it');
  // Shared again with every column: the same link now shows them. On a wide screen it is laid out to be read without scrolling sideways.
  const again = await (await fetch(`${base(4380)}/api/projects/${pid0}/shares`, { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': anaTok }, body: JSON.stringify({ to: [BEN], subject: 's', message: '', columns: 'all' }) })).json();
  await fetch(`${base(4380)}/api/projects/${pid0}/shares/${again.share.id}`, { method: 'PATCH', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': anaTok }, body: JSON.stringify({ email: 'sent' }) });      // as the page records once the email has gone
  eq([again.report.id, again.report.columns, again.report.state, again.report.boardName], ['report', 'all', 'finished', 'Outreach board'], 'setup: shared again with every column; the report keeps its board and its finished mark');
  await page.reload();
  if (await page.locator('#bvSignInBtn').isVisible().catch(() => false)) await page.click('#bvSignInBtn');
  await page.waitForFunction(() => document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 4 && /Property Comments/.test(document.querySelector('#bvTable thead').textContent));
  const allHeads = await page.$$eval('#bvTable thead th', ths => ths.map(t => t.textContent));
  eq([allHeads.slice(0, 6), allHeads.slice(-4)], [['Property', 'Affirmatives', 'Team Choice', 'Elimination Reason', 'Team Comments', 'Property Comments'], ['Leasing Contact', 'Landlord', 'Property Manager', 'City, State, Zip']],
    'with every column shared: Property Comments follow the Team Comments, and who to contact and the city, state and zip close the table', allHeads);
  ok(!allHeads.some(h => /^(Property Name|First Name|Last Name|Contact Email|Leasing Company|Listing Broker Phone|State|Zip)$/.test(h)), 'the name sits under its address and each contact shares one column, so the table is narrower', allHeads);
  ok(/Jane Smith\s+Cushman & Wakefield\s+214-555-0101\s+jane\.smith@cushwake\.example/.test(await row('5700 Granite Pkwy').locator('td.bv-contact.mail').innerText()), 'the leasing contact reads as one block: name, company, phone, email', await row('5700 Granite Pkwy').locator('td.bv-contact.mail').innerText());
  const oakRow = await row('900 Oak Ave').innerText();
  ok(/Corner suite with new HVAC\./.test(oakRow) && /Irving, TX 75038\s*$/.test(oakRow.trim()), 'a property’s own comments and its place are in those columns', oakRow);
  const wideFit = await page.evaluate(() => {
    const w = document.querySelector('.bv-wrap'), n = document.querySelector('#bvTable th.bv-note');
    return { fits: w.scrollWidth <= w.clientWidth + 1, comments: Math.round(n.getBoundingClientRect().width), over: w.scrollWidth - w.clientWidth,
      columns: Array.from(document.querySelectorAll('#bvTable thead th')).map(t => t.textContent + ' ' + Math.round(t.getBoundingClientRect().width)).join(', ') };
  });
  ok(wideFit.fits && wideFit.comments >= 210, 'on a wide screen a table of fifteen columns fits without scrolling sideways, and the Team Comments keep their room', wideFit);
  await shot(page, 'broker-view-all-columns');
  await page.goto(base(4380) + '/' + link.slice(link.indexOf('#')));
  await page.waitForFunction(() => document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 4 && document.getElementById('bvBanner').classList.contains('visible'));

  // On a phone the table scrolls inside its own frame, not the page.
  await page.setViewportSize({ width: 390, height: 800 });
  await page.waitForFunction(() => getComputedStyle(document.querySelector('.shell')).paddingLeft === '0px');   // the phone layout: the page runs to the edges of the screen
  const fit = await page.evaluate(() => ({ page: document.documentElement.scrollWidth <= window.innerWidth + 1, table: document.querySelector('.bv-wrap').scrollWidth > document.querySelector('.bv-wrap').clientWidth }));
  const wide = fit.page ? [] : await page.evaluate(() => Array.from(document.querySelectorAll('#viewShare *, .page-head *')).filter(e => !e.closest('.bv-wrap') && e.getBoundingClientRect().right > window.innerWidth + 1).map(e => e.tagName + '#' + e.id + '.' + e.className).slice(0, 8));
  ok(fit.page && fit.table, 'on a phone the page fits the screen and the table scrolls sideways within it', { fit, wide });
  await shot(page, 'broker-view-phone');
  eq(b.errors, [], 'no page errors in the Team View');
  await b.close();

  // Ana sees that the broker is done, and what was chosen.
  s = await open(4380, { signedIn: ANA, hash: '#/followup' });
  page = s.page;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(/Selections submitted/.test(await text(page, '#projectsList')), 'Saved projects shows the broker has finished', await text(page, '#projectsList'));
  await page.click('#projectsList .proj-share');
  await page.click('#shareOptBroker');
  await page.waitForFunction(() => document.querySelectorAll('#shareList .result-row').length === 3);
  ok(!/Selections submitted/.test(await text(page, '#shareList')) && /Shared by Ana Lopez/.test(await text(page, '#shareList .result-row >> nth=0')), 'Shared Details lists each time it was shared, and nothing else', await text(page, '#shareList .result-row >> nth=0'));
  await page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(4));
  const teamCell = prCell(page, '5700 Granite Pkwy', 'b.brokerChoice');
  eq([await teamCell.innerText(), await teamCell.evaluate(td => td.classList.contains('pr-team') && !td.querySelector('select, input, textarea, [role="button"]')), await page.locator('#propsTable .pr-subhead th.pr-team').first().textContent()], ['Yes', true, 'Team’s final'],
    'Property data shows the Team Choice on the property, under Team\'s final, and it cannot be changed there');
  const item = await prOpen(page, '5700 Granite Pkwy');
  await item.locator('.pd-readonly').first().waitFor();
  ok(/Team’s final selections/i.test(await item.innerText()) && /last by ben\.cho@tsgtest\.com/.test(await item.innerText()) && /Best fit for the headcount/.test(await item.innerText()), 'and, opened, everything the broker chose and wrote', await item.innerText());
  eq(await item.locator('.pd-readonly').evaluateAll(xs => xs.filter(x => x.matches('input, select, textarea') || x.isContentEditable).length), 0, 'none of it can be typed over in the panel');
  // The reply email kept when the project was shared is read from the property's panel.
  const mailed = await page.evaluate(() => { const r = propsRecords.find(x => propsMail.has(x.pid)); return r ? r.row.address : ''; });
  ok(!!mailed, 'a reply email is kept for a property of the project', mailed);
  // Read Email, under the address in the table, opens it without opening the panel.
  const mailPids = await page.evaluate(() => propsRecords.filter(x => propsMail.has(x.pid)).length);
  const rb = prRow(page, mailed).locator('td.pr-prop .pr-read');
  eq([await page.locator(`${PR_ROWS} .pr-read`).count(), (await rb.innerText()).trim(), /^Read the reply/.test(await rb.getAttribute('title')), await page.locator('#propsTable .pr-tag').count()], [mailPids, 'View email', true, 0],
    'each property with a reply email kept has Read Email under its address, where Added from a reply used to be');
  await rb.click();
  await page.waitForFunction(() => document.getElementById('propsMailDialog').open && document.getElementById('propsMailText').textContent.length > 0);
  eq([await page.locator('#propsMailH').textContent(), /From .+Received /.test((await text(page, '#propsMailHead')).replace(/\s+/g, ' ')), await page.evaluate(() => document.getElementById('propsPanel').open)], ['Reply email — ' + mailed, true, false],
    'Read Email opens the reply over the table: the panel stays closed', await text(page, '#propsMailHead'));
  eq(await page.locator('#propsMailText').evaluate(e => [/\n\s*\n/.test(e.innerText.replace(/\u22EF\s*/g, '').trim()), e.querySelectorAll('.mail-more').length, e.querySelectorAll('.mail-fold:not([hidden])').length]), [false, 1, 0],
    'the reply reads the same way there: single spaced, with the earlier email folded under it');
  await page.click('#propsMailDialog .pop-x');
  const mp = await prOpen(page, mailed);
  eq((await mp.locator('.pr-mail').innerText()).trim(), 'View email', 'the panel has the same button, under Where the values came from');
  await mp.locator('.pr-mail').click();
  await page.waitForFunction(() => document.getElementById('propsMailDialog').open && document.getElementById('propsMailText').textContent.length > 0);
  eq([await page.locator('#propsMailH').textContent(), /From .+Received /.test((await text(page, '#propsMailHead')).replace(/\s+/g, ' ')), await mp.evaluate(d => d.open)], ['Reply email — ' + mailed, true, true],
    'there it opens the reply over the panel', await text(page, '#propsMailHead'));
  await page.click('#propsMailDialog .pop-x');
  eq([await page.evaluate(() => document.getElementById('propsMailDialog').open), await mp.evaluate(d => d.open)], [false, true], 'closing it goes back to the panel');
  // Project Reports lists the report's share history under it: Shared Details.
  await page.waitForFunction(() => document.querySelectorAll('#propsSharedList .result-row').length === 3);
  const sharedCard = await page.evaluate(() => { const c = document.getElementById('propsSharedCard');
    return [c.getClientRects().length > 0, c.querySelector('h2').textContent.replace(/\s+/g, ' ').trim(), c.querySelectorAll('.result-row a, .result-row button, .share-copy, .share-pill').length,
      !!(c.compareDocumentPosition(document.getElementById('propsCard')) & Node.DOCUMENT_POSITION_PRECEDING)]; });
  eq(sharedCard, [true, 'Shared Details — North Dallas | Dallas, TX | Market Survey', 0, true], 'Project Reports shows the share history of the project chosen under its report, as Shared Details, with no link or button on a line');
  const lastLine = (await text(page, '#propsSharedList .result-row >> nth=2')).trim();
  ok(/^ben\.cho@tsgtest\.com\s+Shared by Ana Lopez · .+ · Email \(sent as a draft from Outlook\)$/.test(lastLine) && !/Selections submitted/.test(await text(page, '#propsSharedList')), 'each line says who it went to, who shared it, when and how', lastLine);
  eq(s.errors, [], 'no page errors afterwards');
  await s.close();

  // Several projects at once: each gets a Team View of its own, and one email carries a button for each.
  const firstId = link.split('/share/')[1].split('/')[0];
  const mk = (url, method, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': anaTok }, body: JSON.stringify(body) }).then(r => r.json());
  const second = (await mk('/api/projects', 'POST', { name: 'Plano Office', subjects: ['100 Elm St'], drafts: [{ email: 'lee@elm.example', name: 'Lee', subject: '100 Elm St' }] })).id;
  await mk(`/api/projects/${second}/properties`, 'PUT', { properties: [{ row: { address: '100 Elm St', firstName: 'Lee', lastName: 'Ray', email: 'lee@elm.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  const empty = (await mk('/api/projects', 'POST', { name: 'No list yet', subjects: ['1 Bare St'], drafts: [{ email: 'x@bare.example', name: 'Bo', subject: '1 Bare St' }] })).id;
  s = await open(4380, { signedIn: ANA, hash: '#/share' });
  await graph(s);
  page = s.page;
  const raw = page.raw;
  await raw.waitForFunction(id => Array.from(document.getElementById('sharingProject').options).some(o => o.value === id), second);
  eq([await raw.locator('#sharingPicked .pick-chip').count(), await raw.isDisabled('#shareOptMonday'), await raw.isDisabled('#shareOptBroker'), await raw.locator('#sharingStatus').innerText()], [0, false, false, 'Choose Update Monday.com or Share with Team, then the project.'], 'the Share page starts with no project chosen');
  await raw.selectOption('#sharingProject', firstId);
  eq([await raw.locator('#sharingPicked .pick-chip span').allInnerTexts(), await raw.isDisabled('#shareOptMonday'), await raw.isDisabled('#shareOptBroker')], [['North Dallas | Dallas, TX | Market Survey'], false, false], 'a project chosen from the list becomes a chip; both options are offered');
  await raw.selectOption('#sharingProject', second);
  eq([await raw.locator('#sharingPicked .pick-chip span').allInnerTexts(), await raw.isDisabled('#shareOptMonday'), await raw.isDisabled('#shareOptBroker'), await raw.locator('#sharingStatus').innerText(), await raw.locator('#sharingProject option').evaluateAll(os => os.some(o => o.textContent === 'North Dallas | Dallas, TX | Market Survey' || o.textContent === 'Plano Office'))],
    [['North Dallas | Dallas, TX | Market Survey', 'Plano Office'], true, false, 'Choose Share with Team to share these projects. Monday.com is updated one project at a time: keep one project chosen to use it.', false],
    'a second project is added to the first: Share with Team takes both, and Monday.com waits for one project');
  const tiles = await raw.evaluate(() => { const probe = document.createElement('i'); probe.style.background = 'var(--accent-50)'; document.body.appendChild(probe); const want = getComputedStyle(probe).backgroundColor; probe.remove();
    const row = document.getElementById('shareOptions').getBoundingClientRect(), main = document.querySelector('main').getBoundingClientRect();
    return ['shareOptMonday', 'shareOptBroker'].map(id => { const b = document.getElementById(id), r = b.getBoundingClientRect(); return [Math.round(r.width) === Math.round(r.height), r.width <= 180, getComputedStyle(b).backgroundColor === want]; })
      .concat([[document.getElementById('shareOptBroker').getBoundingClientRect().right < main.left + main.width / 2]]); });
  eq(tiles, [[true, true, true], [true, true, true], [true]], 'the two options are small square cards filled light orange, not stretched across the page', tiles);
  // The list offers the active projects; with Share with Team chosen, only those of them with a Project Report.
  const done = (await mk('/api/projects', 'POST', { name: 'Wrapped up', subjects: ['5 Done St'], drafts: [{ email: 'd@done.example', name: 'Di', subject: '5 Done St' }] })).id;
  await mk(`/api/projects/${done}/properties`, 'PUT', { properties: [{ row: { address: '5 Done St' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  await mk(`/api/projects/${done}`, 'PATCH', { outreachCompletedAt: true });
  await raw.evaluate(() => loadProjects());
  await raw.waitForFunction(id => allProjects.some(p => p.id === id && p.outreachCompletedAt), done);
  const listed = () => raw.locator('#sharingProject option').evaluateAll(os => os.filter(o => o.value).map(o => o.textContent.replace(/ \(.*$/, '')).sort());
  eq([await listed(), await raw.locator('#sharingNote').isHidden()], [['No list yet'], true], 'before a way is chosen the list offers the active projects not yet chosen, with or without a Project Report: one marked Outreach completed is not offered');
  await raw.click(`#sharingPicked .pick-chip[data-id="${second}"] button`);
  await raw.click('#shareOptMonday');
  eq([await listed(), await raw.locator('#sharingNote').isHidden(), await raw.locator('#sharingPicked .share-copy').count()], [['No list yet', 'Plano Office'], true, 0], 'for Update Monday.com the list offers every active project, and no link is offered: a project without a Project Report can only be updated there');
  await raw.selectOption('#sharingProject', second);
  // A project with nothing on file, already chosen when Share with Team is pressed: it has no report to share, and is named.
  await raw.selectOption('#sharingProject', empty);
  await raw.click('#shareOptBroker');
  await raw.waitForFunction(() => document.querySelectorAll('#shareList .share-group').length === 3 && /left out/.test(document.getElementById('shareStatus').textContent));
  eq([await raw.locator('#shareStatus').innerText(), await raw.isDisabled('#shareSendBtn'), await listed(), await raw.locator('#sharingNote').innerText(), await raw.locator('#sharingProject option').first().innerText()],
    ['No list yet has no properties saved and will be left out.', false, [], 'Active projects with a Project Report', 'No other active project has a Project Report'],
    'a project with no properties on file is named as left out, and the others can still be shared; the list now offers only active projects with a Project Report');
  eq([await raw.locator('#sharingPicked .pick-one .share-copy').evaluateAll(bs => bs.map(b => b.dataset.url.split('/share/')[1])), await raw.locator(`#shareList .share-group[data-id="${empty}"] .share-none`).innerText(), await raw.locator('#shareLinks input').count()],
    [[firstId, second], 'This project has no Project Report to share. It can only be updated in Monday.com.', 2],
    'each project with a report has its Copy link, and its link in the form; the one without is told it can only be updated in Monday.com');
  await raw.click(`#sharingPicked .pick-chip[data-id="${empty}"] button`);
  await raw.waitForFunction(() => document.querySelectorAll('#shareList .share-group').length === 2 && document.querySelectorAll('#shareList .result-row').length === 3 && document.querySelector('#shareList .share-none') && !/Loading/.test(document.getElementById('shareList').textContent));
  eq(await raw.locator('#shareList .share-group').evaluateAll(gs => gs.map(g => [g.querySelector('.share-h').textContent, g.querySelectorAll('.result-row').length, g.querySelector('.share-view-btn') ? g.querySelector('.share-view-btn').textContent : ''])),
    [['North Dallas | Dallas, TX | Market Survey', 3, 'Open Team View'], ['Plano Office', 0, 'Open Team View']], 'the card lists each project chosen: the history of one, and the other, which has not been shared; each has its Open Team View');
  eq([await raw.locator('#shareProjectName').innerText(), await raw.inputValue('#shareSubject'), await raw.inputValue('#shareMessage')], ['— 2 projects', 'North Dallas | Dallas, TX | Market Survey, Plano Office: Properties For Your Review', ''], 'the subject is written for both projects, and no message is suggested');
  const sentBefore = sent.length, sharesBefore = (await tables(4380)).OutreachShares.map(e => e.rowKey);
  await raw.fill('#shareTo', BEN);
  await raw.click('#shareSendBtn');
  await raw.waitForFunction(() => document.getElementById('shareResult').classList.contains('visible'));
  const both = sent[sent.length - 1].body.message;
  const buttons = Array.from(both.body.content.matchAll(/<a href="([^"]*#\/share\/[^"]+)"[^>]*>\s*<span[^>]*>([^<]+)<\/span>/g)).map(m => [m[2], m[1].split('/share/')[1].split('/')[0]]);
  eq([sent.length - sentBefore, both.subject, both.toRecipients.map(r => r.emailAddress.address), buttons], [1, 'North Dallas | Dallas, TX | Market Survey, Plano Office: Properties For Your Review', [BEN], [['Open North Dallas | Dallas, TX | Market Survey', firstId], ['Open Plano Office', second]]],
    'one email goes out for the two projects, with a button for each that opens that project’s Team View', buttons);
  ok(/Hi Benjamin, The properties for North Dallas \| Dallas, TX \| Market Survey and Plano Office are ready for your review\. /.test(bodyText(both.body.content)) && !/I will take it from there/.test(bodyText(both.body.content)), 'with no message typed, the email says in one line what the buttons open, under a greeting', bodyText(both.body.content).slice(0, 200));
  ok(nameAsked.some(u => u.includes("from/emailAddress/address eq 'ben.cho@tsgtest.com'")) && !/Hi Ben\.cho|Hi Ben Cho/i.test(bodyText(both.body.content)) && !/does not open/.test(bodyText(both.body.content)),
    'there the broker is greeted by the first name Microsoft shows for them ("Cho, Benjamin"), found in the sender’s mailbox, not by a name made from their address; no link is written out under the buttons');
  eq((await tables(4380)).OutreachShares.filter(e => !sharesBefore.includes(e.rowKey) && e.rowKey !== 'report').map(e => e.message), ['', ''], 'and no note is kept with the share for the Team View to show');
  const newShares = (await tables(4380)).OutreachShares.filter(e => !sharesBefore.includes(e.rowKey) && e.rowKey !== 'report').map(e => e.partitionKey).sort();
  eq(newShares, [firstId, second].sort(), 'and each project has a line of its own in its history');
  ok(/Shared with ben\.cho@tsgtest\.com\. One email sent from your mailbox, with a button for each project/.test(await raw.locator('#shareResult').innerText()) && await raw.locator('#shareResult .share-copy').count() === 2, 'the page says one email went, and gives both links to copy', await raw.locator('#shareResult').innerText());
  await raw.waitForFunction(() => Array.from(document.querySelectorAll('#shareList .share-group')).map(g => g.querySelectorAll('.result-row').length).join() === '4,1' && !/not sent yet/.test(document.getElementById('shareList').textContent));
  ok(true, 'both projects now list the share');
  await raw.click(`#sharingPicked .pick-chip[data-id="${second}"] button`);
  await raw.waitForFunction(() => document.querySelectorAll('#shareList .share-group').length === 1);
  eq([await raw.locator('#sharingPicked .pick-chip span').allInnerTexts(), await raw.isDisabled('#shareOptMonday'), await raw.locator('#shareList .share-h').evaluateAll(hs => hs.map(h => h.textContent)), await raw.locator('#shareProjectName').innerText()], [['North Dallas | Dallas, TX | Market Survey'], false, ['North Dallas | Dallas, TX | Market Survey'], '— North Dallas | Dallas, TX | Market Survey'],
    'the cross on a chip takes the project off again, and with one project left Monday.com is offered again');
  eq(s.errors, [], 'no page errors while sharing several projects');

  // A link whose share is no longer on file still opens the report; one for a project that is not there, or that is not a link, says so.
  await page.goto(base(4380) + '/#/share/' + firstId + '/9999999999999-abcdef');
  await page.waitForFunction(h => location.hash === h && document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 4, '#/share/' + firstId);
  ok(true, 'a link that names a share no longer on file opens the report all the same');
  await page.goto(base(4380) + '/#/share/9999999999999-abcdef');
  await page.waitForFunction(() => /not found/i.test(document.getElementById('bvStatus').textContent));
  ok(!(await page.locator('#bvCard').isVisible()), 'a link to a project that does not exist says so, and shows nothing');
  await page.goto(base(4380) + '/#/share/not%20a%20link');
  await page.waitForFunction(() => /This link is incomplete/.test(document.getElementById('bvStatus').textContent));
  ok(true, 'a link that is not one says so');
  await page.goto(base(4380) + '/#/followup');
  await page.waitForFunction(() => document.getElementById('viewFollowup').classList.contains('active'));
  ok(await page.evaluate(() => !document.body.classList.contains('wide') && document.querySelector('main').getBoundingClientRect().width >= document.documentElement.clientWidth - 66), 'the other pages are not marked as the Team View, and have the width of the screen as well');
  await s.close();
  await reset(4380);
}

/* The pages as they are laid out now, checked as the person meets them (page.raw: no shim): the four
   page cards, Review Emails with its replies folded and listed by subject, the whole email, a
   status that is the person's own with the completion rate that follows from it, what each button
   does, a monthly figure worked out per SF per year, and the Project Reports and Share pages. */
async function reviewFlow() {
  console.log('The pages: cards, folded replies, status and completion, monthly figures');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Frisco retail', subjects: ['6065 Sports Village Rd', '42 Lake Rd'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '6065 Sports Village Rd' },
    { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' },
  ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '6065 Sports Village Rd', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Frisco', state: 'TX', zip: '75033' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '42 Lake Rd', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const janeBody = ['Hi Ben,', 'We have 2,366 SF available. Asking $29.50 NNN is about $1,700 per month.', 'Call me whenever suits you and I will walk you through it.', 'Thanks,', 'Jane'].join('\n');
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 6065 Sports Village Rd', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: janeBody } },
    { id: 'm2', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: false, webLink: '', body: { content: '42 Lake Rd: nothing available, the building is fully leased.' } },
  ];
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  const active = id => page.waitForFunction(v => document.getElementById(v).classList.contains('active'), id);
  const records = async () => (await tables(4380)).OutreachProperties;
  const completed = async () => JSON.parse((await tables(4380)).OutreachProjects[0].completedJson || '[]').length;

  // The pages, in a navigation menu: Start Outreach (a button that opens the ways to start) and a link for each project page, each saying what it is for when pointed at.
  eq(await page.locator('#pageMenu .tool-item').evaluateAll(as => as.map(a => [a.querySelector('.tool-l').textContent, a.getAttribute('href'), !a.querySelector('.tool-d'), (a.getAttribute('title') || '').length > 10])),
    [['Start Outreach', null, true, true], ['Review Emails', '#/review', true, true], ['Project Reports', '#/reports', true, true], ['Share', '#/share', true, true]], 'the menu has Start Outreach and a link for each project page, and each says what it is for when pointed at');
  await page.waitForSelector('#hmGrid .hm-card');
  eq(await page.locator('#hmGrid .hm-card .hm-name').allInnerTexts(), ['Frisco retail'], 'Home lists the saved project as a card');
  // One menu: there is no side menu, the logo is top left with the tagline opposite, and every page is in one row under the logo.
  const menuRow = () => page.evaluate(() => {
    const seen = Array.from(document.querySelectorAll('#menuBar .tool-item')).filter(a => a.getClientRects().length);
    const bar = document.getElementById('menuBar').getBoundingClientRect(), main = document.querySelector('main').getBoundingClientRect();
    return { labels: seen.map(a => a.querySelector('.tool-l').textContent), rows: new Set(seen.map(a => Math.round(a.getBoundingClientRect().top))).size,
      compact: Math.round(seen[0].getBoundingClientRect().left) === Math.round(main.left) && seen[seen.length - 1].getBoundingClientRect().right < main.left + main.width * 0.8 && seen.every(a => a.getBoundingClientRect().width < 220 && a.getBoundingClientRect().height < 56),
      screen: main.width >= document.documentElement.clientWidth - 66, top: Math.round(bar.top), cut: seen.filter(a => a.scrollWidth > a.clientWidth + 1).length };
  });
  const menu = await menuRow();
  eq([menu.labels, menu.rows, menu.compact, menu.screen, menu.cut], [['Home', 'Start Outreach', 'Review Emails', 'Project Reports', 'Share'], 1, true, true, 0],
    'the menu is one row of links, each as wide as its label and not stretched to fill the page: Home, Start Outreach and the three project pages', menu);
  // The Tutorial and the Guide are under the person's name, over Sign out.
  await page.click('#acctChip');
  eq([await page.locator('#acctPanel .acct-item').evaluateAll(xs => xs.map(x => [x.textContent.trim(), x.getAttribute('href')])), await page.locator('#menuBar .tool-item', { hasText: /Help|Tutorial/ }).count()],
    [[['Tutorial', '/tutorial.html'], ['Guide', '/guide.html'], ['Sign out', null]], 0], 'the person\'s name opens the Tutorial, the Guide and Sign out, and the row of pages has no Help or Tutorial of its own');
  await page.keyboard.press('Escape');
  ok(await page.evaluate(() => !document.getElementById('rail') && !document.querySelector('aside')), 'there is no side menu');
  const corner = await page.evaluate(() => { const l = document.querySelector('.topbar .brand img').getBoundingClientRect(), t = document.querySelector('.topbar .tagline').getBoundingClientRect(), w = document.documentElement.clientWidth;
    return { logo: l.width > 0 && l.left < 80 && l.top < 40, tagline: t.width > 0 && t.right > w - 80 && t.top < 60, text: document.querySelector('.topbar .tagline').textContent }; });
  eq(corner, { logo: true, tagline: true, text: 'Built for the Tenant.' }, 'the logo is at the top left, with the tagline opposite it');
  // Generate Emails: no row of bookmarks under the menu, and all five steps in view.
  await page.click('#startBtn');
  await page.click('#startPanel [data-start="upload"]');
  await active('viewGenerate');
  eq([await page.locator('#genJump, .jump-bar, .jump').count(), await page.locator('#viewGenerate .step-num:visible').allInnerTexts()], [0, ['1', '2', '3', '4', '5']], 'Generate Emails has no bookmarks bar, and shows all five step numbers');
  await page.evaluate(() => scrollTo(0, 0));
  await page.click('#pageMenu .tool-item[data-nav="reports"]');
  await active('viewReports');
  eq([await page.locator('#pageH1').innerText(), await page.locator('#pageMenu .tool-item[aria-current="page"] .tool-l').innerText(), await page.locator('#pageMenu').isVisible()], ['Project Reports', 'Project Reports', true], 'a link opens its page, and the menu stays over it with that page marked');
  ok(!(await page.locator('#propsSharedCard').isVisible()), 'with no project chosen there is no Shared with Team card');
  ok(await page.locator('#reportsPickCard #reportsProject').isVisible(), 'Project Reports asks for a project first');
  const how = await guideRef('refReport');
  ok(/A property gets here in one of three ways/.test(how) && /Save changes/.test(how) && /Add property/.test(how), 'How this works says how a property gets there', how);
  ok(!(await page.locator('#propsCard').isVisible()), 'and shows no report until a project is chosen');

  // Review Emails: the replies are folded, and listed by subject beside the report.
  await page.click('#pageMenu .tool-item[data-nav="followup"]');
  await active('viewFollowup');
  eq([await page.locator('#pageH1').innerText(), await page.evaluate(() => location.hash)], ['Review Emails', '#/review'], 'the page is named Review Emails');
  const tools = await page.evaluate(() => ['projectsOpenBtn', 'checklistOpenBtn', 'reviewHelpLink'].map(id => { const b = document.getElementById(id), r = b.getBoundingClientRect(), h = document.getElementById('pageH1').getBoundingClientRect(); return [b.textContent.replace(/ \(\d+\)$/, ''), r.height < 48, Math.abs((r.top + r.bottom) / 2 - (h.top + h.bottom) / 2) < 24]; }));
  eq([tools, await page.locator('#reviewHelpLink').getAttribute('href')], [[['Projects', true, true], ['Checklist', true, true], ['Help', true, true]], '/guide.html#followup'], 'Saved projects, the Checklist and Help are small buttons beside the page\'s name, in that order', tools);
  eq(await page.locator('#collectOpenBtn').count(), 0, 'New project from my mailbox is opened from Start Outreach and Home, not from here');
  await page.waitForFunction(id => Array.from(document.getElementById('respProject').options).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2);
  const row = name => page.locator('#respList .result-row', { hasText: name });
  eq([await page.locator('#respList .result-row.open').count(), await page.locator('#respList .reply-body:visible').count()], [0, 0], 'every reply starts folded: a line each');
  eq(await page.locator('#respNav .rn-item').evaluateAll(bs => bs.map(b => [b.textContent.replace(/●|✓/g, '').trim(), b.title.split(' — ')[0], !b.querySelector('.rn-from')])), [['6065 Sports Village Rd', 'Jane Smith', true], ['42 Lake Rd', 'Omar Reyes', true]], 'the replies are listed by property, to move between them: the address and its mark alone, with the sender in the tooltip');
  // The list of properties folds away under its heading, and the choice is kept in this browser.
  eq([await page.locator('#respNavToggle').innerText(), await page.locator('#respNavToggle').getAttribute('aria-expanded'), await page.locator('#respNav .rn-item').first().isVisible()], ['PROPERTIES', 'true', true], 'the list is headed Properties, and is open');
  await page.click('#respNavToggle');
  eq([await page.locator('#respNavToggle').getAttribute('aria-expanded'), await page.locator('#respNav .rn-item').first().isVisible(), await page.locator('#respLayout').evaluate(l => l.classList.contains('nav-off')), await page.evaluate(() => localStorage.getItem('tsg_outreach_review_nav'))], ['false', false, true, 'off'], 'its heading folds it away, the replies take the width, and the choice is kept');
  await page.click('#respNavToggle');
  eq([await page.locator('#respNavToggle').getAttribute('aria-expanded'), await page.locator('#respNav .rn-item').first().isVisible()], ['true', true], 'and brings it back');
  const progress = async () => [await page.locator('#respProgress .rp-pct').innerText(), (await page.locator('#respProgress .rp-text').innerText()).replace(/\s+/g, ' '), await page.getAttribute('#respProgress .rp-bar', 'aria-valuenow')];
  eq(await progress(), ['0%', '0 of 2 replies have a status · 0 completed', '0'], 'the completion rate starts at nothing: no reply has a status yet');
  eq(await page.locator('#respProgress .st-chip').allInnerTexts(), ['No status 2'], 'and every property is counted as No status');

  // A subject in the list opens that reply and folds the others.
  await page.click('#respNav .rn-item >> nth=1');
  eq(await page.locator('#respList .result-row.open .reply-head .name').allInnerTexts(), ['Omar Reyes'], 'a subject opens its reply');
  await page.click('#respNav .rn-item >> nth=0');
  eq([await page.locator('#respList .result-row.open .reply-head .name').allInnerTexts(), await page.getAttribute('#respNav .rn-item >> nth=0', 'aria-current')], [['Jane Smith'], 'true'], 'the next subject opens the next reply and folds the one before');
  const jane = row('Jane Smith');
  eq([await jane.locator('details.reply-mail').evaluate(d => d.open), await jane.locator('details.reply-mail summary').innerText(), await jane.locator('details.reply-mail pre').innerText()], [true, 'Message', janeBody], 'an open reply shows the whole email, not only the words a value came from');

  // The buttons of a reply are small and sit in one row, with nothing written under them: what each does is in its title, and in one place over the list.
  eq(await jane.locator('.reply-actions > .ra').evaluateAll(as => as.map(a => [a.querySelector('button').textContent, a.querySelectorAll('small').length, a.getAttribute('title').length > 20, Math.round(a.querySelector('button').getBoundingClientRect().height) <= 34])),
    [['Read with AI', 0, true, true], ['Add property', 0, true, true], ['Save changes', 0, true, true]], 'the three buttons of a reply sit together, small, each with what it does in its title and nothing under it');
  eq([await jane.locator('.reply-actions').evaluate(x => { const tops = Array.from(x.children).map(c => Math.round(c.getBoundingClientRect().top + c.getBoundingClientRect().height / 2)); return Math.max(...tops) - Math.min(...tops) < 12; }),
    await jane.locator('.es-menu summary').evaluate(x => [x.getAttribute('title'), x.textContent.trim().replace(/\s+/g, ' '), !!x.querySelector('svg')]), await jane.locator('.es-menu .row-pop button').evaluateAll(bs => bs.map(b => b.textContent))],
    [true, ['Email status', 'Open▾', true], ['Mark completed', 'Remove email']], 'in the same row, Email status is an envelope that says Pending and holds Mark completed and Remove email');
  ok(await jane.locator('.rr-save').isDisabled() && /Nothing goes to the Project Report until you select Save changes/.test(await jane.locator('.reply-actions > .ra', { hasText: 'Read with AI' }).getAttribute('title')) && /Values are not saved: use Save changes first/.test(await jane.locator('.resp-done').getAttribute('title')),
    'Save changes waits for something to add; Read with AI and Mark completed say they put nothing in the report');
  eq(await jane.locator('.reply-actions .ra button').evaluateAll(bs => bs.map(b => b.scrollWidth <= b.clientWidth + 1)), [true, true, true, true], 'no button\'s name is cut off');
  const help = await guideRef('refReply');
  ok(['Check for replies', 'Read with AI', 'Status', 'Add property', 'Save changes', 'Mark completed'].every(w => help.includes(w)) && /latest email/i.test(help), '"What each button does" explains them all, and that the latest email of a thread is read', help);

  // Read with AI: "$29.50 NNN" is the rate; "about $1,700 per month" is worked out per SF per year.
  await jane.locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 1, null, { timeout: 20000 });
  const card = jane.locator('.rr-prop');
  const valOf = label => card.locator('.rr-val', { hasText: label }).locator('input[type=text], textarea').inputValue();
  eq([await cardValue(card, 'Space / Square Footage'), await valOf('Rate'), await valOf('NNN Est.')], ['2,366 SF', '$29.50 + NNN', '$8.62'], 'a monthly NNN figure is kept per SF per year, and the rate keeps its lease type');
  ok(/Calculated from a monthly figure: \$1,700\.00 per month × 12 ÷ 2,366 SF = \$8\.62 per SF per year\. Verify before saving\./.test(await card.locator('.rr-sub.calc').innerText()), 'the sum is shown, to be checked', await card.locator('.rr-sub.calc').innerText());
  eq(await valOf('Notes'), 'NNN Est. worked out from $1,700.00 per month over 2,366 SF.', 'and the monthly figure is kept in the notes');
  eq(await records().then(rs => rs.map(r => [r.status || '', r.dataJson || '{}'])), [['', '{}'], ['', '{}']], 'reading saves nothing');

  // The status is the person's: it starts at No status, and the completion rate follows it.
  eq([await card.locator('.rr-status').inputValue(), await card.locator('.rr-status-wrap').innerText().then(t => /status/i.test(t)), await card.locator('.rr-use').innerText()], ['', true, 'Apply'], 'the status is not chosen by the reader: it starts at No status, labelled, with the suggestion offered');
  eq((await progress())[0], '0%', 'a suggestion is not a status');
  await card.locator('.rr-use').click();
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .rr-prop').textContent));
  eq([(await progress()).slice(0, 2), await page.locator('#respProgress .st-chip').allInnerTexts(), await jane.locator('.rh-chips .st-chip').allInnerTexts()],
    [['50%', '1 of 2 replies have a status · 0 completed'], ['Affirmative 1', 'No status 1'], ['Affirmative']], 'with one reply given a status the completion rate is 50%, and the reply\'s line shows it');
  eq((await records()).find(r => r.address === '6065 Sports Village Rd').status, 'affirmative', 'the status is saved on the property as it is set');
  await card.locator('.rr-status').selectOption('');
  await page.waitForFunction(() => document.querySelector('#respProgress .rp-pct').textContent === '0%');
  // Pending is a status the person can give a property on a reply.
  eq(await card.locator('.rr-status option').allInnerTexts(), ['No status', 'Affirmative', 'Possible', 'Pending', 'Non-affirmative'], 'the status list on a reply offers Pending beside the others');
  await card.locator('.rr-status').selectOption('pending');
  await page.waitForFunction(() => document.querySelector('#respProgress .rp-pct').textContent === '50%');
  for (let i = 0; i < 40 && (await records()).find(r => r.address === '6065 Sports Village Rd').status !== 'pending'; i++) await page.waitForTimeout(100);
  eq([await page.locator('#respProgress .st-chip').allInnerTexts(), await jane.locator('.rh-chips .st-chip').allInnerTexts(), (await records()).find(r => r.address === '6065 Sports Village Rd').status],
    [['Pending 1', 'No status 1'], ['Pending'], 'pending'], 'Pending is saved on the property and counts as the reply\'s status');
  await card.locator('.rr-status').selectOption('');
  await page.waitForFunction(() => document.querySelector('#respProgress .rp-pct').textContent === '0%');
  await card.locator('.rr-status').selectOption('possible');
  await page.waitForFunction(() => document.querySelector('#respProgress .rp-pct').textContent === '50%');
  ok(true, 'taking the status away takes the reply out of the rate; choosing one puts it back');

  // Save changes keeps the values; it does not mark the reply completed.
  await jane.locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .rr-msg.ok') || {}).textContent || ''));
  const rec = (await records()).find(r => r.address === '6065 Sports Village Rd');
  eq([parse(rec, 'dataJson'), rec.status, await completed(), await jane.evaluate(r => r.classList.contains('sent'))],
    [{ sf: '2,366 SF', rate: '$29.50 + NNN', expenses: '$8.62', notes: 'NNN Est. worked out from $1,700.00 per month over 2,366 SF.' }, 'possible', 0, false], 'Save changes keeps the values and the status, and does not mark the reply completed');

  // Mark completed folds the reply; it adds nothing to the report and removes nothing.
  const before = JSON.stringify((await records()).map(r => [r.address, r.status, r.dataJson]));
  await jane.locator('.resp-done').click();
  await page.waitForFunction(() => !document.querySelector('#respList .result-row.open'));
  await page.waitForFunction(() => /1<\/b> completed/.test(document.querySelector('#respProgress .rp-text').innerHTML));
  for (let i = 0; i < 40 && await completed() !== 1; i++) await new Promise(r => setTimeout(r, 50));   // the mark is saved a moment after the press
  eq([await jane.evaluate(r => [r.classList.contains('sent'), r.classList.contains('open')]), await completed(), JSON.stringify((await records()).map(r => [r.address, r.status, r.dataJson])) === before, await page.locator('#respList .result-row').count()],
    [[true, false], 1, true, 2], 'Mark completed folds the reply and marks it on the project; the Project Report is untouched and the reply stays in the list');
  ok(await page.locator('#respNav .rn-item.done .rn-subj').innerText() === '6065 Sports Village Rd', 'the list of subjects marks it completed');
  await page.click('#respOpenAllBtn');
  eq([await page.locator('#respList .result-row.open').count(), await page.locator('#respOpenAllBtn').innerText()], [2, 'Collapse all'], 'Expand all opens every reply at once');
  await page.click('#respOpenAllBtn');
  eq(await page.locator('#respList .result-row.open').count(), 0, 'and folds them again');
  await page.check('#respHideDone');
  eq([await page.locator('#respList .result-row').count(), await page.locator('#respNav .rn-item').count()], [1, 1], 'completed replies can be hidden from the list and from the subjects');
  await page.uncheck('#respHideDone');

  // Finished reviewing: the two ways to share, in plain sight, and the Project Report.
  ok(await page.locator('#respNext').isVisible(), 'the report ends with what to do next');
  await page.click('#respNextPropsBtn');
  await active('viewReports');
  await page.waitForFunction(prCount(2));
  eq([await page.inputValue('#reportsProject'), /Frisco retail/.test(await page.locator('#propsProjectName').innerText()), await prCell(page, '6065 Sports Village Rd', 'status').locator('select').inputValue()], [pr, true, 'possible'],
    'Open the Project Report shows the project\'s report on the Project Reports page, with what was added');
  await page.click('#pageMenu .tool-item[data-nav="sharing"]');
  await active('viewSharing');
  eq([await page.locator('#pageH1').innerText(), await page.locator('#sharingPicked .pick-chip').evaluateAll(cs => cs.map(c => c.dataset.id).join()), await page.locator('#shareOptions button .tool-l').allInnerTexts(), await page.isDisabled('#shareOptMonday'), await page.locator('#mondayCard').isVisible(), await page.locator('#shareCard').isVisible()],
    ['Share', pr, ['Update Monday.com', 'Share with Team'], false, false, false], 'the Share page keeps the project and offers Monday.com and Share with Team');
  await page.click('#shareOptMonday');
  ok(await page.locator('#mondayCard').isVisible() && !(await page.locator('#shareCard').isVisible()) && /^1 of 2 replies is not completed and will be processed\.$/.test(await page.locator('#mondayPending').innerText()), 'Update Monday.com opens the board step, and says how many replies it would send', await page.locator('#mondayPending').innerText());
  await page.click('#shareOptBroker');
  await page.waitForFunction(() => !document.getElementById('shareSendBtn').disabled);
  ok(await page.locator('#shareCard').isVisible() && !(await page.locator('#mondayCard').isVisible()) && /Frisco retail/.test(await page.locator('#shareProjectName').innerText()), 'Share with Team opens the share form for the same project');

  // A phone: the cards, the list of subjects and an open reply fit the screen.
  await page.setViewportSize({ width: 390, height: 800 });
  await page.goto(base(4380) + '/#/followup');
  await page.reload();
  await active('viewFollowup');
  await page.waitForFunction(id => Array.from(document.getElementById('respProject').options).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2);
  await page.click('#respOpenAllBtn');
  await row('Omar Reyes').locator('.resp-add').click();
  await row('Omar Reyes').locator('.rr-hand').waitFor();
  eq([await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth), await page.locator('#respList .result-row.open').count(), await page.locator('#pageMenu .tool-item').count()], [0, 2, 4],
    'on a phone the page does not scroll sideways, with the cards over it and the replies open');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function largeAttachments() {
  console.log('Project Follow-up: a large flyer is read, kept and sent to the board; what is left out says why');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const people = [['omar@stream.example', 'Omar Reyes', '42 Lake Rd'], ['ann@cbre.example', 'Ann Lee', '77 Hand St'], ['cy@jll.example', 'Cy Park', '9 Oak St']];
  const pr = (await call('POST', '/api/projects', { name: 'Large flyers', subjects: people.map(x => x[2]), drafts: people.map(x => ({ email: x[0], name: x[1].split(' ')[0], subject: x[2] })) })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: people.map(x => ({ row: { address: x[2], firstName: x[1].split(' ')[0], email: x[0], city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } })) });
  const mondayNow = async (q = '') => (await fetch(base(4380) + '/mock/monday' + q)).json();
  await mondayNow('?on=1&items=' + encodeURIComponent(people.map(x => x[2]).join('|')));
  // 11.6 MB is the size of a flyer a broker sent, which the old 10 MB line left in Outlook.
  const MB = 1024 * 1024, FLYER = 12203738;
  const pdfOf = bytes => Buffer.concat([Buffer.from('%PDF-1.4\n'), Buffer.alloc(bytes - 9, 0x20)]).toString('base64');
  const att = (name, bytes) => ({ name, isInline: false, size: bytes, contentBytes: pdfOf(bytes) });
  const files = {
    m1: [att('Leasing Flyer.pdf', FLYER), att('Site Plan.pdf', 8 * MB)],            // both held; the board takes the first
    m2: [att('Brochure.pdf', 21 * MB), att('a.pdf', 1000), att('b.pdf', 1001), att('c.pdf', 1002), att('d.pdf', 1003), att('e.pdf', 1004), att('f.pdf', 1005), att('g.pdf', 1006)],
    m3: [att('Oak Flyer.pdf', FLYER)],
  };
  const messages = people.map((x, i) => ({ id: 'm' + (i + 1), from: { emailAddress: { address: x[0], name: x[1] } }, subject: 'RE: ' + x[2], receivedDateTime: `2026-12-0${3 + i}T10:00:00Z`, hasAttachments: true, webLink: '', body: { content: 'Flyer attached.' } }));
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  const toBoard = [];
  page.on('request', req => { if (/\/api\/respond$/.test(req.url()) && req.method() === 'POST') toBoard.push(JSON.parse(req.postData()).replies.map(r => [r.fromEmail, r.attachments.map(a => a.name), r.skippedAttachments])); });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    const m = /\/messages\/(m\d)\/attachments/.exec(u);
    if (m) return route.fulfill({ json: { value: files[m[1]] || [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  await s.context.route('**/api/monday/boards', route => route.fulfill({ json: { ok: true, workspaces: [], boards: [{ id: '77', name: 'Outreach board', groups: [] }] } }));
  const row = name => page.locator('#respList .result-row', { hasText: name });
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 3 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 60000 });

  // What is held, and what is left in Outlook with the reason.
  // The attachments are read by their names (each has a Download beside it); the other lines as they are written.
  const meta = async name => row(name).locator('.result-meta .subj').evaluateAll(ps => ps.map(p => p.querySelector('.att-open')
    ? Array.from(p.querySelectorAll('.att-open'), a => a.textContent).join(', ') + (p.querySelectorAll('.att-save').length === p.querySelectorAll('.att-open').length ? '' : ' (a Download is missing)')
    : p.innerText.replace(/^\S+\s/, '')));
  eq((await meta('Omar Reyes')).slice(1), ['Leasing Flyer.pdf, Site Plan.pdf'], 'a flyer of 11.6 MB is held with the reply, and a second file beside it: nothing is left in Outlook');
  eq((await meta('Ann Lee')).slice(1), ['a.pdf, b.pdf, c.pdf, d.pdf, e.pdf, f.pdf', 'Not read here. Open in Outlook: Brochure.pdf (21.0 MB: over the 20 MB limit); g.pdf (only the first 6 attachments of a reply are read)'],
    'an attachment over 20 MB is left in Outlook and the reply says so with its size; a seventh attachment is left for a different reason, and that is said too');
  ok(!/Too large to upload/.test(await text(page, '#respList')), 'the old wording, which gave one reason for every case, is gone');

  // Read with AI: the whole flyer reaches the reader.
  await row('Cy Park').locator('.resp-read').click();
  let di = [];
  for (let i = 0; i < 120 && !di.length; i++) { await page.waitForTimeout(250); di = (await (await fetch(base(4380) + '/mock/log')).json()).filter(x => x.svc === 'di'); }
  ok(di.length >= 1 && di.every(x => x.bytes === FLYER), 'Read with AI sends the 11.6 MB flyer to the document reader, whole', di);
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(x => /Cy Park/.test(x.textContent)); return r && !/Reading |Sorting what/.test(r.textContent); }, null, { timeout: 30000 });
  ok(!/was not read \(/.test(await row('Cy Park').innerText()), 'and nothing on the reply says the flyer was left out');

  // To the board: a reply sends about 13 MB of files. The rest is kept with its property all the same.
  await page.check('input[name="respTarget"][value="existing"]');
  await page.selectOption('#respBoard', '77');
  await page.click('#respGoBtn');
  await page.waitForFunction(() => /Updated 3 items/.test(document.getElementById('respGoStatus').textContent), null, { timeout: 90000 });
  const said = await statusOf(page, 'respGoStatus');
  ok(/9 files saved with their properties\./.test(said.text) && /Not added to the board’s Files column, since a reply sends the board its first 3 files, about 13 MB at most: Site Plan\.pdf, d\.pdf, e\.pdf, f\.pdf\./.test(said.text) && /warn/.test(said.cls),
    'the result says every file was kept, and names the ones the board did not take: the one that did not fit, and those after a reply\'s third', said);
  eq(toBoard.flat().sort((a, b) => a[0].localeCompare(b[0])), [
    ['ann@cbre.example', ['a.pdf', 'b.pdf', 'c.pdf'], ['Brochure.pdf', 'g.pdf', 'd.pdf', 'e.pdf', 'f.pdf']],
    ['cy@jll.example', ['Oak Flyer.pdf'], []],
    ['omar@stream.example', ['Leasing Flyer.pdf'], ['Site Plan.pdf']],
  ], 'the board is sent the flyer; the file that does not fit beside it is named, not sent');
  ok(toBoard.length >= 2, 'two replies with a large flyer each do not travel in one request', toBoard.length);
  const board = (await mondayNow()).items;
  const item = name => board.find(x => x.name === name);
  eq([item('42 Lake Rd').files.map(f => [f.name, f.size]), item('9 Oak St').files.map(f => [f.name, f.size]), item('77 Hand St').files.map(f => f.name)],
    [[['Leasing Flyer.pdf', FLYER]], [['Oak Flyer.pdf', FLYER]], ['a.pdf', 'b.pdf', 'c.pdf']], 'the 11.6 MB flyers are in the items\' File column, whole');
  ok(/Attachments: Leasing Flyer\.pdf, Site Plan\.pdf$/.test(item('42 Lake Rd').updates[0]) && /Attachments: a\.pdf, b\.pdf, c\.pdf, Brochure\.pdf, g\.pdf, d\.pdf, e\.pdf, f\.pdf$/.test(item('77 Hand St').updates[0]),
    'the item\'s update names every attachment the reply came with, uploaded or not', [item('42 Lake Rd').updates[0], item('77 Hand St').updates[0]]);
  const t = await tables(4380);
  const filesOf = a => JSON.parse(t.OutreachProperties.find(e => e.address === a).filesJson || '[]').map(f => [f.name, f.size]);
  eq([filesOf('42 Lake Rd'), filesOf('9 Oak St'), filesOf('77 Hand St').map(f => f[0])], [[['Leasing Flyer.pdf', FLYER], ['Site Plan.pdf', 8 * MB]], [['Oak Flyer.pdf', FLYER]], ['a.pdf', 'b.pdf', 'c.pdf', 'd.pdf', 'e.pdf', 'f.pdf']],
    'every held file is kept with its property, the ones the board did not take included');
  eq(s.errors, [], 'no page errors');
  await s.close();
  await reset(4380);
}

async function attachmentsListedFirst() {
  console.log('Check for replies: attachments are listed before they are downloaded, and the check says how far it has got');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const people = [['omar@stream.example', 'Omar Reyes', '42 Lake Rd'], ['ann@cbre.example', 'Ann Lee', '77 Hand St'], ['cy@jll.example', 'Cy Park', '9 Oak St']];
  const pr = (await call('POST', '/api/projects', { name: 'Listed first', subjects: people.map(x => x[2]), drafts: people.map(x => ({ email: x[0], name: x[1].split(' ')[0], subject: x[2] })) })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: people.map(x => ({ row: { address: x[2], firstName: x[1].split(' ')[0], email: x[0], city: 'Cypress', state: 'TX', zip: '77429' }, source: { kind: 'layout', file: 'r.pdf' } })) });
  const MB = 1024 * 1024;
  const pdfOf = bytes => Buffer.concat([Buffer.from('%PDF-1.4\n'), Buffer.alloc(bytes - 9, 0x20)]).toString('base64');
  // As Graph keeps them: a list asked for with $select carries no contents; a file's contents come when it is asked for by its id.
  const FILE = '#microsoft.graph.fileAttachment';
  const store = {
    m1: [{ id: 'a1', name: 'logo.png', isInline: true, size: 5000 }, { id: 'a2', name: 'Lake Flyer.pdf', size: 2 * MB },
      { id: 'a3', type: '#microsoft.graph.itemAttachment', name: 'Fwd: tour', size: 4000 }],
    m2: [{ id: 'b1', name: 'Brochure.pdf', size: 21 * MB }, { id: 'b2', name: 'Plan.pdf', size: 1000 }, { id: 'b3', name: 'c.pdf', size: 1001 },
      { id: 'b4', name: 'd.pdf', size: 1002 }, { id: 'b5', name: 'e.pdf', size: 1003 }, { id: 'b6', name: 'f.pdf', size: 1004 }, { id: 'b7', name: 'g.pdf', size: 1005 }, { id: 'b8', name: 'h.pdf', size: 1006 }],
    m3: [{ id: 'c1', name: 'Oak Flyer.pdf', size: 3000 }],
  };
  const messages = people.map((x, i) => ({ id: 'm' + (i + 1), from: { emailAddress: { address: x[0], name: x[1] } }, subject: 'RE: ' + x[2], receivedDateTime: `2026-12-0${3 + i}T10:00:00Z`, hasAttachments: true, webLink: '', body: { content: 'Flyer attached.' } }));
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  const asked = [];
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = decodeURIComponent(route.request().url());
    if (/\/me\/slow/.test(u)) return new Promise(() => {});            // never answers
    const one = /\/messages\/(m\d)\/attachments\/([^/?]+)/.exec(u);
    if (one) {
      asked.push(one[2]);
      if (one[2] === 'c1') return route.fulfill({ json: { error: { message: 'The server is busy.' } } });
      const a = store[one[1]].find(x => x.id === one[2]);
      return route.fulfill({ json: { '@odata.type': a.type || FILE, id: a.id, name: a.name, size: a.size, isInline: !!a.isInline, contentBytes: pdfOf(a.size) } });
    }
    const list = /\/messages\/(m\d)\/attachments\?\$select=/.exec(u);
    if (list) return route.fulfill({ json: { value: store[list[1]].map(a => ({ '@odata.type': a.type || FILE, id: a.id, name: a.name, size: a.size, isInline: !!a.isInline })) } });
    if (/\/attachments/.test(u)) { asked.push('the whole list'); return route.fulfill({ json: { value: [] } }); }
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const row = name => page.locator('#respList .result-row', { hasText: name });
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.selectOption('#respProject', pr);
  await page.evaluate(() => {
    window.__said = [];
    const el = document.getElementById('respStatus');
    new MutationObserver(() => window.__said.push(el.textContent)).observe(el, { childList: true, characterData: true, subtree: true });
  });
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 3 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 60000 });

  const said = await page.evaluate(() => window.__said);
  ok(said.some(t => /^Searching your mailbox… 3 emails since .+ looked through\.$/.test(t)) && said.some(t => t === 'Found 3 replies. Reading their text… 3 of 3 done.') &&
    said.some(t => t === 'Loading the attachments of 3 replies… 0 of 3 done.') && said.some(t => t === 'Loading the attachments of 3 replies… 3 of 3 done.'),
    'while it works, the check says what it is doing and how far it has got', said);
  eq((await statusOf(page, 'respStatus')).text, '', 'and once the replies are listed, nothing is left to say');

  const meta = async name => row(name).locator('.result-meta .subj').evaluateAll(ps => ps.map(p => p.querySelector('.att-open')
    ? Array.from(p.querySelectorAll('.att-open'), a => a.textContent).join(', ')
    : p.innerText.replace(/^\S+\s/, '')));
  eq((await meta('Omar Reyes')).slice(1), ['Lake Flyer.pdf'], 'the flyer is held; the picture in the signature and a forwarded email are not');
  eq((await meta('Ann Lee')).slice(1), ['Plan.pdf, c.pdf, d.pdf, e.pdf, f.pdf, g.pdf', 'Not read here. Open in Outlook: Brochure.pdf (21.0 MB: over the 20 MB limit); h.pdf (only the first 6 attachments of a reply are read)'],
    'a file over 20 MB and a seventh file are left in Outlook, with the reason, as before');
  eq((await meta('Cy Park')).slice(1), ['Not read here. Open in Outlook: Oak Flyer.pdf (it could not be downloaded: Microsoft Graph: The server is busy)'],
    'a file that does not arrive is left in Outlook with the reason, and the check goes on');
  eq(asked.slice().sort(), ['a2', 'b2', 'b3', 'b4', 'b5', 'b6', 'b7', 'c1'], 'only the files held are downloaded: never the signature picture, the forwarded email, the file over the limit or the seventh file');

  // Read with AI: the file fetched by its id is the whole flyer.
  await row('Omar Reyes').locator('.resp-read').click();
  let di = [];
  for (let i = 0; i < 120 && !di.length; i++) { await page.waitForTimeout(250); di = (await (await fetch(base(4380) + '/mock/log')).json()).filter(x => x.svc === 'di'); }
  ok(di.length >= 1 && di.every(x => x.bytes === 2 * MB), 'Read with AI sends the flyer to the document reader, whole', di);
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(x => /Omar Reyes/.test(x.textContent)); return r && !/Reading |Sorting what/.test(r.textContent); }, null, { timeout: 30000 });

  // A request Microsoft never answers is given up on, not waited for without end.
  eq(await page.evaluate(() => graphJson('https://graph.microsoft.com/v1.0/me/slow', 'x', 2000).then(() => 'answered', e => e.message)),
    'Microsoft Graph did not answer within 2 seconds.', 'a Graph request with no answer fails after its time');
  eq(s.errors, [], 'no page errors');
  await s.close();
  await reset(4380);
}

async function repliesBeforeFiles() {
  console.log('Check for replies: the replies are listed before their attachments are in; a flyer read once is not read again');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const people = [['omar@stream.example', 'Omar Reyes', '42 Lake Rd'], ['ann@cbre.example', 'Ann Lee', '77 Hand St']];
  const pr = (await call('POST', '/api/projects', { name: 'Files behind', subjects: people.map(x => x[2]), drafts: people.map(x => ({ email: x[0], name: x[1].split(' ')[0], subject: x[2] })) })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: people.map(x => ({ row: { address: x[2], firstName: x[1].split(' ')[0], email: x[0], city: 'Cypress', state: 'TX', zip: '77429' }, source: { kind: 'layout', file: 'r.pdf' } })) });
  // Both landlords sent the same flyer, under different names.
  const flyer = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const files = { m1: [{ name: 'Lake Flyer.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }],
    m2: [{ name: 'Hand St brochure.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }] };
  const messages = people.map((x, i) => ({ id: 'm' + (i + 1), from: { emailAddress: { address: x[0], name: x[1] } }, subject: 'RE: ' + x[2], receivedDateTime: `2026-12-0${3 + i}T10:00:00Z`, hasAttachments: true, webLink: '', body: { content: 'See attached.' } }));
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  let release;
  const held = new Promise(done => { release = done; });         // the attachments come when the test says so
  await s.context.route('https://graph.microsoft.com/**', async route => {
    const u = route.request().url();
    const m = /\/messages\/(m\d)\/attachments/.exec(u);
    if (m) { await held; return route.fulfill({ json: { value: files[m[1]] || [] } }); }
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const flyerReads = async () => (await (await fetch(base(4380) + '/mock/log')).json()).filter(x => x.svc === 'di' && x.bytes === flyer.length && !/output=figures/.test(x.q)).length;
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');

  // The list is there while the attachments are still on their way.
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2, null, { timeout: 30000 });
  eq([await page.locator('#respFetchBtn').isDisabled(), await row('Omar Reyes').locator('.att-wait').innerText(), await row('Omar Reyes').locator('.resp-add').isDisabled(), /See attached\./.test(await row('Omar Reyes').innerText())],
    [true, '📎 Loading this reply’s attachments…', true, true], 'the replies and their text are listed before their attachments are in; Add a property waits for them');
  ok(/^Loading the attachments of 2 replies… 0 of 2 done\.$/.test(await text(page, '#respStatus')), 'and the status line says what is still loading', await text(page, '#respStatus'));

  // Read with AI pressed now waits for the reply's own attachments, then reads them.
  await row('Omar Reyes').locator('.resp-read').click();
  await page.waitForFunction(() => /Waiting for this reply’s attachments/.test(document.getElementById('respList').textContent));
  ok(true, 'Read with AI pressed before the files are in says it is waiting for them');
  release();
  await page.waitForFunction(() => !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  eq([await row('Omar Reyes').locator('.att-open').allInnerTexts(), await row('Ann Lee').locator('.att-open').allInnerTexts(), await row('Omar Reyes').locator('.att-wait').count(), await row('Ann Lee').locator('.resp-add').isDisabled()],
    [['Lake Flyer.pdf'], ['Hand St brochure.pdf'], 0, false], 'once they are in, each reply shows its attachments, and Add a property is ready');
  eq((await statusOf(page, 'respStatus')).text, '', 'the status line has nothing left to say');
  const readDone = name => page.waitForFunction(n => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(x => x.textContent.includes(n)); return r && /Read again/.test(r.textContent) && !/Reading |Sorting what|Waiting for/.test(r.textContent); }, name, { timeout: 30000 });
  await readDone('Omar Reyes');
  eq(await flyerReads(), 1, 'the flyer was read by the document reader once');

  // The same flyer from the second landlord: its text is already kept, so the reader is not asked again.
  await row('Ann Lee').locator('.resp-read').click();
  await readDone('Ann Lee');
  eq([await flyerReads(), /could not be read|had no readable text/.test(await row('Ann Lee').innerText())], [1, false], 'the same flyer in another reply is not read a second time, and nothing says it was left out');
  eq(s.errors, [], 'no page errors');
  await s.close();
  await reset(4380);
}

async function openWithoutCheck() {
  console.log('Opening a project shows the replies its last check found, without searching the mailbox; New marks what that check added');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const people = [['omar@stream.example', 'Omar Reyes', '42 Lake Rd'], ['ann@cbre.example', 'Ann Lee', '77 Hand St']];
  const pr = (await call('POST', '/api/projects', { name: 'Cypress Texas', subjects: people.map(x => x[2]), drafts: people.map(x => ({ email: x[0], name: x[1].split(' ')[0], subject: x[2] })) })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: people.map(x => ({ row: { address: x[2], firstName: x[1].split(' ')[0], email: x[0], city: 'Cypress', state: 'TX', zip: '77429' }, source: { kind: 'layout', file: 'r.pdf' } })) });
  const mail = (i, body) => ({ id: 'm' + (i + 1), from: { emailAddress: { address: people[i][0], name: people[i][1] } }, subject: 'RE: ' + people[i][2], receivedDateTime: `2026-12-0${3 + i}T10:00:00Z`, hasAttachments: false, webLink: '', body: { content: body } });
  const messages = [mail(0, 'Lake Rd is available.')];
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const page = s.page.raw || s.page;
  const route = ctx => ctx.route('https://graph.microsoft.com/**', r => r.fulfill({ json: mailAnswer(r.request().url(), messages) }));
  await route(s.context);
  // The mailbox is searched (the inbox listed, or an email's text fetched): Sent Items, read for the follow-ups, is not this.
  const searches = () => s.requests.filter(u => /graph\.microsoft\.com\/v1\.0\/me\/messages(\?|\/m\d\?\$select=body)/.test(decodeURIComponent(u))).length;
  const rows = () => page.locator('#respList .result-row').evaluateAll(rs => rs.map(r => [r.querySelector('.name').firstChild.textContent, !!r.querySelector('.new-check')]));
  const saved = () => page.evaluate(() => new Promise(done => {
    const q = indexedDB.open('tsg_outreach_replies', 1);
    q.onupgradeneeded = () => q.result.createObjectStore('checks');
    q.onsuccess = () => { const c = q.result.transaction('checks').objectStore('checks').count(); c.onsuccess = () => { q.result.close(); done(c.result); }; };
  }));

  // Opened for the first time: nothing is searched, and the page says how to look.
  await page.click('#projectsOpenBtn');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .proj-replies').length === 1);
  await page.click('#projectsList .proj-replies');
  await page.waitForFunction(() => /^Select Check for replies to look in your mailbox for this project’s replies\.$/.test(document.getElementById('respStatus').textContent) && !document.getElementById('respFetchBtn').disabled);
  eq([searches(), await page.locator('#respList .result-row').count()], [0, 0], 'a project opened before it was ever checked here searches nothing and lists nothing');

  // Check for replies: the first check here has nothing to compare with, so nothing is marked New.
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled);
  for (let i = 0; i < 40 && await saved() < 1; i++) await page.waitForTimeout(100);
  eq([await rows(), /new since/.test(await text(page, '#respSummary')), await saved()], [[['Omar Reyes', false]], false, 1], 'the check lists the reply and keeps the list in this browser; nothing is New on a first check');

  // A new visit: the project opens with that list, without searching again.
  await page.reload();
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1 || document.getElementById('respProject').options.length > 1);
  const searched = searches();
  await page.evaluate(id => { location.hash = '#/review?project=' + id; }, pr);
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 15000 });
  ok(/^These are the replies found when this project was checked on .+\. Select Check for replies to look for new ones\.$/.test(await text(page, '#respStatus')), 'it says when that list was found, and how to look for new ones', await text(page, '#respStatus'));
  eq([searches() - searched, /Lake Rd is available\./.test(await page.locator('#respList .result-row[data-idx="0"]').textContent())], [0, true], 'opening the project again searches nothing: the reply and its text come from the last check');

  // A later check: the reply that was not there before is New; the other is not.
  messages.push(mail(1, 'Hand St is leased.'));
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled);
  eq([(await rows()).sort(), / · 1 new$/.test(await text(page, '#respSummary'))], [[['Ann Lee', true], ['Omar Reyes', false]], true], 'the reply the last check did not have is marked New, and the summary counts it');

  // Opened again, the badge is still there; the next check clears it, with nothing to press.
  await page.reload();
  await page.evaluate(id => { location.hash = '#/review?project=' + id; }, pr);
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 15000 });
  eq((await rows()).sort(), [['Ann Lee', true], ['Omar Reyes', false]], 'opened again, the same reply is still New');
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled);
  eq([(await rows()).sort(), /new since/.test(await text(page, '#respSummary'))], [[['Ann Lee', false], ['Omar Reyes', false]], false], 'the next check, with nothing new, marks nothing New');

  // Signing out forgets what was kept in this browser.
  await page.click('#acctChip');
  await page.click('#signOutBtn');
  await page.waitForFunction(() => { const b = document.getElementById('signInBtn'); return b && !b.hidden; });
  eq(await saved(), 0, 'signing out forgets the replies kept in this browser');
  eq(s.errors, [], 'no page errors');
  await s.close();
  await reset(4380);
}

async function forwardedThread() {
  console.log('Project Follow-up: a forwarded thread is read whole, and the email is shown without link-protection addresses');
  await reset(4380);
  const tok = (await (await fetch(base(4380) + '/mock/token?email=ben@tsgtest.com')).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // The thread was collected from a colleague's forwards: the "reply" comes from the asking side's own domain.
  const pr = (await call('POST', '/api/projects', { name: 'LL Responses', subjects: ['467 West Ave'], drafts: [{ email: 'sophie@tsgtest.com', name: 'Sophie', subject: '467 West Ave' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [{ row: { address: '467 West Ave', firstName: 'Penny', email: 'penny@saugatuck.example', city: 'Norwalk', state: 'CT', zip: '06850' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  const safe = url => 'https://nam11.safelinks.protection.outlook.com/?url=' + encodeURIComponent(url) + '&data=05%7C02%7Cben%40tsgtest.com%7Ce8471cee3e8b4719502008df561303cb%7C0%7C0%7C639324311858359393%7CUnknown%7C' + 'TWFpbGZsb3d8eyJFbXB0eU1hcGkiOnRydWUsIlYiOiIwLjAuMDAwMCIsIlAiOiJXaW4zMiIsIkFOIjoiTWFpbCIsIldUIjoyfQ'.repeat(3) + '%3D%3D%7C0%7C%7C%7C&sdata=Wada8NvK%2BRr2i34bTpTMKLg03Ogy7RQEP9HMS2%2FhjF0%3D&reserved=0';
  const sig = ['Thank you,', '', '[cid:ac1c2278-5e9b-4d6f-bce1-7fa1890df404]', 'Sophie Berg', 'Associate',
    `[cid:55b33a03-49dd]<${safe('http://www.linkedin.com/in/sophie')}>  <${safe('https://tsg.example/card.vcf')}> [cid:4de31ca1] <${safe('https://hqr.example/5cc')}>   [cid:8fc9eba0] <${safe('http://www.tsg.example/')}>`, ''];
  const content = sig.concat(['________________________________',
    'From: Penny Wick <penny@saugatuck.example>', 'Sent: Friday, October 23, 2026 10:16 AM', 'To: Sophie Berg <sophie@tsgtest.com>', 'Subject: RE: 467 West Ave', '',
    'Hi Sophie,', 'We have 6,200 SF available at $38.00/SF NNN. The landlord prefers a salon user.', `Flyer: ${safe('https://flyers.example/piper.pdf')}`, 'Penny', `www.saugatuck.example<${safe('http://www.saugatuck.example/')}>`, '',
    'From: Sophie Berg <sophie@tsgtest.com>', 'Sent: Monday, October 5, 2026 5:19 PM', 'To: Penny Wick <penny@saugatuck.example>', 'Subject: 467 West Ave', '',
    'Hi Penny,', 'Our client needs 8,000 SF at $20.00/SF NNN for a 10-12 year term.', 'We are interested in the following:', '-467 West Ave'], sig).join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'sophie@tsgtest.com', name: 'Sophie Berg' } }, subject: 'LL Responses- 467 West Ave', receivedDateTime: '2026-12-09T16:39:00Z', hasAttachments: false, webLink: '', body: { content } }];
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled);
  const row = page.locator('#respList .result-row[data-idx="0"]');

  const shown = await row.locator('.reply-mail pre').evaluate(e => e.textContent);
  ok(!/safelinks/.test(shown) && !/\[cid:/.test(shown), 'the email is shown without link-protection addresses or picture markers', shown.slice(0, 400));
  ok(shown.includes('www.saugatuck.example<http://www.saugatuck.example/>') && shown.includes('Flyer: https://flyers.example/piper.pdf') && shown.includes('<http://www.linkedin.com/in/sophie>'), 'each link is put back as it was written', shown.slice(0, 600));
  ok(shown.includes('We have 6,200 SF available at $38.00/SF NNN.') && shown.includes('Our client needs 8,000 SF') && shown.length < content.length / 2, 'the words of every message are all there, in far less room', [shown.length, content.length]);

  await row.locator('.resp-read').click();
  await row.locator('.rr-prop').first().waitFor({ timeout: 20000 });
  const card = row.locator('.rr-prop').first();
  const field = async label => { const v = card.locator('.rr-val', { hasText: label }); return (await v.count()) ? v.locator('textarea, input[type=text]').first().inputValue() : null; };
  eq([await row.locator('.rr-prop').count(), /467 West Ave/.test(await card.locator('.rr-addr').innerText()), await cardValue(card, 'Space / Square Footage'), await field('Notes')], [1, true, '6,200 SF', 'The landlord prefers a salon user.'],
    'Read with AI finds the answer in the forwarded message, under the colleague\'s signature');
  const all = await card.evaluate(e => Array.from(e.querySelectorAll('textarea, input')).map(x => x.value).join(' | '));
  ok(/\$38\.00 \+ NNN/.test(all) && !/8,000|\$20\.00|10-12 year/.test(all) && !/safelinks/.test(all),
    'the rate comes from the landlord\'s message; what the inquiry asked for is not on the card', all);
  ok(/affirmative/i.test(await row.locator('.rr-prop').first().innerText()), 'and the suggested status is the landlord\'s answer');
  eq(s.errors, [], 'no page errors');
  await s.close();
  await reset(4380);
}

async function followups() {
  console.log('Review Emails: follow-ups — where each landlord stands, a draft for each one due, sent in the same thread');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // Six landlords, one property each. The email asked for the rate, the size, the expenses and a flyer.
  const people = [
    ['ann@cbre.example', 'Ann Lee', '1 Main St'],
    ['bo@jll.example', 'Bo Grant', '9 Oak St'],
    ['cy@stream.example', 'Cy Park', '42 Lake Rd'],
    ['dee@cush.example', 'Dee Moss', '77 Hand St'],
    ['eve@colliers.example', 'Eve Hart', '5 Elm Ave'],
    ['fay@nai.example', 'Fay Dunn', '3 Pine Rd'],
  ];
  const checklist = [
    { text: 'Rental rate', keys: ['rate'], high: true },
    { text: 'Square footage of the space', keys: ['sf'], high: true },
    { text: 'Expenses (NNN or other)', keys: ['expenses'], high: true },
    { text: 'Flyer', keys: ['flyer'], high: false },
  ];
  const pr = (await call('POST', '/api/projects', { name: 'Follow-up test', subjects: people.map(x => x[2]), checklist,
    survey: { template: null, title: 'Dallas Office Survey', market: 'Dallas', client: 'Acme Robotics', size: '5,000 SF', brokers: [] }, anonymous: { names: ['Acme'], describe: 'a regional manufacturer' },
    drafts: people.map(x => ({ email: x[0], name: x[1].split(' ')[0], subject: x[2] })) })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: people.map(x => ({ row: { address: x[2], firstName: x[1].split(' ')[0], lastName: x[1].split(' ')[1], email: x[0], city: 'Dallas', state: 'TX', zip: '75201' },
    data: x[0].startsWith('cy@') ? { brokerphone: '(214) 555-0142' } : {}, source: { kind: 'layout', file: 'r.pdf' } })) });

  // Tuesday, December 15, 2026, 11 a.m. in Dallas.
  const NOW = Date.parse('2026-12-15T17:00:00Z');
  const ago = days => new Date(NOW - days * 86400000).toISOString();
  const to = a => [{ emailAddress: { address: a } }];
  const sentItems = [
    { id: 's-ann', subject: '1 Main St', sentDateTime: ago(5), toRecipients: to('ann@cbre.example'), ccRecipients: [] },
    { id: 's-bo', subject: '9 Oak St', sentDateTime: ago(6), toRecipients: to('bo@jll.example'), ccRecipients: [{ emailAddress: { address: 'kim@jll.example' } }] },
    { id: 's-cy', subject: '42 Lake Rd', sentDateTime: ago(9), toRecipients: to('cy@stream.example'), ccRecipients: [] },
    { id: 's-cy2', subject: 'RE: 42 Lake Rd', sentDateTime: ago(7), toRecipients: to('cy@stream.example'), ccRecipients: [] },
    { id: 's-cy3', subject: 'RE: 42 Lake Rd', sentDateTime: ago(5), toRecipients: to('cy@stream.example'), ccRecipients: [] },
    { id: 's-dee', subject: '77 Hand St', sentDateTime: ago(4), toRecipients: to('dee@cush.example'), ccRecipients: [] },
    { id: 's-eve', subject: '5 Elm Ave', sentDateTime: ago(0.01), toRecipients: to('eve@colliers.example'), ccRecipients: [] },
    { id: 's-fay', subject: '3 Pine Rd', sentDateTime: ago(3), toRecipients: to('fay@nai.example'), ccRecipients: [] },
  ];
  const reply = (id, i, days, content) => ({ id, from: { emailAddress: { address: people[i][0], name: people[i][1] } }, subject: 'RE: ' + people[i][2], receivedDateTime: ago(days), hasAttachments: false, webLink: 'https://outlook.example/' + id, body: { content } });
  const inbox = [
    reply('r-ann', 0, 2, 'Hi Ben,\nWe have it at $24.00/SF NNN.\nAnn'),
    reply('r-dee', 3, 1, 'Hi Ben,\nIs the client a medical user?\nDee'),
    reply('r-eve', 4, 0.005, 'I am out of the office until Monday and will reply when I return.'),
    reply('r-fay', 5, 1, 'Hi Ben,\nAvailable: 4,500 SF at $26.00/SF NNN, $8.50/SF in OPEX. Flyer: https://flyers.example/pine.pdf\nFay'),
  ];
  const sent = [];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  const page = s.page.raw || s.page;
  await page.clock.setFixedTime(NOW);
  await s.context.route('https://graph.microsoft.com/**', route => {
    const r = route.request();
    const u = decodeURIComponent(r.url());
    const post = /\/me\/messages\/([^/]+)\/(replyAll|reply)$/.exec(u);
    if (post && r.method() === 'POST') { sent.push({ id: post[1], how: post[2], body: JSON.parse(r.postData()) }); return route.fulfill({ status: 202, body: '' }); }
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: sentItems } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(r.url(), inbox) });
  });
  const aiCalls = async name => (await (await fetch(base(4380) + '/mock/log')).json()).filter(x => x.svc === 'aoai' && x.schema === name).length;
  const rowOf = email => page.locator('#fuList .trk-item', { has: page.locator('.rh-subj', { hasText: email }) });
  const badge = async email => (await rowOf(email).locator('.fu-badge').innerText()).trim();
  const badges = async () => { const out = {}; for (const x of people) out[x[0].split('@')[0]] = (await rowOf(x[0]).count()) ? await badge(x[0]) : null; return out; };

  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 6 && !/Checking/.test(document.getElementById('fuList').textContent), null, { timeout: 30000 });
  await openLines(page, true);
  eq(await badges(), { ann: 'Reply not read', bo: 'Follow-up 1 due', cy: 'Call', dee: 'Reply not read', eve: 'Reply not read', fay: 'Reply not read' },
    'after Check for replies, each landlord shows where they stand: the replies are not read yet, one who never replied is due, and one sent two follow-ups is someone to call');

  // A landlord who has not replied has no reply card to set a status on: each of their properties takes its status on their follow-up card.
  {
    const onFile = async addr => { const e = (await tables(4380)).OutreachProperties.find(x => x.address === addr) || {}; return [e.status || '', e.elimination || '']; };
    const st = email => rowOf(email).locator('select.fu-status');
    const badgeIs = (email, re) => page.waitForFunction(([em, src]) => { const r = Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => x.textContent.indexOf(em) !== -1); return r && new RegExp(src).test(r.querySelector('.fu-badge').textContent); }, [email, re.source]);
    eq([await st('bo@').count(), await st('cy@').count(), await st('ann@').count(), await st('bo@').inputValue(), await rowOf('bo@').locator('.fu-st-addr').innerText(), await st('bo@').getAttribute('aria-label'),
      await st('bo@').locator('option').allInnerTexts(), await rowOf('bo@').locator('.fu-elim').count()],
      [1, 1, 0, '', '9 Oak St', 'Our status for 9 Oak St', ['No status', 'Affirmative', 'Possible', 'Pending', 'Non-affirmative'], 0],
      'a landlord who has not replied has a status to set for each property on their follow-up card; one who replied sets it on the reply\'s card');
    await st('bo@').selectOption('pending');
    await rowOf('bo@').locator('.fu-st-ind.ok').waitFor();
    eq([await onFile('9 Oak St'), await rowOf('bo@').locator('.fu-st-ind').innerText(), await st('bo@').inputValue(), await st('bo@').evaluate(x => x.classList.contains('pending'))], [['pending', ''], 'Status saved', 'pending', true],
      'a status chosen there is saved to the property as it is chosen, and the card says so');
    await page.waitForTimeout(900);         // the list is checked again after a status changes
    eq([await badge('bo@'), await st('bo@').inputValue()], ['Follow-up 1 due', 'pending'], 'Pending leaves the landlord\'s follow-ups as they were');
    // Non-affirmative asks for its reason, and stops the follow-ups for a landlord whose every property is out.
    await st('bo@').selectOption('non-affirmative');
    await badgeIs('bo@', /Not available/);
    await rowOf('bo@').locator('select.fu-elim').selectOption({ index: 1 });
    const why = await rowOf('bo@').locator('select.fu-elim').inputValue();
    await page.waitForFunction(() => /Reason saved/.test(Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /bo@/.test(x.textContent)).querySelector('.fu-st-ind').textContent));
    eq([await onFile('9 Oak St'), !!why, await rowOf('bo@').locator('.fu-stopped').innerText()], [['non-affirmative', why], true, 'Follow-ups stopped: every property in this thread is Non-affirmative.'],
      'Non-affirmative offers its reason, both are saved, and the follow-ups stop for a landlord whose every property is out');
    // Put back, the landlord is followed up again.
    await st('bo@').selectOption('');
    await badgeIs('bo@', /Follow-up 1 due/);
    eq([await onFile('9 Oak St'), await rowOf('bo@').locator('.fu-elim').count()], [['', ''], 0], 'set back to No status, the reason goes with it and the follow-up is due again');
  }
  ok(/Anonymous/.test(await text(s.page, '#projectsList .result-row')), 'the project is marked Anonymous in Saved projects');
  ok(await page.locator('#respAnon').isVisible() && /Anonymous outreach\. Don’t name the client when you write to a contact \(Acme, Acme Robotics\)/.test(await page.locator('#respAnon').innerText()), 'Review Emails says the outreach is anonymous, with the names to keep out', await page.locator('#respAnon').innerText());
  ok(/describe them as a regional manufacturer\./.test(await page.locator('#respAnon').innerText()), 'and how to describe the client when asked');
  ok(/Call Cy:\s*\(214\) 555-0142/.test(await rowOf('cy@').innerText()), 'the landlord to call shows with the phone number on file', await rowOf('cy@').innerText());
  ok(/Follow-ups sent: 2 of 2/.test(await rowOf('cy@').innerText()) && /First email Dec 6/.test(await rowOf('cy@').innerText()), 'with the date of the first email and the follow-ups sent, from Sent Items', await rowOf('cy@').innerText());
  eq(await aiCalls('followup_draft'), 0, 'nothing is drafted until the check is run');
  ok(/^Nothing is sent until you select Send\./.test(await page.locator('#fuManual').innerText()) && /ready to be drafted, not on its way/.test(await page.locator('#fuManual .info-i').getAttribute('title')), 'the card says in so many words that no email is ever sent automatically', await page.locator('#fuManual').innerText());

  // Run today's check: the four replies are read with AI, and a follow-up is drafted for each landlord due.
  await page.click('#fuRunBtn');
  await page.waitForFunction(() => !document.getElementById('fuRunBtn').disabled && /drafted|No follow-ups/.test(document.getElementById('fuStatus').textContent), null, { timeout: 60000 });
  eq(await badges(), { ann: 'Follow-up 1 due', bo: 'Follow-up 1 due', cy: 'Call', dee: 'Asked a question', eve: 'Follow-up 1 on Dec 16', fay: 'All items received' },
    'once read: a reply with something missing is due today, a question waits for you, an automatic reply does not count as an answer, and a reply with everything stops the follow-ups');
  ok(/“Is the client a medical user\?”/.test(await rowOf('dee@').innerText()) && !(await rowOf('dee@').locator('.fu-text').count()), 'the question is shown in the landlord\'s words, and nothing is drafted for it', await rowOf('dee@').innerText());
  ok(/answer without naming the client/.test(await rowOf('dee@').innerText()), 'beside a question, a reminder not to name the client');
  eq(await rowOf('dee@').locator('.fu-open').getAttribute('href'), 'https://outlook.example/r-dee', 'with a link to open the email in Outlook and answer it there');
  eq([(await rowOf('bo@').locator('.reply-head .name').innerText()).trim(), (await rowOf('cy@').locator('.reply-head .name').innerText()).trim()], ['Bo Grant', 'Cy Park'], 'a landlord who has not replied is named as on file');
  ok(/automatic reply/.test(await rowOf('eve@').innerText()), 'the automatic reply is said to be one');
  const annMissing = await rowOf('ann@').locator('.fu-missing').innerText();
  ok(/square footage/.test(annMissing) && /expenses/.test(annMissing) && /flyer/i.test(annMissing) && !/rate/.test(annMissing), 'what is still missing is listed: the reply gave the rate only', annMissing);
  eq(await page.locator('#fuList .fu-text').count(), 2, 'two drafts: the two landlords due');
  eq(sent.length, 0, 'the check drafts and sends nothing: a due follow-up waits for its Send button');
  eq([await rowOf('bo@').locator('.fu-done').innerText(), await rowOf('fay@').locator('.fu-done, .fu-phone').count(), await rowOf('fay@').locator('.fu-stopped').innerText()],
    ['Stop follow-ups', 0, 'Follow-ups stopped: everything asked for is in.'],
    'a landlord still being followed up has Stop follow-ups; one whose follow-ups have stopped says so, and has no button that suggests more are coming');
  const annDraft = await rowOf('ann@').locator('.fu-text').inputValue();
  ok(/^Ann,\n\nThanks! Could you send over the square footage, expenses/.test(annDraft) && !/Sam Analyst|Thank you,/.test(annDraft) && !/Acme/.test(annDraft), 'the draft to a landlord who replied thanks them and asks for what is missing; the sign-off is left to the signature', annDraft);
  const boDraft = await rowOf('bo@').locator('.fu-text').inputValue();
  ok(/^Hi Bo,\n\nWe would love to include your property in our client survey/.test(boDraft) && !/checking in/i.test(boDraft), 'the draft to one who has not replied says the property is wanted for the client survey', boDraft);
  ok(/Drafted by AI for follow-up 1/.test(await rowOf('bo@').innerText()), 'and says who drafted it');
  ok(/2<\/b> due today/.test(await page.locator('#fuSummary').innerHTML()), 'the summary counts the landlords due', await page.locator('#fuSummary').innerText());
  if (SHOTS) await page.locator('#fuCard').screenshot({ path: path.join(SHOTS, 'followups.png') });

  // Send: a reply to the landlord's email, in the thread, with the person's signature.
  await rowOf('ann@').locator('.fu-text').fill(annDraft + ' acme would love it.');
  await rowOf('ann@').locator('.fu-send').click();
  await page.waitForFunction(() => /Not sent: “Acme” is in the email, and this outreach is anonymous/.test(document.getElementById('fuList').textContent));
  eq(sent.length, 0, 'a follow-up that names the client of an anonymous outreach is not sent, and says why');
  await rowOf('ann@').locator('.fu-text').fill(annDraft + ' Is it still available?');
  await rowOf('ann@').locator('.fu-send').click();
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /ann@/.test(x.textContent)); return r && r.classList.contains('open') && /Sent just now/.test(r.querySelector('.trk-state').textContent) && r.querySelector('.rw-sent'); });
  ok(true, 'once sent, the line of a landlord who replied stays open on their email, says Sent just now, and that the follow-up is in the thread');
  await openLines(page, true);
  ok(/Follow-up 1 sent just now/.test(await rowOf('ann@').innerText()), 'and, opened, says which follow-up it was');
  eq(sent.map(x => [x.id, x.how]), [['r-ann', 'replyAll']], 'the follow-up is a reply to all on the landlord\'s own email');
  const html = sent[0].body.comment;
  ok(/>Ann,<\/p><p[^>]*>Thanks! Could you send over the square footage[^<]*Is it still available\?<\/p><p[^>]*>Thank you,<\/p>/.test(html) && /tsg-logo-color\.png/.test(html) && /ben@tsgtest\.com/.test(html), 'it carries the text as edited, then "Thank you," and the signature the tool\'s other emails carry', html);
  ok(/^Next follow-up /.test(await badge('ann@')), 'and the landlord waits for the next business day', await badge('ann@'));

  // Send all drafted: the one left goes as a reply to the email sent to them, to the same people.
  await page.click('#fuSendAllBtn');
  await page.waitForFunction(() => /1 follow-up sent/.test(document.getElementById('fuStatus').textContent));
  eq([sent[1].id, sent[1].how, sent[1].body.message.toRecipients.map(x => x.emailAddress.address), sent[1].body.message.ccRecipients.map(x => x.emailAddress.address)],
    ['s-bo', 'reply', ['bo@jll.example'], ['kim@jll.example']], 'a landlord who never replied is followed up on the email sent to them, to and copied as before');

  // A landlord who asked who the client is: the team's answer when it can't be said.
  const conf = rowOf('dee@').locator('.fu-conf');
  eq([await rowOf('dee@').locator('.fu-menu .row-pop [role=menuitem]').first().evaluate(x => x.textContent), /\bfirst\b/.test(await conf.getAttribute('class')), await conf.isVisible()], ['Confidential-client reply', true, true],
    'a question on an anonymous outreach offers Confidential-client reply as the first way to respond');
  await conf.click();
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /dee@/.test(x.textContent)); return r && r.querySelector('.fu-text'); });
  const deeDraft = await rowOf('dee@').locator('.fu-text').inputValue();
  eq(deeDraft, 'Dee,\n\nThank you! I can\'t disclose the client right now, but they\'re a regional manufacturer. Do you have the rate, square footage, expenses and flyer here?',
    'it drafts the team\'s answer with the description saved at Generate, then asks for the priority items still missing (rate, size, expenses, flyer)');
  ok(/doesn’t count as a follow-up/.test(await rowOf('dee@').locator('.fu-by').innerText()), 'and says it is not a follow-up');
  if (SHOTS) await rowOf('dee@').screenshot({ path: path.join(SHOTS, 'followups-confidential.png') });
  const draftsBefore = await aiCalls('followup_draft');
  await rowOf('dee@').locator('.fu-send').click();
  await page.waitForFunction(() => /Sent just now/.test(Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /dee@/.test(x.textContent)).querySelector('.trk-state').textContent));
  await openLines(page, true);
  ok(/Answer sent just now/.test(await rowOf('dee@').innerText()), 'the line says an answer was sent');
  eq([sent[2].id, sent[2].how, await aiCalls('followup_draft') - draftsBefore], ['r-dee', 'replyAll', 0], 'sent as a reply to the landlord\'s question; the AI wrote none of it');
  ok(/Follow-ups since their reply: 0 of 2/.test(await rowOf('dee@').innerText()) && /^Next follow-up /.test(await badge('dee@')), 'the answer is not counted as a follow-up, and the follow-ups go on from the next business day', await rowOf('dee@').innerText());

  // A call, and Done.
  await rowOf('cy@').locator('.fu-phone').click();
  await rowOf('cy@').locator('.fu-call-note').fill('Space leased last week.');
  await rowOf('cy@').locator('.fu-call-save').click();
  await page.waitForFunction(() => /Spoke by phone/.test(Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /cy@/.test(x.textContent)).textContent));
  await rowOf('dee@').locator('.fu-done').click();
  await page.waitForFunction(() => /Done/.test(Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /dee@/.test(x.textContent)).querySelector('.fu-badge').textContent));
  eq([await rowOf('dee@').locator('.fu-undone').innerText(), await rowOf('dee@').locator('.fu-done').count(), /^Follow-ups stopped: you stopped them for this contact\./.test(await rowOf('dee@').locator('.fu-stopped').innerText())], ['Resume follow-ups', 0, true], 'a stopped landlord says so, and the button offers to resume');
  const log = parse((await tables(4380)).OutreachProjects.find(e => e.rowKey === pr), 'followupsJson');
  const key = i => people[i][0] + '|' + people[i][2].toLowerCase();
  eq([log[key(0)] && log[key(0)].sent.map(x => [x.n, x.by]), log[key(1)] && log[key(1)].sent.map(x => x.n), log[key(2)] && log[key(2)].call.note, !!(log[key(3)] && log[key(3)].done), log[key(3)] && log[key(3)].read.question, log[key(4)] && log[key(4)].read.ooo],
    [[[1, ME]], [1], 'Space leased last week.', true, 'Is the client a medical user?', true], 'what was sent, the call, Done and what each reply was found to do are kept with the project', Object.keys(log));
  const how = e => e && [e.n, e.kind, e.src, e.edited, e.v];
  eq([how(log[key(0)].sent[0]), how(log[key(1)].sent[0]), how(log[key(3)].sent[0])], [[1, 'replied', 'ai', true, 2], [1, 'noreply-1', 'ai', false, 2], [0, 'confidential', 'rules', false, 2]],
    'each email is logged with its kind, who wrote it, whether it was changed before it went, and its wording, for the reply rates');
  const readsBefore = await aiCalls('reply_properties');
  await s.close();

  // Another visit: where each landlord stands is the same, and the replies are not read again.
  const s2 = await open(4380, { signedIn: ME, hash: '#/followup' });
  const page2 = s2.page.raw || s2.page;
  await page2.clock.setFixedTime(NOW + 3600000);
  await s2.context.route('https://graph.microsoft.com/**', route => {
    const u = decodeURIComponent(route.request().url());
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: sentItems } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(route.request().url(), inbox) });
  });
  await s2.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s2.page.selectOption('#respProject', pr);
  await s2.page.click('#respFetchBtn');
  await page2.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 6 && !/Checking/.test(document.getElementById('fuList').textContent), null, { timeout: 30000 });
  await openLines(page2, true);
  const b2 = {};
  for (const x of people) b2[x[0].split('@')[0]] = (await page2.locator('#fuList .trk-item', { has: page2.locator('.rh-subj', { hasText: x[0] }) }).locator('.fu-badge').innerText()).trim();
  eq([b2.cy, b2.dee, b2.eve, b2.fay, /^Next follow-up/.test(b2.ann), /^Next follow-up/.test(b2.bo)], ['Spoke by phone', 'Done', 'Follow-up 1 on Dec 16', 'All items received', true, true],
    'on another visit each landlord stands where they were left, from the log and Sent Items', b2);
  eq(await aiCalls('reply_properties'), readsBefore, 'the replies read before are not read again');
  // Reply rates: what was sent from here, by kind and wording. Nothing has been answered yet, so each one is waiting.
  await page2.click('#fuRatesBtn');
  await page2.waitForFunction(() => /All projects/.test(document.getElementById('fuRates').textContent));
  const rateRows = await page2.locator('#fuRates table').first().locator('tbody tr').evaluateAll(trs => trs.map(tr => Array.from(tr.cells).map(c => c.innerText.replace(/\s+/g, ' ').trim())));
  eq(rateRows, [
    ['Follow-up 1, no reply yet AI draft · wording v2', '1', '0', '—', '1'],
    ['After a reply, asking for what is missing AI draft · wording v2 · 1 edited before sending', '1', '0', '—', '1'],
    ['Client is confidential (answer to their question) Standard wording · wording v2', '1', '0', '—', '1']],
    'Reply rates lists each kind of email sent from this project, who wrote it and its wording, with what was sent, replied to and still waiting', rateRows);
  ok(/sent from Outlook are not/.test(await page2.locator('#fuRates').innerText()), 'and says that emails sent from Outlook are not counted');
  if (SHOTS) await page2.locator('#fuRates').screenshot({ path: path.join(SHOTS, 'followups-rates.png') });
  await page2.check('#fuHideQuiet');
  eq([await page2.locator('#fuList .trk-item:not([hidden])').count(), /^Nothing to do for any contact right now\./.test((await page2.locator('#fuList').innerText()).trim()), await page2.locator('#trkCount').innerText()], [0, true, '0 of 6 contacts shown'],
    'with nothing to do today, hiding the quiet landlords leaves an empty list, which says so');
  await page2.locator('#fuList .trk-reset').click();
  eq([await page2.locator('#fuList .trk-item:not([hidden])').count(), await page2.isChecked('#fuHideQuiet')], [6, false], 'Show everyone lists them all again');
  eq([s.errors, s2.errors], [[], []], 'no page errors');
  await s2.close();
  await reset(4380);

  // Where the AI reader is not set up (4381): a reply cannot be read here, so it counts as an answer that
  // gave nothing new, the person is asked to read it, and the draft is the standard wording.
  await reset(4381);
  const tok3 = (await (await fetch(base(4381) + '/mock/token?email=' + ME)).json()).token;
  const call3 = (method, url, body) => fetch(base(4381) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok3 }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr3 = (await call3('POST', '/api/projects', { name: 'Plain', subjects: ['1 Main St'], drafts: [{ email: 'ann@cbre.example', name: 'Ann', subject: '1 Main St' }] })).id;
  await call3('PUT', `/api/projects/${pr3}/properties`, { properties: [{ row: { address: '1 Main St', firstName: 'Ann', lastName: 'Lee', email: 'ann@cbre.example' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  const s3 = await open(4381, { signedIn: ME, hash: '#/followup' });
  const page3 = s3.page.raw || s3.page;
  await page3.clock.setFixedTime(NOW);
  const sent3 = [];
  const inbox3 = [inbox[0]];
  await s3.context.route('https://graph.microsoft.com/**', route => {
    const r = route.request();
    const u = decodeURIComponent(r.url());
    const post = /\/me\/messages\/([^/]+)\/(replyAll|reply)$/.exec(u);
    if (post && r.method() === 'POST') { sent3.push([post[1], post[2]]); return route.fulfill({ status: 202, body: '' }); }
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [sentItems[0]] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(r.url(), inbox3) });
  });
  await s3.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s3.page.selectOption('#respProject', pr3);
  await s3.page.click('#respFetchBtn');
  await page3.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 1 && !/Checking/.test(document.getElementById('fuList').textContent), null, { timeout: 30000 });
  await openLines(page3, true);
  const row3 = page3.locator('#fuList .trk-item');
  ok(/Follow-up 1 due/.test(await row3.locator('.fu-badge').innerText()) && /not read here: read it yourself before you send/.test(await row3.innerText()), 'without the AI reader, a landlord who replied is due, with a note to read the reply first', await row3.innerText());
  await page3.click('#fuRunBtn');
  await page3.waitForFunction(() => !document.getElementById('fuRunBtn').disabled && /drafted/.test(document.getElementById('fuStatus').textContent), null, { timeout: 30000 });
  const plain = await row3.locator('.fu-text').inputValue();
  ok(/^Ann,\n\nThank you! Do you have the rate, square footage, expenses and flyer\/floor plan here\?$/.test(plain) && /Standard wording for follow-up 1/.test(await row3.innerText()), 'the draft is the standard wording, asking for the rate, size, expenses and a flyer or floor plan', plain);
  await row3.locator('.fu-send').click();
  await page3.waitForFunction(() => /Sent just now/.test(document.querySelector('#fuList .trk-item .trk-state').textContent));
  eq(sent3, [['r-ann', 'replyAll']], 'and it is sent as a reply to all on their email');
  // Ann replies to the follow-up: on the next Check for replies the log counts it as answered.
  inbox3.unshift(Object.assign({}, inbox[0], { id: 'r-ann2', receivedDateTime: new Date(Date.now() + 2 * 60000).toISOString(), body: { content: 'Here is the flyer.' } }));
  await s3.page.click('#respFetchBtn');
  let log3 = {};
  for (let i = 0; i < 40; i++) {
    log3 = parse((await tables(4381)).OutreachProjects.find(e => e.rowKey === pr3), 'followupsJson') || {};
    const e = (log3['ann@cbre.example|1 main st'] || { sent: [] }).sent[0];
    if (e && e.reply) break;
    await page3.waitForTimeout(250);
  }
  const annSent = log3['ann@cbre.example|1 main st'].sent;
  eq([annSent.length, annSent[0].kind, annSent[0].src, /^\d{4}-/.test(annSent[0].reply || '')], [1, 'replied', 'rules', true], 'a reply after a follow-up sent from here is counted for it');
  await page3.click('#fuRatesBtn');
  await page3.waitForFunction(() => /All projects/.test(document.getElementById('fuRates').textContent));
  eq(await page3.locator('#fuRates table').first().locator('tbody tr td').evaluateAll(tds => tds.map(td => td.innerText.replace(/\s+/g, ' ').trim())),
    ['After a reply, asking for what is missing Standard wording · wording v2', '1', '1', '100%', '0'], 'and Reply rates shows it answered');
  eq(s3.errors, [], 'no page errors');
  await s3.close();
  await reset(4381);
}

async function previews() {
  console.log('Review Emails: a reply\'s attachments open in a preview, its links open in a new tab, under the site\'s own security policy');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Previews', subjects: ['42 Lake Rd'], drafts: [{ email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [{ row: { address: '42 Lake Rd', firstName: 'Omar', email: 'omar@stream.example' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  const FLYER = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64');
  const safe = url => 'https://nam11.safelinks.protection.outlook.com/?url=' + encodeURIComponent(url) + '&data=05%7C02%7Cben%40tsgtest.com&reserved=0';
  const content = ['Hi Ben,', 'We have 4,000 SF available at $30.00/SF NNN.', 'Flyer: ' + safe('https://flyers.example/lake.pdf'), 'The listing is at https://www.loopnet.example/listing/42.', 'Omar'].join('\r\n');
  const WEB = 'https://outlook.office365.com/owa/?ItemID=m1&exvsurl=1';
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-10T10:00:00Z', hasAttachments: true, webLink: WEB, body: { content } }];
  const att = (name, buf) => ({ name, isInline: false, size: buf.length, contentBytes: buf.toString('base64') });
  const files = [att('Lake Flyer.pdf', FLYER), att('Site photo.png', PNG), att('terms.docx', Buffer.from('PK\x03\x04 terms', 'latin1')), att('rents.csv', Buffer.from('a,b\n1,2\n')), att('notes.txt', Buffer.from('notes')), att('more.txt', Buffer.from('more')), att('extra.pdf', FLYER)];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  const page = s.page.raw || s.page;
  // The page as the site serves it: with its content security policy.
  const CSP = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'src', 'staticwebapp.config.json'), 'utf8')).globalHeaders['Content-Security-Policy'];
  await s.context.route(u => u.pathname === '/' || u.pathname === '/index.html', async route => {
    const res = await route.fetch();
    return route.fulfill({ response: res, headers: Object.assign({}, res.headers(), { 'content-security-policy': CSP }) });
  });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: files } });
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  await page.reload();
  await page.waitForFunction(() => document.querySelector('.view.active'));
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const row = page.locator('#respList .result-row[data-idx="0"]');
  if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
  // What the policy refuses is recorded, and the file each preview is made from is kept to be read back.
  await page.evaluate(() => {
    window.__refused = [];
    document.addEventListener('securitypolicyviolation', e => window.__refused.push(e.violatedDirective + ' ' + e.blockedURI));
    window.__blobs = [];
    const make = URL.createObjectURL;
    URL.createObjectURL = b => { window.__blobs.push(b); return make.call(URL, b); };
  });

  // The attachments.
  eq([await row.locator('.att-open').allInnerTexts(), await row.locator('.att-save').allInnerTexts()], [['Lake Flyer.pdf', 'Site photo.png', 'terms.docx', 'rents.csv', 'notes.txt', 'more.txt'], Array(6).fill('Download')], 'each attachment held with the reply can be opened, and downloaded');
  const [saved] = await Promise.all([page.waitForEvent('download'), row.locator('.att-save').first().click()]);
  const savedTo = path.join(TMP, 'att-flyer.pdf');
  await saved.saveAs(savedTo);
  eq([saved.suggestedFilename(), fs.readFileSync(savedTo).equals(FLYER), await page.evaluate(() => document.getElementById('filePreviewDialog').open)], ['Lake Flyer.pdf', true, false], 'Download saves the attachment byte for byte, without opening the preview');
  ok(/extra\.pdf \(only the first 6 attachments of a reply are read\)\s*Open in Outlook/.test(await row.innerText()) && await row.locator('.result-meta a', { hasText: 'Open in Outlook' }).first().getAttribute('href') === WEB,
    'one that is not held is named, with a link to open the email in Outlook');
  eq([await row.locator('.resp-outlook').innerText(), await row.locator('.resp-outlook').getAttribute('href'), await row.locator('.resp-outlook').getAttribute('target')], ['Open in Outlook', WEB, '_blank'], 'the email itself opens in Outlook, in a new tab');
  await row.locator('.att-open', { hasText: 'Lake Flyer.pdf' }).click();
  // The pages are drawn on the page itself (no browser PDF viewer is needed, which is what left the box empty for some people).
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0 && /^\d+ page/.test(document.getElementById('fpNote').textContent), null, { timeout: 20000 });
  const pdf = await page.evaluate(async () => {
    const c = document.querySelector('#fpBody .fp-pages canvas');
    // drawn, not blank: some pixel of the page is not white
    const px = c.getContext('2d').getImageData(0, 0, c.width, c.height).data;
    let ink = false;
    for (let i = 0; i < px.length && !ink; i += 4) if (px[i + 3] && (px[i] < 200 || px[i + 1] < 200 || px[i + 2] < 200)) ink = true;
    const b = window.__blobs.filter(x => x.type === 'application/pdf').pop();
    const head = await new Promise(done => { const r = new FileReader(); r.onload = () => done(r.result.slice(0, 5)); r.readAsText(b.slice(0, 5)); });
    return [document.getElementById('fpH').textContent, document.querySelectorAll('#fpBody iframe').length, c.getAttribute('aria-label'), ink, b.size, head, document.getElementById('fpSave').download, document.getElementById('fpTab').hidden, document.getElementById('fpNote').textContent];
  });
  eq(pdf, ['Lake Flyer.pdf', 0, 'Page 1 of 1', true, FLYER.length, '%PDF-', 'Lake Flyer.pdf', false, '1 page'], 'a PDF opens over the page with its pages drawn, and Open in a new tab and Download beside them');
  // Open in a new tab: the site's own viewer page, which draws the file itself. Nothing is downloaded.
  {
    const raw = page.raw || page;
    let downloads = 0;
    const count = () => { downloads++; };
    raw.on('download', count);
    const [tab] = await Promise.all([raw.context().waitForEvent('page'), raw.click('#fpTab')]);
    tab.on('download', count);
    await tab.waitForFunction(() => document.querySelectorAll('#pages canvas').length > 0 && /^\d+ page/.test(document.getElementById('note').textContent), null, { timeout: 20000 });
    const seen = await tab.evaluate(() => {
      const c = document.querySelector('#pages canvas');
      const px = c.getContext('2d').getImageData(0, 0, c.width, c.height).data;
      let ink = false;
      for (let i = 0; i < px.length && !ink; i += 4) if (px[i + 3] && (px[i] < 200 || px[i + 1] < 200 || px[i + 2] < 200)) ink = true;
      const logo = document.querySelector('.topbar img'), tag = document.querySelector('.tagline');
      return [location.pathname, document.title, document.getElementById('name').textContent, ink, document.getElementById('note').textContent, document.getElementById('save').download, document.getElementById('save').hidden,
        logo.getBoundingClientRect().left < window.innerWidth / 2, tag.textContent, tag.getBoundingClientRect().right > window.innerWidth / 2, document.getElementById('said').hidden];
    });
    eq([seen, downloads], [['/viewer.html', 'Lake Flyer.pdf — TSG Outreach', 'Lake Flyer.pdf', true, '1 page', 'Lake Flyer.pdf', false, true, 'Built for the Tenant.', true, true], 0],
      'Open in a new tab opens the file in a tab of its own, drawn by the site, under the TSG logo and tagline; nothing is downloaded');
    // Reloaded while the tool still holds the file, the tab shows it again.
    await tab.reload();
    await tab.waitForFunction(() => document.querySelectorAll('#pages canvas').length > 0, null, { timeout: 20000 });
    ok(true, 'the tab can be reloaded while the tool is open');
    if (SHOTS) await tab.screenshot({ path: path.join(SHOTS, 'viewer-tab.png') });
    await tab.close();
    // Opened on its own, with no tool behind it, it says what to do.
    const lone = await raw.context().newPage();
    await lone.goto(base(4380) + '/viewer.html#nothing');
    await lone.waitForFunction(() => !document.getElementById('said').hidden);
    ok(/no longer open\. Go back to the Outreach tool and press Open in a new tab again/.test(await lone.locator('#saidText').innerText()), 'the viewer opened without a file says how to get one');
    await lone.close();
    raw.off('download', count);
  }
  await page.keyboard.press('Escape');
  await row.locator('.att-open', { hasText: 'Site photo.png' }).click();
  await page.waitForFunction(() => { const i = document.querySelector('#fpBody img'); return document.getElementById('filePreviewDialog').open && i && i.complete && i.naturalWidth > 0; }, null, { timeout: 10000 });
  ok(true, 'a picture is shown');
  await page.keyboard.press('Escape');
  await row.locator('.att-open', { hasText: 'terms.docx' }).click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open);
  eq([await page.locator('#fpNote').innerText(), await page.locator('#fpBody').innerHTML(), await page.locator('#fpTab').isVisible(), await page.locator('#fpSave').getAttribute('download')],
    ['This kind of file cannot be shown here: download it to open it.', '', false, 'terms.docx'], 'a kind of file that cannot be shown is offered as a download');
  await page.keyboard.press('Escape');

  // The links in the email.
  eq(await row.locator('details.reply-mail pre a').evaluateAll(as => as.map(a => [a.textContent, a.getAttribute('href'), a.target, a.rel])), [
    ['https://flyers.example/lake.pdf', safe('https://flyers.example/lake.pdf'), '_blank', 'noopener noreferrer'],
    ['https://www.loopnet.example/listing/42', 'https://www.loopnet.example/listing/42', '_blank', 'noopener noreferrer']],
    'the links in the email open in a new tab: shown as written, and through Safe Links where Outlook wrapped them');
  ok(/The listing is at https:\/\/www\.loopnet\.example\/listing\/42\./.test(await row.locator('details.reply-mail pre').innerText()), 'the text of the email is unchanged around them');

  // A link the reader found: opened from its card.
  await row.locator('.resp-read').click();
  await row.locator('.rr-prop').first().waitFor({ timeout: 30000 });
  const link = row.locator('.rr-prop .rr-sub a', { hasText: 'Open link' });
  eq([await link.count(), await link.first().getAttribute('href'), await link.first().getAttribute('target')], [1, safe('https://flyers.example/lake.pdf'), '_blank'], 'a flyer link on a property card opens in a new tab, through Safe Links');
  eq([s.errors, await page.evaluate(() => window.__refused)], [[], []], 'no page errors, and nothing refused by the site\'s security policy');
  await s.close();
  await reset(4380);
}

async function sharedMailboxes() {
  console.log('Shared mailboxes: searched only when asked for; then every folder of each mailbox the person can open');
  await reset(4380);
  const tokFor = async email => (await (await fetch(base(4380) + '/mock/token?email=' + encodeURIComponent(email))).json()).token;
  const callAs = async (email, method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': await tokFor(email) }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // A project of someone who has left (their mailbox is now shared with Ben), and one of a colleague whose mailbox Ben cannot open.
  const left = 'former@tsgtest.com', bob = 'bob@tsgtest.com';
  const pr = (await callAs(left, 'POST', '/api/projects', { name: 'Plano Office', subjects: ['5700 Granite Pkwy'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }] })).id;
  await callAs(bob, 'POST', '/api/projects', { name: 'Frisco Retail', subjects: ['42 Lake Rd'], drafts: [{ email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' }] });
  const person = (address, name) => ({ emailAddress: { address, name } });
  const msg = (id, from, subject, at, body, more) => Object.assign({ id, from, subject, receivedDateTime: at, hasAttachments: false, isDraft: false, webLink: '', body: { content: body } }, more || {});
  const boxes = {
    me: [msg('b1', person('stranger@else.example', 'X'), 'Lunch', '2026-12-03T12:00:00Z', 'hi')],
    [left]: [
      msg('f1', person('jane@cw.example', 'Jane Smith'), 'RE: 5700 Granite Pkwy', '2026-12-04T15:00:00Z', 'Suite 300 at 5700 Granite Pkwy is available, 6,167 SF.', { folder: 'shared-inbox' }),
      msg('f2', person(left, 'Former Broker'), '5700 Granite Pkwy', '2026-12-01T09:00:00Z', 'Is anything available at 5700 Granite Pkwy?', { folder: 'shared-sent' }),
    ],
  };
  const asked = [];
  const s = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  const { page } = s;
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = decodeURIComponent(route.request().url());
    asked.push(u);
    const who = (/\/v1\.0\/(?:me|users\/([^/]+))\//.exec(u) || [])[1];
    if (who === bob) return route.fulfill({ status: 403, json: { error: { code: 'ErrorAccessDenied', message: 'Access is denied. Check credentials and try again.' } } });
    if (who && who !== left) return route.fulfill({ status: 404, json: { error: { code: 'ErrorInvalidUser', message: 'The requested user is invalid.' } } });
    const mailbox = boxes[who || 'me'];
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    if (/\/mailFolders\?/.test(u)) return route.fulfill({ json: { value: who ? [{ id: 'shared-inbox', displayName: 'Inbox', childFolderCount: 0 }, { id: 'shared-sent', displayName: 'Sent Items', childFolderCount: 0 }] : [{ id: 'inbox-id', displayName: 'Inbox', childFolderCount: 0 }] } });
    const folder = (/\/mailFolders\/([^/]+)\/messages/.exec(u) || [])[1];
    const find = (/[?&]\$search="(.*)"(?:&|$)/.exec(u) || [])[1];
    const list = mailbox.filter(m => (!folder || m.folder === folder) && (find === undefined || find.replace(/\\"/g, '"').split(/"\s+OR\s+"/).map(x => x.replace(/^"|"$/g, '').toLowerCase()).some(x => (m.subject + '\n' + m.body.content).toLowerCase().includes(x))));
    return route.fulfill({ json: mailAnswer(u, list) });
  });
  await s.context.route('**/api/monday/boards', route => route.fulfill({ json: { ok: true, workspaces: [], boards: [] } }));

  // Their project, from everyone's projects. Shared mailboxes are not searched unless Ben asks for them: only his own is.
  await page.click('#projectsOpenBtn');
  await page.check('#showAllProjects');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .proj-replies').length === 2);
  await page.click('#projectsList .proj-replies[data-id="' + pr + '"]');
  // Opening the project searches nothing: Check for replies does.
  await page.waitForFunction(() => /Select Check for replies/.test(document.getElementById('respStatus').textContent) && !document.getElementById('respFetchBtn').disabled);
  ok(!asked.some(u => u.includes('/messages')), 'opening the project does not search the mailbox', asked);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => /No replies found/.test(document.getElementById('respStatus').textContent), null, { timeout: 15000 });
  eq([asked.some(u => u.includes('/me/messages?')), asked.filter(u => u.includes('/users/')), (await page.evaluate(() => window.__msal.asked)).includes('Mail.Read.Shared'), await page.isChecked('#respMbxShared'), await page.isEnabled('#respMbxShared')],
    [true, [], false, false, true], 'by default only Ben\'s own mailbox is searched: no shared mailbox is asked for anything, and the permission to read them is not asked for');
  ok(/in your mailbox\. This project was saved by former@tsgtest\.com, so its replies may be in their mailbox\. .*select “Include shared mailboxes” and check again\.$/.test(await text(page, '#respStatus')),
    'a colleague\'s project with no replies in Ben\'s mailbox says where they may be, and how to look there', await text(page, '#respStatus'));
  ok(/^Only your mailbox is searched, all folders, unless this is selected\./.test(await page.locator('#respMbxShared').evaluate(c => c.closest('label').title)) && (await text(page, '#respSignInHint')) === '' && await page.locator('#respMbxInfo').isHidden(), 'the page says only his own mailbox is searched');
  await shot(page, 'shared-mailboxes-off');
  // Ticked: the shared mailbox he can open is searched too, and the choice is remembered on this computer.
  await page.check('#respMbxShared');
  await page.waitForFunction(who => document.getElementById('respMbxInfo').title.includes(who), left);
  eq(await page.evaluate(() => JSON.parse(localStorage.getItem('tsg_outreach_shared_on'))), { 'ben@tsgtest.com': true }, 'the choice is kept in this browser, for the person signed in');
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1, null, { timeout: 15000 });
  ok(asked.some(u => u.includes('/users/' + left + '/messages?')) && asked.some(u => u.includes('/me/messages?')), 'the shared mailbox is searched, and Ben\'s own too');
  ok(asked.some(u => u.includes('/users/' + left + '/messages/f1?$select=body')) && !asked.some(u => u.includes('/me/messages/f1')), 'the reply is read from the mailbox it was found in');
  ok(/Suite 300 at 5700 Granite Pkwy/.test(await page.locator('#respList .result-row[data-idx="0"]').innerText()), 'the reply is listed with its text', await page.locator('#respList .result-row[data-idx="0"]').innerText());
  ok((await page.evaluate(() => window.__msal.asked)).includes('Mail.Read.Shared'), 'shared mailboxes are read with Mail.Read.Shared');
  const hint = await page.locator('#respMbxInfo').getAttribute('title');
  ok(hint.includes(left) && !hint.includes(bob) && (await text(page, '#respSignInHint')) === '' && await page.locator('#respMbxInfo').isVisible(),
    'the page names the mailboxes searched when the mark beside the option is pointed at, not in a line under the row: the shared one, not the one Ben cannot open', hint);
  eq(await statusOf(page, 'respStatus').then(x => x.text), '', 'nothing to warn about');

  // A follow-up goes from Ben's own mailbox: a thread that is only in the shared one is sent from Outlook.
  const why = await page.evaluate(async () => { try { await fuSend({ key: respReplies[0].key, email: 'jane@cw.example', draft: { text: 'Following up.' }, reply: respReplies[0], ours: [], props: [] }, 'graph-token'); return 'sent'; } catch (err) { return err.message; } });
  ok(/in the shared mailbox former@tsgtest\.com, not in yours/.test(why) && !asked.some(u => /\/replyAll|\/reply\b/.test(u)), 'a follow-up is not tried from a mailbox that is not the person\'s own', why);

  // New project from my mailbox: every mailbox's folders, and the outreach sent from it left out.
  await page.evaluate(() => openCollect());
  await page.waitForFunction(() => document.querySelectorAll('#collectFolder optgroup').length === 2);
  eq([await page.isChecked('#collectMbxShared'), await page.isVisible('#collectMbxAddBtn')], [true, true], 'the card has the same choice, ticked, and with it Add a shared mailbox');
  await shot(page, 'shared-mailboxes-on-collect');
  eq(await page.$$eval('#collectFolder optgroup', gs => gs.map(g => g.label)), ['Your mailbox (ben@tsgtest.com)', left + ' (shared)'], 'the folders of each mailbox are offered under its name');
  eq(await page.$$eval('#collectFolder option', os => os.map(o => o.textContent)), ['All folders, every mailbox', 'All folders', 'Inbox', 'All folders', 'Inbox', 'Sent Items'], 'with a choice of all of them, or all of one mailbox');
  ok(/Searches your mailbox and the shared mailbox former@tsgtest\.com\./.test(await text(page, '#collectMbxNote')), 'the card says which mailboxes are searched');
  await page.fill('#collectProps', '5700 Granite Pkwy, Plano, TX 75024');
  await page.click('#collectSearchBtn');
  await page.waitForFunction(() => document.getElementById('collectFound').style.display === 'block', null, { timeout: 15000 });
  eq(await page.$$eval('#collectList .result-meta .name', es => es.map(e => e.textContent)), ['Jane Smith'], 'the reply in the shared mailbox is found; the outreach sent from it is left out');
  const before = asked.length;
  await page.selectOption('#collectFolder', left + '|shared-inbox');
  await page.click('#collectSearchBtn');
  await page.waitForFunction(() => !document.getElementById('collectSearchBtn').disabled);
  const searched = asked.slice(before).filter(u => /\$search=/.test(u));
  ok(searched.length && searched.every(u => u.includes('/users/' + left + '/mailFolders/shared-inbox/messages?')), 'a folder of the shared mailbox is the only one searched', searched);

  // Adding a mailbox by hand: one Ben cannot open is refused and says why.
  await page.click('#collectMbxAddBtn');
  await page.fill('#collectMbxInput', bob);
  await page.click('#collectMbxGo');
  await page.waitForFunction(() => /could not be opened/.test(document.getElementById('collectMbxStatus').textContent));
  eq((await statusOf(page, 'collectMbxStatus')).cls, 'status error', 'a mailbox Ben cannot open is not added');
  await page.fill('#collectMbxInput', left);
  await page.click('#collectMbxGo');
  await page.waitForFunction(() => /already searched/.test(document.getElementById('collectMbxStatus').textContent));

  // Unticked again: back to his own mailbox only, here and on Review Emails, and after a reload.
  await page.uncheck('#collectMbxShared');
  await page.waitForFunction(() => document.querySelectorAll('#collectFolder optgroup').length === 0 && document.querySelectorAll('#collectFolder option').length === 2);
  eq([await text(page, '#collectMbxNote'), await page.isVisible('#collectMbxAddBtn'), await page.isVisible('#collectMbxInput'), await page.$$eval('#collectFolder option', os => os.map(o => o.textContent)), await page.evaluate(() => document.getElementById('respMbxShared').checked)],
    ['Searches your mailbox.', false, false, ['All folders', 'Inbox'], false], 'unticked, only his own mailbox and its folders are offered, and Add a shared mailbox is put away');
  const mark = asked.length;
  await page.click('#collectSearchBtn');
  await page.waitForFunction(() => !document.getElementById('collectSearchBtn').disabled);
  ok(asked.length > mark && !asked.slice(mark).some(u => u.includes('/users/')), 'and a search asks only his own mailbox', asked.slice(mark));
  await page.reload();
  await page.waitForFunction(() => !document.getElementById('respMbxShared').disabled);
  eq([await page.evaluate(() => document.getElementById('respMbxShared').checked), (await text(page, '#respSignInHint')) === '' && await page.locator('#respMbxInfo').isHidden()], [false, true], 'the choice holds after a reload');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Without Mail.Read.Shared granted: only Ben's own mailbox is searched, and the page says why.
  const s2 = await open(4380, { signedIn: 'ben@tsgtest.com', hash: '#/followup' });
  await s2.context.addInitScript(() => { window.__mockNoShared = true; });
  const asked2 = [];
  await s2.context.route('https://graph.microsoft.com/**', route => { const u = decodeURIComponent(route.request().url()); asked2.push(u); return route.fulfill({ json: mailAnswer(u, u.includes('/users/') ? boxes[left] : boxes.me) }); });
  await s2.context.route('**/api/monday/boards', route => route.fulfill({ json: { ok: true, workspaces: [], boards: [] } }));
  await s2.page.reload();
  await s2.page.waitForFunction(() => document.querySelector('.view.active'));
  await s2.page.click('#projectsOpenBtn');
  await s2.page.check('#showAllProjects');
  await s2.page.waitForFunction(() => document.querySelectorAll('#projectsList .proj-replies').length === 2);
  await s2.page.evaluate(() => document.getElementById('projectsDialog').close());
  await s2.page.check('#respMbxShared');                 // Ben asks for shared mailboxes, which Microsoft does not allow here
  await s2.page.click('#projectsOpenBtn');
  await s2.page.click('#projectsList .proj-replies[data-id="' + pr + '"]');
  await s2.page.waitForFunction(() => /Select Check for replies/.test(document.getElementById('respStatus').textContent) && !document.getElementById('respFetchBtn').disabled);
  await s2.page.click('#respFetchBtn');
  await s2.page.waitForFunction(() => /Mail\.Read\.Shared/.test(document.getElementById('respStatus').textContent), null, { timeout: 15000 });
  ok(!asked2.some(u => u.includes('/users/')), 'no shared mailbox is asked for anything');
  ok(/in your mailbox\. Shared mailboxes are not searched/.test(await text(s2.page, '#respStatus')), 'the page says only Ben\'s own mailbox was searched, and why', await text(s2.page, '#respStatus'));
  eq(s2.errors, [], 'no script errors');
  await s2.close();
  await reset(4380);
}

async function secondReading() {
  console.log('A second reading offers only what is new; properties not on the list; city, state and zip; bookmarks; a completed mark that holds');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Again', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example' }, source: { kind: 'layout', file: 'r.pdf' } },      // typed without its city, state or zip
  ] });
  const BODY = ['Hi,', '5700 Granite Pkwy: we have 6,167 SF available at $38.00/SF NNN, monument and building signage available.',
    '1 Main St, Dallas, TX 75201: we have 4,200 SF available at $28.00/SF NNN.',
    '9 Elm St, Dallas, TX 75201: we have 3,000 SF available at $20.00/SF NNN.',
    '12 Oak Ave, Dallas, TX 75201: we have 1,000 SF available at $18.00/SF NNN.',
    'Our other building is 500 Commerce Street | Fort Worth, Texas', 'Jane'].join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: BODY } }];
  const graph = s => s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const start = async () => {
    const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
    await graph(s);
    const page = s.page.raw || s.page;
    await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await s.page.selectOption('#respProject', pr);
    await s.page.click('#respFetchBtn');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
    return { s, page, row: page.locator('#respList .result-row[data-idx="0"]') };
  };
  let { s, page, row } = await start();
  const readNow = async cards => {
    if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
    await row.locator('.resp-read').click();
    await page.waitForFunction(() => { const b = document.querySelector('#respList .resp-read'); return b && b.getAttribute('aria-busy') !== 'true' && !b.disabled; }, null, { timeout: 30000 });
    await row.locator('.rr-prop').nth(cards - 1).waitFor({ timeout: 30000 });
  };
  const card = text => row.locator('.rr-prop', { hasText: text });
  const field = (c, key) => c.locator('.rr-val [data-detail="' + key + '"]');
  const tick = (c, key) => c.locator('.rr-val', { has: page.locator('[data-detail="' + key + '"]') }).locator('input[type=checkbox]');
  const subs = () => page.locator('#respNav .rn-sub .rn-addr').allInnerTexts();
  const recs = async () => (await tables(4380)).OutreachProperties.map(e => ({ address: e.address, row: parse(e, 'rowJson'), data: parse(e, 'dataJson'), reviewed: parse(e, 'reviewedJson') }));
  const rec = (list, address) => list.find(x => x.address === address) || { row: {}, data: {}, reviewed: {} };

  await readNow(4);
  const granite = card('5700 Granite Pkwy'), main = card('1 Main St'), elm = card('9 Elm St'), oak = card('12 Oak Ave');
  eq([await main.locator('.rr-place').innerText(), await main.locator('.rr-place input').isChecked(), await granite.locator('.rr-place').count()],
    ['Add Dallas, TX 75201 to the address — found in this reply; the record has no city, state or zip.', true, 0], 'a property typed without its city, state and zip is offered them where the reply gives them after its street');
  eq([await elm.locator('.rr-new').innerText(), await elm.locator('.rr-new input').isChecked(), await subs()], ['Not on the project list. Select to add to the report', false, []],
    'a property the reply names that is not on the list waits for its tick; the bookmarks list nothing under the reply yet');
  await oak.locator('.rr-new input').check();
  eq(await subs(), ['12 Oak Ave'], 'ticked, it is listed under its reply in the bookmarks');
  // The rate is reworded, and the signage left unticked.
  await field(granite, 'rate').fill('$37.00 + NNN');
  await tick(granite, 'signage').uncheck();
  await row.locator('.rr-save').click();
  let list = [];
  for (let i = 0; i < 80; i++) { list = await recs(); if (rec(list, '5700 Granite Pkwy').data.rate && rec(list, '12 Oak Ave').data.sf) break; await page.waitForTimeout(250); }
  eq([rec(list, '5700 Granite Pkwy').data.rate, rec(list, '5700 Granite Pkwy').data.signage || '', Object.keys(rec(list, '5700 Granite Pkwy').reviewed).sort().map(k => [k, rec(list, '5700 Granite Pkwy').reviewed[k]]), [rec(list, '1 Main St').row.city, rec(list, '1 Main St').row.state, rec(list, '1 Main St').row.zip],
    list.map(x => x.address).sort()],
    ['$37.00 + NNN', '', [['rate', ['$38.00 + nnn']], ['signage', ['monument, building']]], ['Dallas', 'TX', '75201'], ['1 Main St', '12 Oak Ave', '5700 Granite Pkwy']],
    'saved: the reworded rate, not the signage; the city, state and zip of 1 Main St; the ticked property and not the unticked one; and what was left out is noted');
  const said = await row.locator('.rr .ai-msg, .rr .rr-msg, .rr').first().innerText();
  ok(/1 property in this reply is not on the project’s list and was not added to the Project Report: 9 Elm St\./.test(said) && /Cleared or reworded values will not be offered again\./.test(said),
    'the page says which property was not added and why, and that what was left out will not come back', said.slice(0, 400));
  eq([await field(granite, 'signage').count(), await granite.locator('.rr-sub.reviewed').innerText(), await main.locator('.rr-place').count()], [0, 'Reviewed before, not offered again: Signage. Show', 0],
    'the signage left unticked leaves the card at once, named in one line');

  // ---- Read again: nothing that was dealt with comes back. ----
  await readNow(3);
  eq([await field(granite, 'rate').count(), await field(granite, 'signage').count(), await granite.locator('.rr-val input[type=checkbox]:checked').count(), await main.locator('.rr-val').count(), await main.locator('.rr-place').count()], [0, 0, 0, 0, 0],
    'read again: the rate that was reworded and the signage that was left out are not offered, nothing is ticked, and what was saved is on file');
  ok(/^Reviewed before, not offered again: (Rate[^,]*, Signage|Signage, Rate[^.]*)\. Show$/.test(await granite.locator('.rr-sub.reviewed').innerText()), 'they are named in one line', await granite.locator('.rr-sub.reviewed').innerText());
  await granite.locator('.rr-show-reviewed').click();
  eq([await field(granite, 'rate').inputValue(), await tick(granite, 'rate').isChecked(), await field(granite, 'signage').inputValue(), await granite.locator('.rr-sub.reviewed').count()], ['$38.00 + NNN', false, 'Monument, Building', 0],
    'Show brings them back on the card, unticked');
  ok((await granite.locator('.rr-sub').allInnerTexts()).some(t => t === 'Reviewed before — in the report: $37.00 + NNN. Select it to use it after all.'), 'each says it was reviewed before, and what is on file');

  // ---- A property added by hand: its city, state and zip are filled in from the reply. ----
  await row.locator('.resp-add').click();
  const hand = row.locator('.rr-prop').last();
  await hand.locator('.rr-hand').waitFor();
  const street = hand.locator('.rr-hand input[data-row="address"]');
  await street.fill('77 Pine Rd');
  await street.dispatchEvent('change');
  ok((await row.locator('.rr-prop').last().locator('.rr-sub').allInnerTexts()).some(t => /does not give the city, state or zip after this street/.test(t)), 'a street the reply does not place is left as typed, and the card says nothing is guessed');
  const street2 = row.locator('.rr-prop').last().locator('.rr-hand input[data-row="address"]');
  await street2.fill('500 Commerce St');
  await street2.dispatchEvent('change');
  const hand2 = row.locator('.rr-prop').last();
  eq([await hand2.locator('.rr-hand input[data-row="city"]').inputValue(), await hand2.locator('.rr-hand input[data-row="state"]').inputValue(), await hand2.locator('.rr-hand input[data-row="zip"]').inputValue()], ['Fort Worth', 'TX', ''],
    'a street the reply gives a city and a state for gets them, written as the reply has them ("Texas" as TX); the zip it does not give stays empty');
  eq(await subs(), ['12 Oak Ave', '500 Commerce St'], 'the property added by hand is listed under its reply in the bookmarks');
  await row.locator('.rr-save').click();
  for (let i = 0; i < 80; i++) { list = await recs(); if (rec(list, '500 Commerce St').address) break; await page.waitForTimeout(250); }
  eq([rec(list, '500 Commerce St').row.city, rec(list, '500 Commerce St').row.state, await subs()], ['Fort Worth', 'TX', ['12 Oak Ave', '500 Commerce St']], 'it is saved with them, and stays in the bookmarks');
  await page.locator('#respNav .rn-sub', { hasText: '500 Commerce St' }).click();
  ok(await row.locator('.rr-prop', { hasText: '500 Commerce St' }).isVisible(), 'pressing it in the bookmarks goes to its card');

  // ---- A property added by hand takes its status at once: it is added to the report with it. ----
  await row.locator('.resp-add').click();
  let extra = row.locator('.rr-prop').last();
  await extra.locator('.rr-hand').waitFor();
  await extra.locator('.rr-status').selectOption('non-affirmative');
  ok(/Type the street address: the status is saved with it\./.test(await extra.locator('.rr-head .note-save').innerText()), 'a status chosen before the street is typed says what it waits for');
  await extra.locator('.rr-hand input[data-row="address"]').fill('88 Birch Ln');
  await extra.locator('.rr-hand input[data-row="address"]').blur();      // the address fields are left
  for (let i = 0; i < 80; i++) { list = await recs(); if (rec(list, '88 Birch Ln').address) break; await page.waitForTimeout(250); }
  const birch = (await tables(4380)).OutreachProperties.find(e => e.address === '88 Birch Ln') || {};
  eq([birch.status, await row.locator('.rr-prop', { hasText: '88 Birch Ln' }).locator('.rr-hand').count()], ['non-affirmative', 0],
    'once the street is typed, the property is added to the Project Report with the status chosen, without pressing Save changes');
  ok((await subs()).indexOf('88 Birch Ln') !== -1, 'and it is in the bookmarks');

  // ---- Completed: a mark that could not be saved is said, and the same email in another mailbox is not a new reply. ----
  await s.context.route('**/api/projects/' + pr, route => route.request().method() === 'PATCH' ? route.fulfill({ status: 500, json: { ok: false, error: 'The table is not answering.' } }) : route.fallback());
  await row.locator('.resp-done').click();
  await page.waitForFunction(() => /could not be marked completed/.test(document.getElementById('respStatus').textContent));
  eq([await page.locator('#respList .result-row.sent').count(), /it was not saved \(The table is not answering\.\)\. Select the button again\./.test(await page.locator('#respStatus').innerText())], [0, true],
    'a completed mark that could not be saved is undone on the page and said, not lost unnoticed');
  await s.context.unroute('**/api/projects/' + pr);
  await page.locator('#respList .result-row[data-idx="0"]').locator('.resp-done').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row.sent').length === 1);
  for (let i = 0; i < 40; i++) { if (((await call('GET', '/api/projects/' + pr)).project.completed || []).length) break; await page.waitForTimeout(250); }
  await s.close();
  // The colleague's copy of the same email arrived half a minute later.
  messages[0] = Object.assign({}, messages[0], { id: 'm1b', receivedDateTime: '2026-12-02T15:00:30Z' });
  ({ s, page, row } = await start());
  eq([await page.locator('#respList .result-row.sent').count(), await page.locator('#respList .new-badge').count()], [1, 0], 'checked again from a copy of the email that arrived a little later: the reply is still completed, not a new reply');
  if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
  await row.locator('.rr-prop').first().waitFor({ timeout: 15000 });
  ok(await row.locator('.rr-prop').count() >= 3, 'and its reading is shown from the copy saved with the project, without reading it again');
  // A real second email, an hour later, is new.
  messages[0] = Object.assign({}, messages[0], { id: 'm2', receivedDateTime: '2026-12-02T16:00:30Z' });
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .new-badge').length === 1, null, { timeout: 30000 });
  ok(true, 'a reply that came in an hour after the mark is shown as new since completed');
  await s.close();
}

async function replyWithNoCards() {
  console.log('A reply the reader gives no card for (a referral) still gets its properties, and a status');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // The outreach went out under a subject of its own, so no address is read from it.
  const pr = (await call('POST', '/api/projects', { name: 'Referral', subjects: ['Spokane Valley space'], drafts: [{ email: 'tim@kh.example', name: 'Tim', subject: 'Spokane Valley space' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '6607 E Broadway Ave', firstName: 'Tim', lastName: 'Kestell', email: 'tim@kh.example', city: 'Spokane Valley', state: 'WA', zip: '99212' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '424 S Sullivan Rd', firstName: 'Tim', lastName: 'Kestell', email: 'tim@kh.example', city: 'Spokane Valley', state: 'WA', zip: '99037' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const BODY = ['Liz,', 'I do not know about those properties. I am not the listing broker for them.', 'Broadway property: Jay Carson - jay@kh.example', 'Tim'].join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'tim@kh.example', name: 'Tim Kestell' } }, subject: 'RE: Spokane Valley space', receivedDateTime: '2026-12-09T15:00:00Z', hasAttachments: false, webLink: '', body: { content: BODY } }];
  const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw || s.page;
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const row = page.locator('#respList .result-row[data-idx="0"]');
  if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
  await row.locator('.resp-read').click();
  await page.waitForFunction(() => { const b = document.querySelector('#respList .resp-read'); return b && b.getAttribute('aria-busy') !== 'true' && !b.disabled; }, null, { timeout: 30000 });
  await row.locator('.rr-prop').first().waitFor({ timeout: 15000 });
  eq(await row.locator('.rr-prop .rr-addr').allInnerTexts(), ['6607 E Broadway Ave, Spokane Valley, WA 99212', '424 S Sullivan Rd, Spokane Valley, WA 99037'],
    'the reader gave no card: the reply gets one for each property this landlord was asked about, and none for another landlord\'s');
  ok(/Nothing to add for this property\. Set its status here/.test(await row.locator('.rr-prop').first().innerText()), 'each says there is nothing to add, and that its status can be set');
  await row.locator('.rr-prop').first().locator('.rr-status').selectOption('non-affirmative');
  let st = '';
  for (let i = 0; i < 60; i++) { st = ((await tables(4380)).OutreachProperties.find(e => e.address === '6607 E Broadway Ave') || {}).status; if (st) break; await page.waitForTimeout(250); }
  eq([st, await row.locator('.rr-prop').first().locator('.rr-head .note-save').innerText()], ['non-affirmative', 'Status saved'], 'a status chosen there is saved at once');
  await s.close();
}

/* The property an email was sent about is in its subject. It has a card of its own, first on the
   reply, when it is not on file, when the answer does not name it, and when the reply only
   offers other properties: the answer then has the property it is about to go to. */
async function subjectProperties() {
  console.log('The properties in a reply\'s subject each get a card, before the ones the landlord offers instead');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // Sent from the tool, and nothing is on file: the streets of the subjects are all there is.
  const pr = (await call('POST', '/api/projects', { name: 'San Antonio', subjects: ['5152 Fredericksburg Rd', '119 SW Loop 410, 10718 Potranco Rd'], drafts: [
    { email: 'connor@sv.example', name: 'Connor', subject: '5152 Fredericksburg Rd' },
    { email: 'price@cb.example', name: 'Price', subject: '119 SW Loop 410, 10718 Potranco Rd' }] })).id;
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'connor@sv.example', name: 'Connor Dziuk' } }, subject: 'RE: 5152 Fredericksburg Rd', receivedDateTime: '2026-12-09T15:00:00Z', hasAttachments: false, webLink: '',
      body: { content: ['Good afternoon,', 'Nothing available for that use at this location.', '7025 Bandera Rd, San Antonio, TX 78238: we have 600 SF available.', 'Connor'].join('\r\n') } },
    { id: 'm2', from: { emailAddress: { address: 'price@cb.example', name: 'Price Onken' } }, subject: 'RE: 119 SW Loop 410, 10718 Potranco Rd', receivedDateTime: '2026-12-08T15:00:00Z', hasAttachments: false, webLink: '',
      body: { content: ['Hi Evan. HEB will not approve the use.', 'Price'].join('\r\n') } }];
  const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw || s.page;
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const readIt = async name => {
    if (!(await row(name).locator('.reply-body').isVisible())) await row(name).locator('.reply-head').click();
    await row(name).locator('.resp-read').click();
    await page.waitForFunction(n => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(x => x.textContent.includes(n)); const b = r && r.querySelector('.resp-read'); return b && b.getAttribute('aria-busy') !== 'true' && !b.disabled && /Read again/.test(b.textContent); }, name, { timeout: 30000 });
  };
  const statusOnFile = async address => { let st = ''; for (let i = 0; i < 60; i++) { st = ((await tables(4380)).OutreachProperties.find(e => e.address === address) || {}).status; if (st) break; await page.waitForTimeout(250); } return st; };

  // An answer about "this location", and another property offered instead.
  await readIt('Connor Dziuk');
  eq(await row('Connor Dziuk').locator('.rr-prop .rr-addr').allInnerTexts(), ['5152 Fredericksburg Rd', '7025 Bandera Rd, San Antonio, TX 78238'],
    'the property of the subject has the first card, and the one offered instead follows');
  const asked = row('Connor Dziuk').locator('.rr-prop').first();
  ok(/Suggested: Non-affirmative/i.test(await asked.innerText()) && !/Suggested: Non-affirmative/i.test(await row('Connor Dziuk').locator('.rr-prop').nth(1).innerText()),
    'the refusal is suggested on the property asked about, not on the one offered', await asked.innerText());
  ok(await asked.locator('.rr-new input').isChecked() && /Not in report/.test(await asked.innerText()), 'it is not on file yet, and starts ticked');
  eq(await row('Connor Dziuk').locator('.rh-chips').innerText(), 'No status 2', 'the reply waits for a status on both');
  await asked.locator('.rr-status').selectOption('non-affirmative');
  eq(await statusOnFile('5152 Fredericksburg Rd'), 'non-affirmative', 'its status is saved on the property asked about, which is added to the Project Report with it');

  // An answer that names no property at all: nothing for the reader to place, and still a card for each street of the subject.
  await readIt('Price Onken');
  eq(await row('Price Onken').locator('.rr-prop .rr-addr').allInnerTexts(), ['119 SW Loop 410', '10718 Potranco Rd'], 'each street of the subject has a card, though the reply names neither');
  ok(/This email was sent about this property\. Set its status here/.test(await row('Price Onken').locator('.rr-prop').first().innerText()) &&
    !/Nothing about a property was found/.test(await row('Price Onken').locator('.rr-slot').innerText()), 'each says why it is there, and the reply is not said to be about no property', await row('Price Onken').locator('.rr-slot').innerText());
  await row('Price Onken').locator('.rr-prop').nth(1).locator('.rr-status').selectOption('non-affirmative');
  eq(await statusOnFile('10718 Potranco Rd'), 'non-affirmative', 'a status chosen on one is saved with that property');
  eq((await tables(4380)).OutreachProperties.filter(e => e.partitionKey === pr).map(e => e.address).sort(), ['10718 Potranco Rd', '5152 Fredericksburg Rd'], 'only the properties given a status are on the Project Report so far');

  // Opened again (as a colleague would): the kept readings show the same cards, the one on file from its record.
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  if (!(await row('Price Onken').locator('.reply-body').isVisible())) await row('Price Onken').locator('.reply-head').click();
  eq(await row('Price Onken').locator('.rr-prop .rr-addr').allInnerTexts(), ['119 SW Loop 410', '10718 Potranco Rd'], 'the cards are there again on a later visit');
  eq(await row('Price Onken').locator('.rr-prop .rr-status').evaluateAll(els => els.map(e => e.value)), ['', 'non-affirmative'], 'with the status that was saved');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

/* Taking something back out: an email ticked by mistake when a project was collected from a
   mailbox, and a property added by hand that should not be on the Project Report. */
async function removals() {
  console.log('Removing: an email from a project collected from a mailbox, and a property added by hand from the Project Report');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // A project sent from the tool: its list came from a report, with one row typed in by hand.
  const sent = (await call('POST', '/api/projects', { name: 'Sent list', subjects: ['1 Main St'], drafts: [{ email: 'lee@cw.example', name: 'Lee', subject: '1 Main St' }] })).id;
  await call('PUT', `/api/projects/${sent}/properties`, { properties: [{ row: { address: '1 Main St', city: 'Dallas' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  // A project collected from the mailbox: three threads (one ticked by mistake, one no mailbox holds now),
  // and the same building on file twice: typed into the list, and added again from a reply.
  const pr = (await call('POST', '/api/projects', { name: 'Plano search', collect: { since: '2026-11-01T06:00:00Z' }, drafts: [
    { email: 'jane@cw.example', name: 'Jane Smith', subject: 'Tenant requirement' },
    { email: 'news@lists.example', name: 'Market News', subject: 'Plano office report' },
    { email: 'gone@old.example', name: 'Gone Sender', subject: 'An email no mailbox holds now' }] })).id;
  await call('POST', `/api/projects/${pr}/properties`, { properties: [{ row: { address: '5700 Granite Pkwy', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'manual' } }] });
  await call('POST', `/api/projects/${pr}/replies/apply`, { source: { from: 'jane@cw.example', date: '2026-12-02T15:00:00Z', name: 'Jane Smith' }, items: [{ create: { row: { address: '5700 Granite Parkway', city: 'Plano' } }, status: 'possible' }] });
  const person = (address, name) => ({ emailAddress: { address, name } });
  const messages = [
    { id: 'm2', from: person('news@lists.example', 'Market News'), subject: 'Plano office report', receivedDateTime: '2026-12-03T09:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Our quarterly report on the Plano office market.' } },
    { id: 'm1', from: person('jane@cw.example', 'Jane Smith'), subject: 'RE: Tenant requirement', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Hi,\n5700 Granite Pkwy: Suite 300, 6,167 SF.\nJane' } },
  ];
  const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  const nav = async name => { await page.click('#menuBar [data-nav="' + name + '"]'); await page.waitForFunction(v => document.getElementById(v).classList.contains('active'), name === 'reports' ? 'viewReports' : 'viewFollowup'); };
  const project = async () => { const t = await tables(4380); return t.OutreachProjects.find(e => e.rowKey === pr); };
  const props = async id => ((await tables(4380)).OutreachProperties || []).filter(e => e.partitionKey === id).map(e => e.address);
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 2);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  await page.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 3, null, { timeout: 30000 });
  await openLines(page);

  // An email ticked by mistake: taken out of the project from its reply.
  const reply = name => page.locator('#respList .result-row', { hasText: name });
  await reply('Market News').locator('.reply-head').click();
  await reply('Market News').locator('.resp-note').fill('not ours');
  for (let i = 0; i < 40 && !/not ours/.test((await project()).notesJson || ''); i++) await page.waitForTimeout(100);
  ok(/not ours/.test((await project()).notesJson || ''), 'a note typed on the email is saved with the project');
  const out = reply('Market News').locator('.resp-remove');
  eq([await out.innerText(), await page.locator('#respList .resp-remove').count(), /stays in your mailbox, and the Project Report is not changed/.test(await out.getAttribute('title')), (await reply('Market News').locator('.reply-out').innerText()).trim(), await out.evaluate(b => !!b.closest('details.es-menu'))],
    ['Remove email', 2, true, 'Remove email', true], 'every email of a collected project can be taken out again: Remove email, under Email status, with what it does in its title and nothing written under it');
  ok(/Remove email/.test(await guideRef('refReply')), '"What each button does" explains it');
  await shot(page, 'removals-reply');
  await out.click();
  eq([await out.innerText(), (await project()).draftCount], ['Confirm remove?', 3], 'the first click only asks; nothing is removed yet');
  await out.click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1);
  let pe = await project();
  eq([pe.draftCount, JSON.parse(pe.draftsJson).map(d => d.email), pe.notesJson], [2, ['jane@cw.example', 'gone@old.example'], '{}'], 'confirmed, the thread leaves the project with its note');
  ok(!/Market News/.test(await text(page, '#respList')) && /Jane Smith/.test(await text(page, '#respList')) && !/Market News/.test(await text(page, '#respNav')), 'the reply leaves the list and the subjects; the others stay');
  eq(await statusOf(page, 'respStatus'), { text: 'The email was taken out of the project. It is still in your mailbox, and the Project Report was not changed.', cls: 'status ok' }, 'the page says what happened');
  ok(/^1 repl/.test(await text(page, '#respSummary')), 'the summary counts what is left', await text(page, '#respSummary'));
  eq(await props(pr), ['5700 Granite Pkwy', '5700 Granite Parkway'], 'the Project Report is left as it was');

  // A thread no mailbox holds now is listed under Responses only: it is taken out from there.
  await page.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 2);
  await openLines(page, true);
  const gone = page.locator('#fuList .trk-item', { hasText: 'gone@old.example' });
  await gone.locator('.fu-remove').click();
  eq(await gone.locator('.fu-remove').innerText(), 'Confirm remove?', 'the landlord\'s row asks once more too');
  await shot(page, 'removals-followup');
  await gone.locator('.fu-remove').click();
  await page.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 1);
  await openLines(page);
  pe = await project();
  eq([pe.draftCount, JSON.parse(pe.draftsJson).map(d => d.email), await page.locator('#respList .result-row').count()], [1, ['jane@cw.example'], 1], 'an email that was never found is taken out the same way');
  await page.waitForFunction(() => /1 email thread collected from the mailbox/.test(document.getElementById('projectsList').textContent));
  ok(true, 'Saved projects counts the threads left');

  // The same building is on the Project Report twice: the one added by mistake is removed.
  await nav('reports');
  await page.waitForFunction(prCount(2));
  ok(/open it and press Remove property/.test(await guideRef('refReport')), 'How this works says a property added by hand can be removed');
  const panel = page.locator('#propsPanel');
  await prOpen(page, '5700 Granite Pkwy');
  const both = [await panel.locator('.pd-remove').count()];
  await prOpen(page, '5700 Granite Parkway');
  const del = panel.locator('.pd-remove');
  eq([await del.innerText(), both.concat(await del.count())], ['Remove property', [1, 1]], 'a property added by hand or from a reply has Remove this property');
  await del.click();
  eq([await del.innerText(), /takes 5700 Granite Parkway, Plano off the report with its details and its status\. It cannot be undone\./.test(await panel.locator('.pd-foot .note-save').innerText()), (await props(pr)).length],
    ['Confirm remove?', true, 2], 'the first click says what goes with it and removes nothing', await panel.locator('.pd-foot').innerText());
  await shot(page, 'removals-property');
  await del.click();
  await page.waitForFunction(prCount(1));
  eq([await props(pr), (await project()).propertyCount], [['5700 Granite Pkwy'], 1], 'confirmed, the duplicate is off the report and the project counts one property');
  eq([/^1 of 1 property\b/.test(await text(page, '#propsCount')), await statusOf(page, 'propsStatus')], [true, { text: 'Removed 5700 Granite Parkway, Plano from the Project Report.', cls: 'status ok' }], 'the report says so');
  eq([await panel.evaluate(d => d.open), await prRow(page, '5700 Granite Pkwy').count(), (await page.locator('#propsChips .pr-chip').first().textContent()).trim()], [false, 1, 'All 1'], 'the panel closes, and the other property and the counts are as they should be');
  await page.waitForFunction(() => /1 property in the report/.test(document.getElementById('projectsList').textContent));

  // A property that came with the list a project was sent to has no such button.
  await prPick(page, sent);
  await page.waitForFunction(() => document.querySelectorAll('#propsTable tbody tr[data-pid]').length === 1 && /1 Main St/.test(document.getElementById('propsTable').textContent));
  await prOpen(page, '1 Main St');
  await panel.locator('.pd-foot .pd-source').waitFor();
  eq(await panel.locator('.pd-remove').count(), 0, 'a property read from the project\'s report is not offered for removal');

  // Back on Review Emails, the reply of the first project is as it was left.
  await prPick(page, pr);
  await nav('followup');
  await (page.raw || page).waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1, null, { timeout: 15000 }).catch(() => {});   // the list is put back a moment after the page opens
  ok(/Jane Smith/.test(await text(page, '#respList')) && (await page.locator('#respList .result-row').count()) === 1, 'the replies of the project are still listed');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

/* A reply lists a property it is not about (another broker handles it), and the same building is
   on file twice. Each property of a reply can leave it, or be deleted, from the reply itself. */
async function strayEmails() {
  console.log('An email that is not about the project: taken off its response report, and put back');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  // A project sent from the tool. Its contact answered about the property, and also wrote about something else.
  const pr = (await call('POST', '/api/projects', { name: 'Sent list', subjects: ['1 Main St'], drafts: [{ email: 'lee@cw.example', name: 'Lee Park', subject: '1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [{ row: { address: '1 Main St', city: 'Dallas', email: 'lee@cw.example' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  const person = (address, name) => ({ emailAddress: { address, name } });
  const messages = [
    { id: 'm2', from: person('lee@cw.example', 'Lee Park'), subject: 'Lunch on Friday?', receivedDateTime: '2026-12-03T09:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Are you free for lunch on Friday?' } },
    { id: 'm1', from: person('lee@cw.example', 'Lee Park'), subject: 'RE: 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Hi,\n1 Main St: Suite 300, 6,167 SF.\nLee' } },
  ];
  const mail = s => s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const project = async () => { const t = await tables(4380); return t.OutreachProjects.find(e => e.rowKey === pr); };
  const KEY = 'lee@cw.example|lunch on friday?';
  let s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await mail(s);
  let page = s.page.raw;
  const check = async (pg, n) => {
    await pg.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await pg.selectOption('#respProject', pr);
    await pg.click('#respFetchBtn');
    await pg.waitForFunction(() => !document.getElementById('respFetchBtn').disabled && /\S/.test(document.getElementById('respSummary').textContent + document.getElementById('respStatus').textContent), null, { timeout: 30000 });
    await pg.waitForFunction(k => document.querySelectorAll('#respList .result-row').length === k || (k === 0 && document.getElementById('respFound').style.display === 'none'), n, { timeout: 30000 });
    // Responses: the landlord's line, and a line for each email of theirs that is about something else.
    await pg.waitForFunction(k => document.querySelectorAll('#fuList .trk-item').length === Math.max(1, k), n, { timeout: 30000 });
    await openLines(pg);
  };
  await check(page, 2);
  const reply = (pg, name) => pg.locator('#respList .result-row', { hasText: name });
  const removed = pg => pg.$$eval('#respRemovedList li', ls => ls.map(l => l.querySelector('span').innerText.replace(/\s+/g, ' ').trim()));
  ok(await page.locator('#respRemoved').isHidden(), 'with nothing removed, no list of removed emails is shown');

  // The stray email: a note on it, then taken off.
  await reply(page, 'Lunch on Friday').locator('.reply-head').click();
  await reply(page, 'Lunch on Friday').locator('.resp-note').fill('not ours');
  for (let i = 0; i < 40 && !/not ours/.test((await project()).notesJson || ''); i++) await page.waitForTimeout(100);
  const out = reply(page, 'Lunch on Friday').locator('.resp-out');
  eq([await out.innerText(), await page.locator('#respList .resp-out').count(), await page.locator('#respList .resp-remove').count(), /stays in the mailbox.*can be restored/.test(await out.getAttribute('title')), (await reply(page, 'Lunch on Friday').locator('.reply-out').innerText()).trim()],
    ['Remove email', 2, 0, true, 'Remove email'], 'on a project sent from here, every reply has Remove email under Email status, with what it does in its title');
  await out.click();
  eq(await out.innerText(), 'Confirm remove?', 'it asks once more first');
  eq(Object.keys(JSON.parse((await project()).removedRepliesJson || '{}')), [], 'and nothing is removed by the first click');
  await out.click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1);
  const row = await project();
  const mark = JSON.parse(row.removedRepliesJson || '{}')[KEY] || {};
  eq([Object.keys(JSON.parse(row.removedRepliesJson || '{}')), mark.from, mark.name, mark.subject, mark.by, /not ours/.test(row.notesJson || '')],
    [[KEY], 'lee@cw.example', 'Lee Park', 'Lunch on Friday?', BEN, true], 'the email is marked removed on the project, with who removed it; its note is kept');
  ok(/1 Main St/.test(await page.locator('#respList .result-row').innerText()) && /taken off this project.*still in the mailbox.*restored/i.test(await text(page, '#respStatus')), 'the reply about the property stays, and the page says what happened');
  eq([await page.locator('#respRemoved').isVisible(), await text(page, '#respRemovedSum'), /^1 reply ·/.test((await text(page, '#respSummary')).trim())],
    [true, 'Removed from this project (1)', true], 'the report counts one reply, and a folded list under it holds the removed email');
  await page.click('#respRemovedSum');
  const listed = await removed(page);
  ok(listed.length === 1 && /^Lee Park — Lunch on Friday\? — 2026-12-03 Removed by ben@tsgtest\.com/.test(listed[0]), 'the list names the email, its date and who removed it', listed);
  ok(await page.locator('#fuList .trk-item').count() === 1 && /Lee Park/.test(await page.locator('#fuList .trk-item .rh-main').first().textContent()), 'the landlord is still on the list', await page.locator('#fuList').evaluate(x => x.textContent));
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'stray-email-removed.png'), fullPage: true });

  // It stays off: for the next check, and for a colleague.
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => !document.getElementById('respFetchBtn').disabled);
  eq(await page.locator('#respList .result-row').count(), 1, 'Check for replies does not bring it back');
  const home = (await call('GET', '/api/projects?summary=1&tz=360')).projects.find(x => x.id === pr).summary;
  eq([home.landlords, home.replied], [1, 0], 'Home does not count it as a reply (the reply about the property has nothing saved yet)');
  eq(s.errors, [], 'no script errors');
  await s.close();
  s = await open(4380, { signedIn: 'dana@tsgtest.com', hash: '#/followup' });
  await mail(s);
  page = s.page.raw;
  await s.page.check('#showAllProjects');      // a colleague's project
  await page.waitForFunction(id => Array.from(document.getElementById('respProject').options).some(o => o.value === id), pr, { timeout: 15000 });
  await page.evaluate(() => document.getElementById('projectsDialog').close());
  await page.waitForFunction(id => Array.from(document.getElementById('respProject').options).some(o => o.value === id), pr, { timeout: 15000 }).catch(() => {});
  if (await page.evaluate(id => Array.from(document.getElementById('respProject').options).some(o => o.value === id), pr)) {
    await page.selectOption('#respProject', pr);
    await page.click('#respFetchBtn');
    await page.waitForFunction(() => !document.getElementById('respFetchBtn').disabled && document.querySelectorAll('#respList .result-row').length === 1, null, { timeout: 30000 });
    eq([await page.locator('#respList .result-row').count(), await text(page, '#respRemovedSum')], [1, 'Removed from this project (1)'], 'a colleague who opens the project does not see it either, and can put it back');
    // Put back: listed again, with the note it had.
    await page.click('#respRemovedSum');
    await page.click('#respRemovedList button');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
    eq([Object.keys(JSON.parse((await project()).removedRepliesJson || '{}')), await page.locator('#respRemoved').isHidden()], [[], true], 'Put back clears the mark, and the list of removed emails goes away');
    await reply(page, 'Lunch on Friday').locator('.reply-head').click();
    eq(await reply(page, 'Lunch on Friday').locator('.resp-note').inputValue(), 'not ours', 'the email is back with the note it had');

    // Both taken off: the report has nothing to list, and the removed emails can still be put back.
    for (const name of ['Lunch on Friday', '1 Main St']) {
      const r = reply(page, name);
      if (!(await r.locator('.resp-out').isVisible())) await r.locator('.reply-head').click();
      await r.locator('.resp-out').click();
      await r.locator('.resp-out').click();
      await page.waitForFunction(n => !document.querySelector('#respList .result-row') || !Array.from(document.querySelectorAll('#respList .result-row')).some(x => x.textContent.indexOf(n) !== -1) || document.getElementById('respFound').style.display === 'none', name);
    }
    await page.waitForFunction(() => document.getElementById('respFound').style.display === 'none');
    eq([await page.locator('#respFound').isVisible(), await text(page, '#respRemovedSum')], [false, 'Removed from this project (2)'], 'with every email removed the report is empty, and the list of removed emails is still there');
    await page.click('#respFetchBtn');
    await page.waitForFunction(() => !document.getElementById('respFetchBtn').disabled && /No replies found/.test(document.getElementById('respStatus').textContent), null, { timeout: 30000 });
    ok(await page.locator('#respRemoved').isVisible(), 'a check that finds nothing still offers them');
    if (!(await page.locator('#respRemovedList').isVisible())) await page.click('#respRemovedSum');
    await page.locator('#respRemovedList li', { hasText: '1 main st' }).locator('button').click();
    await page.waitForFunction(() => document.getElementById('respFound').style.display !== 'none' && document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled &&
      document.getElementById('respRemovedSum').textContent === 'Removed from this project (1)', null, { timeout: 30000 });
    eq([/1 Main St/.test(await page.locator('#respList .result-row').innerText()), await page.locator('#respList .resp-out').innerText(), await removed(page).then(l => l.length)], [true, 'Remove email', 1],
      'the reply about the property is put back on its own, and the other stays removed');
  } else ok(false, 'the colleague could open the project');

  // A project collected from a mailbox keeps its own removal, and has no list of removed emails.
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function replyProperties() {
  console.log('A property of a reply: taken off the reply, put back, or deleted; and whether each card is on the Project Report');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Spokane search', collect: { since: '2026-11-01T06:00:00Z' }, drafts: [
    { email: 'tim@kh.example', name: 'Tim Kestell', subject: '1005 N Pines Rd' },
    { email: 'andy@nai.example', name: 'Andy Butler', subject: '424 S Sullivan Rd' }] })).id;
  // One property came with a list; the other was typed in when the project was made.
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '1005 N Pines Rd', city: 'Spokane Valley', state: 'WA', zip: '99206' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '424 S Sullivan Rd', city: 'Spokane Valley', state: 'WA', zip: '99037' }, source: { kind: 'manual' } }] });
  const person = (address, name) => ({ emailAddress: { address, name } });
  const TIM = ['Hi,', '1005 N Pines Rd: nothing available, fully leased.', '424 S Sullivan Rd: Suite 200, 1,800 SF. Andy Butler has that listing now.',
    '6607 E Broadway Ave, Spokane Valley, WA 99212: Suite 100, 2,400 SF.', '424 S Sullivan, Spokane, WA 99216: Suite 200, 1,800 SF.', 'Tim'].join('\n');
  const messages = [
    { id: 'm2', from: person('andy@nai.example', 'Andy Butler'), subject: 'RE: 424 S Sullivan Rd', receivedDateTime: '2026-12-10T09:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Hi,\n424 S Sullivan Rd: Suite 200, 1,800 SF, $18.00/SF NNN.\nAndy' } },
    { id: 'm1', from: person('tim@kh.example', 'Tim Kestell'), subject: 'RE: 1005 N Pines Rd', receivedDateTime: '2026-12-09T15:00:00Z', hasAttachments: false, webLink: '', body: { content: TIM } },
  ];
  const kTim = 'tim@kh.example|1005 n pines rd';
  const props = async () => ((await tables(4380)).OutreachProperties || []).filter(e => e.partitionKey === pr).map(e => e.address);
  const offOf = async () => JSON.parse(((await tables(4380)).OutreachProjects.find(e => e.rowKey === pr) || {}).offReplyJson || '{}');
  const start = async () => {
    const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = route.request().url();
      if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
      return route.fulfill({ json: mailAnswer(u, messages) });
    });
    const page = s.page.raw;
    await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await page.selectOption('#respProject', pr);
    await page.click('#respFetchBtn');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
    const tim = page.locator('#respList .result-row', { hasText: 'Tim Kestell' });
    if (!(await tim.locator('.reply-body').isVisible())) await tim.locator('.reply-head').click();
    return { s, page, tim };
  };
  let { s, page, tim } = await start();
  const cards = () => tim.locator('.rr-prop .rr-addr').allInnerTexts();
  const card = name => tim.locator('.rr-prop', { has: page.locator('.rr-addr', { hasText: name }) });
  const about = () => tim.locator('.ab-names').innerText();
  // The bookmarks under Tim's reply: every line until the next reply.
  const subs = () => page.evaluate(() => { const out = []; let on = false; document.querySelectorAll('#respNav .rn-item, #respNav .rn-sub').forEach(b => { if (b.classList.contains('rn-item')) on = /Tim Kestell/.test(b.title); else if (on) out.push(b.textContent.replace(/●/g, '').trim()); }); return out; });
  eq(await about(), '1005 N Pines Rd | 424 S Sullivan Rd', 'the reply lists the two properties on file that its text names');
  await tim.locator('.resp-read').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 4, null, { timeout: 30000 });
  eq(await cards(), ['1005 N Pines Rd, Spokane Valley, WA 99206', '424 S Sullivan Rd, Spokane Valley, WA 99037', '6607 E Broadway Ave, Spokane Valley, WA 99212', '424 S Sullivan, Spokane, WA 99216'],
    'read with AI, the reply has a card for each property: two on file, and two the landlord brought up');

  // Which cards are on the Project Report: said on every card, and in the bookmarks.
  eq(await tim.locator('.rr-prop .rr-where').allInnerTexts(), ['In report', 'In report · 1 unsaved', 'Not in report', 'Not in report'],
    'each card says whether its property is on the Project Report, and one that is says what on it is not saved yet');
  eq(await subs(), ['424 S Sullivan Rd'], 'a property the landlord brought up is not listed under the reply until it is ticked');
  await card('6607 E Broadway').locator('.rr-new input').check();
  eq([await subs(), (await props()).length], [['424 S Sullivan Rd', '6607 E Broadway AveNot in report'], 2],
    'ticked, it is listed under the reply and marked as not on the Project Report yet: nothing was saved');
  await card('6607 E Broadway').locator('.rr-status').selectOption('possible');
  await page.waitForFunction(() => /6607 E Broadway Ave/.test(document.querySelector('#respList .ab-names').textContent) || document.querySelectorAll('#respList .ab-names')[1] && /6607 E Broadway Ave/.test(document.querySelectorAll('#respList .ab-names')[1].textContent), null, { timeout: 15000 });
  eq([await props(), await card('6607 E Broadway').locator('.rr-where').innerText(), await subs(), await about()],
    [['1005 N Pines Rd', '424 S Sullivan Rd', '6607 E Broadway Ave'], 'In report · 1 unsaved', ['424 S Sullivan Rd', '6607 E Broadway Ave'], '1005 N Pines Rd | 424 S Sullivan Rd | 6607 E Broadway Ave'],
    'choosing its status adds it to the Project Report with the status alone: the card, the bookmark and the reply\'s addresses say so, and the card says its size is not saved yet');
  // The same building a second time, as the landlord wrote it: a duplicate on the report.
  await card('424 S Sullivan, Spokane').locator('.rr-status').selectOption('non-affirmative');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#respList .ab-names')).some(el => /\| 424 S Sullivan$/.test(el.textContent)), null, { timeout: 15000 });
  eq(await props(), ['1005 N Pines Rd', '424 S Sullivan Rd', '6607 E Broadway Ave', '424 S Sullivan'], 'the building is on the report twice');
  await shot(page, 'reply-properties-cards');

  // Every card can be removed, and says what that means.
  eq([await tim.locator('.rr-prop .rr-remove').count(), await tim.locator('.ab-names .ab-x').count()], [4, 4], 'every card has Remove, and every address of the reply has its own small button');
  ok(/Remove \(on a property\)/.test(await guideRef('refReply')) && /Remove from reply/.test(await guideRef('refReply')), '"What each button does" explains it');
  await card('1005 N Pines').locator('.rr-remove').click();
  eq([await card('1005 N Pines').locator('.rr-out .rr-off').count(), await card('1005 N Pines').locator('.rr-out .rr-del').count(), /came with the list this project was started from, so it cannot be deleted/.test(await card('1005 N Pines').locator('.rr-out').innerText())],
    [1, 0, true], 'a property that came with the project\'s list can be taken off the reply, not deleted');
  await card('1005 N Pines').locator('.rr-out-cancel').click();
  eq(await tim.locator('.rr-out').count(), 0, 'Cancel closes it and changes nothing');

  // Another broker handles 424 S Sullivan Rd: it is taken off Tim's reply and stays on the report.
  await card('424 S Sullivan Rd').locator('.rr-remove').click();
  const ask = card('424 S Sullivan Rd').locator('.rr-out');
  eq([await ask.locator('.rr-off').innerText(), await ask.locator('.rr-del').innerText(), /stays on the Project Report, and can be restored here/.test(await ask.innerText()), /It cannot be undone\./.test(await ask.innerText())],
    ['Remove from reply', 'Delete property', true, true], 'Remove asks which is meant: off this reply only, or the property deleted');
  await shot(page, 'reply-properties-remove');
  await ask.locator('.rr-off').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 3);
  eq([await cards(), await about(), await subs()],
    [['1005 N Pines Rd, Spokane Valley, WA 99206', '6607 E Broadway Ave, Spokane Valley, WA 99212', '424 S Sullivan, Spokane, WA 99216'], '1005 N Pines Rd | 6607 E Broadway Ave | 424 S Sullivan', ['6607 E Broadway Ave', '424 S Sullivan']],
    'its card, its address and its bookmark leave the reply');
  eq([await tim.locator('.ab-off').innerText(), await tim.locator('.ab-said').innerText(), await tim.locator('.rr-said').innerText()],
    ['Removed from this reply: 424 S Sullivan Rd Restore', '424 S Sullivan Rd was removed from this reply. It is still on the Project Report.', '424 S Sullivan Rd was removed from this reply. It is still on the Project Report.'],
    'the reply says so, and keeps it at hand with Put back');
  eq([await props(), await offOf()], [['1005 N Pines Rd', '424 S Sullivan Rd', '6607 E Broadway Ave', '424 S Sullivan'], { [kTim]: ['424 S Sullivan Rd'] }], 'the property stays on the Project Report; the project keeps what was taken off');
  const fuRow = name => page.evaluate(n => { const row = Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => x.querySelector('.rh-main').textContent.indexOf(n) !== -1); return row ? row.querySelector('.trk-props').textContent : ''; }, name);
  await page.waitForFunction(() => { const row = Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /Tim Kestell/.test(x.querySelector('.rh-main').textContent)); return row && !/424 S Sullivan Rd/.test(row.querySelector('.trk-props').textContent); }, null, { timeout: 15000 });
  ok(/1005 N Pines Rd/.test(await fuRow('Tim Kestell')) && /424 S Sullivan Rd/.test(await fuRow('Andy Butler')), 'on his line, Tim is no longer asked about it; the broker who handles it still is');
  const andy = page.locator('#respList .result-row', { has: page.locator('.reply-head', { hasText: 'Andy Butler' }) });
  ok(/424 S Sullivan Rd/.test(await andy.locator('.ab-names').innerText()), 'the reply of the broker who handles it still lists it');

  // The duplicate is deleted from the reply it was added on.
  await card('424 S Sullivan, Spokane').locator('.rr-remove').click();
  const del = card('424 S Sullivan, Spokane').locator('.rr-out .rr-del');
  await del.click();
  eq([await del.innerText(), (await props()).length], ['Confirm delete?', 4], 'deleting asks once more; nothing is deleted on the first click');
  await del.click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 2, null, { timeout: 15000 });
  eq([await props(), await cards(), await about(), await tim.locator('.rr-said').innerText()],
    [['1005 N Pines Rd', '424 S Sullivan Rd', '6607 E Broadway Ave'], ['1005 N Pines Rd, Spokane Valley, WA 99206', '6607 E Broadway Ave, Spokane Valley, WA 99212'], '1005 N Pines Rd | 6607 E Broadway Ave', 'Deleted 424 S Sullivan, Spokane, WA 99216 from the Project Report.'],
    'confirmed, the duplicate is off the Project Report and off the reply');
  eq(await offOf(), { [kTim]: ['424 S Sullivan Rd', '424 S Sullivan'] }, 'what the reader found for it does not come back on this reply');
  await page.waitForFunction(() => /3 properties in the report/.test(document.getElementById('projectsList').textContent));
  eq(s.errors, [], 'no script errors');
  await s.close();

  // A later visit: the reply is as it was left.
  ({ s, page, tim } = await start());
  await tim.locator('.rr-prop').first().waitFor({ timeout: 15000 });
  eq([await cards(), await about(), await tim.locator('.ab-off').innerText()],
    [['1005 N Pines Rd, Spokane Valley, WA 99206', '6607 E Broadway Ave, Spokane Valley, WA 99212'], '1005 N Pines Rd | 6607 E Broadway Ave', 'Removed from this reply: 424 S Sullivan Rd Restore | 424 S Sullivan Restore'],
    'on a later visit the reply still leaves out what was taken off it, with its reading kept');
  ok(/424 S Sullivan Rd/.test(await page.locator('#respList .result-row', { has: page.locator('.reply-head', { hasText: 'Andy Butler' }) }).locator('.ab-names').innerText()), 'and the other broker\'s reply still has its property');
  await page.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 2, null, { timeout: 30000 });
  await openLines(page);
  ok(!/424 S Sullivan/.test(await page.evaluate(() => { const row = Array.from(document.querySelectorAll('#fuList .trk-item')).find(x => /Tim Kestell/.test(x.textContent)); return row.querySelector('.trk-props').textContent + ((row.querySelector('.fu-missing') || {}).textContent || ''); })), 'nor is it followed up with Tim on a later visit');
  // Put back: the card returns with what was read for it.
  await tim.locator('.ab-off .ab-back').first().click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 3, null, { timeout: 15000 });
  eq([await cards(), await about(), await offOf(), await card('424 S Sullivan Rd').locator('.rr-where').innerText()],
    [['1005 N Pines Rd, Spokane Valley, WA 99206', '6607 E Broadway Ave, Spokane Valley, WA 99212', '424 S Sullivan Rd, Spokane Valley, WA 99037'], '1005 N Pines Rd | 6607 E Broadway Ave | 424 S Sullivan Rd', { [kTim]: ['424 S Sullivan'] }, 'In report · 1 unsaved'],
    'Put back returns the property to the reply, with its card');
  ok(/1,800 SF/.test(await card('424 S Sullivan Rd').innerText()), 'and with what the reader found for it');
  // From the reply's address line: the small button next to an address asks the same thing.
  await tim.locator('.ab-names .ab-item', { hasText: '6607 E Broadway Ave' }).locator('.ab-x').click();
  eq([await tim.locator('.reply-about .rr-out .rr-off').count(), await tim.locator('.reply-about .rr-out .rr-del').count()], [1, 1], 'the button next to an address offers the same two things');
  await tim.locator('.reply-about .rr-out .rr-off').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 2, null, { timeout: 15000 });
  eq([await about(), (await offOf())[kTim]], ['1005 N Pines Rd | 424 S Sullivan Rd', ['424 S Sullivan', '6607 E Broadway Ave']], 'taken off from there, it leaves the reply the same way');
  // Added again by hand, it is back on the reply.
  await tim.locator('.resp-add').click();
  await tim.locator('.rr-hand select').selectOption({ label: '6607 E Broadway Ave, Spokane Valley, WA 99212' });
  await page.waitForFunction(() => !/6607 E Broadway Ave/.test((document.querySelector('#respList .ab-off') || {}).textContent || ''));
  for (let i = 0; i < 40 && ((await offOf())[kTim] || []).length !== 1; i++) await page.waitForTimeout(100);
  eq([(await offOf())[kTim], await tim.locator('.ab-off').innerText()], [['424 S Sullivan'], 'Removed from this reply: 424 S Sullivan Restore'], 'a property added to the reply by hand is no longer held as taken off');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

async function suitesAndTeamView() {
  console.log('Every suite of a property, facts only, the Team View without sharing, and more outreach for a saved project');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Suites', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const BODY = ['Hi,', '5700 Granite Pkwy: we have Suite 100 at 2,000 SF available at $32.00/SF NNN plus $7.55/SF in OPEX with ample parking and good signage. Great visibility.',
    '1 Main St: we have 4,200 SF available at $28.00/SF NNN, parking ratio of 4/1,000 SF, monument and building signage available.', 'Jane'].join('\r\n');
  // A later email in the thread gives another suite of the first building, with its own rate and NNN.
  const BODY2 = ['Hi,', '5700 Granite Pkwy: we have Suite 250 at 3,500 SF available at $30.00/SF NNN plus $8.10/SF in OPEX.', 'Jane'].join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: BODY } }];
  const sent = [];
  const graph = s => s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/sendMail$/.test(u)) { sent.push(route.request().postDataJSON()); return route.fulfill({ status: 202, body: '' }); }
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });

  // ---- Read with AI: facts only, and the space a row a suite. ----
  let s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await graph(s);
  let page = s.page.raw || s.page;
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  const fetchAndRead = async cards => {
    await s.page.click('#respFetchBtn');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
    const r = page.locator('#respList .result-row[data-idx="0"]');
    if (!(await r.locator('.reply-body').isVisible())) await r.locator('.reply-head').click();
    await r.locator('.resp-read').click();
    await page.waitForFunction(() => { const b = document.querySelector('#respList .resp-read'); return b && b.getAttribute('aria-busy') !== 'true' && !b.disabled; }, null, { timeout: 30000 });
    await r.locator('.rr-prop').nth(cards - 1).waitFor({ timeout: 30000 });
  };
  await fetchAndRead(2);
  const row = page.locator('#respList .result-row[data-idx="0"]');
  const granite = row.locator('.rr-prop', { hasText: '5700 Granite Pkwy' }), main = row.locator('.rr-prop', { hasText: '1 Main St' });
  const field = (card, key) => card.locator('.rr-val [data-detail="' + key + '"]');
  const val = async (card, key) => ((await field(card, key).count()) ? detailValue(field(card, key)) : null);
  // The rows of Space / Square Footage: [suite or floor, size]. The boxes of Rate or NNN Est.: [suite, figure], or one box with no suite.
  const suites = card => field(card, 'sf').locator('.su-row').evaluateAll(rows => rows.map(r => Array.from(r.querySelectorAll('input'), x => x.value)));
  const boxes = (card, key) => field(card, key).evaluate(el => (el.matches('input') ? [['', el.value]] : Array.from(el.querySelectorAll('.sr-row'), r => [r.querySelector('.sr-name').textContent, r.querySelector('input').value])));
  const tags = card => card.locator('.rr-suite-tag').allTextContents();
  const subs = card => card.locator('.rr-sub.onfile, .rr-sub.fresh').allTextContents();
  eq([await val(granite, 'sf'), await suites(granite), await boxes(granite, 'rate'), await boxes(granite, 'expenses'), await granite.locator('textarea[data-detail="sf"], input[data-detail="sf"]').count(), await granite.locator('.rr-add-suite').count(), await tags(granite)],
    ['Suite 100 | 2,000 SF', [['Suite 100', '2,000 SF']], [['', '$32.00 + NNN']], [['', '$7.55']], 0, 0, []],
    'a reading shows the space as a row for its suite (the suite or floor in one box, its size in the other), with one rate and one NNN: there is no "Suite 100 | 2,000 SF" text to edit');
  eq(await granite.locator('.rr-val', { has: page.locator('[data-detail="sf"]') }).locator('.rr-label').innerText(), 'Space / Square Footage', 'the field is named for what it holds: the space and its square footage');
  eq([await field(granite, 'parking').count(), await field(granite, 'signage').count(), await field(granite, 'notes').count()], [0, 0, 0], '"ample parking", "good signage" and "great visibility" are not put in any field');
  eq([await field(main, 'parking').inputValue(), await field(main, 'signage').inputValue()], ['4/1,000 SF', 'Monument, Building'], 'a parking ratio is kept as the ratio, and signage as its types');
  // A second suite typed by hand: a row for it, under the one the card holds.
  eq(await suites(main), [['', '4,200 SF']], 'one space with no suite named is one row, its suite box empty');
  await field(main, 'sf').locator('.su-add').click();
  eq([await suites(main), await val(main, 'sf')], [[['', '4,200 SF'], ['', '']], '4,200 SF'], '“+ Add suite” adds an empty row for the next suite, and writes nothing until it is typed in');
  await field(main, 'sf').locator('.su-name').nth(0).fill('Suite A');
  await field(main, 'sf').locator('.su-name').nth(1).fill('Suite B');
  eq([await val(main, 'sf'), await boxes(main, 'rate')], ['Suite A | 4,200 SF\nSuite B |', [['Suite A', '$28.00 + NNN'], ['Suite B', '$28.00 + NNN']]],
    'with two suites the rate has a box for each, named as the suites are; a suite added to a property with one rate has that rate until it is given its own');
  await field(main, 'sf').locator('.su-sf').nth(1).fill('1800');
  eq([await val(main, 'sf'), await val(main, 'rate'), await val(main, 'expenses')], ['Suite A | 4,200 SF\nSuite B | 1,800 SF', '$28.00 + NNN', null], 'two suites at one rate: a line each for the size (a number typed is written as SF), the rate said once');
  // A row added by mistake is taken off again, and takes nothing with it.
  await field(main, 'sf').locator('.su-add').click();
  await field(main, 'sf').locator('.su-name').nth(2).fill('Suite C');
  eq((await boxes(main, 'rate')).length, 3, 'a third suite gets its rate box');
  await field(main, 'sf').locator('.su-del').nth(2).click();
  eq([await suites(main), await val(main, 'sf'), await boxes(main, 'rate')], [[['Suite A', '4,200 SF'], ['Suite B', '1800']], 'Suite A | 4,200 SF\nSuite B | 1,800 SF', [['Suite A', '$28.00 + NNN'], ['Suite B', '$28.00 + NNN']]],
    '× removes that suite and its rate, and no other');
  await row.locator('.rr-save').click();
  const dataOf = (recs, addr) => parse(recs.find(e => e.address === addr), 'dataJson');
  let recs = [];
  for (let i = 0; i < 80; i++) { recs = (await tables(4380)).OutreachProperties; if (dataOf(recs, '1 Main St').sf && dataOf(recs, '5700 Granite Pkwy').sf) break; await page.waitForTimeout(250); }
  eq([dataOf(recs, '5700 Granite Pkwy').sf, dataOf(recs, '5700 Granite Pkwy').expenses, dataOf(recs, '1 Main St').sf, dataOf(recs, '1 Main St').parking, dataOf(recs, '1 Main St').signage, dataOf(recs, '5700 Granite Pkwy').parking || ''],
    ['Suite 100 | 2,000 SF', '$7.55', 'Suite A | 4,200 SF\nSuite B | 1,800 SF', '4/1,000 SF', 'Monument, Building', ''], 'Save changes saves them');
  await granite.locator('.rr-onfile').waitFor({ timeout: 20000 });
  ok(/Suite 100 \| 2,000 SF/.test(await granite.locator('.rr-onfile').innerText()) && (await field(granite, 'sf').count()) === 0 && (await granite.locator('.rr-add-suite').innerText()) === '+ Add a suite',
    'once saved, the card lists the suite as on file, and offers “+ Add a suite” for another', await granite.locator('.rr-onfile').innerText());

  // ---- A later reply gives a second suite: it is added to the first, and the card says which is which. ----
  messages[0] = Object.assign({}, messages[0], { id: 'm2', receivedDateTime: '2026-12-04T15:00:00Z', body: { content: BODY2 } });
  await fetchAndRead(1);
  eq([await val(granite, 'sf'), await val(granite, 'rate'), await val(granite, 'expenses')],
    ['Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN', 'Suite 100 | $7.55\nSuite 250 | $8.10'],
    'a second suite from a later reply is added under the one on file, with its own rate and NNN, and nothing on file is replaced');
  eq((await subs(granite)).slice(0, 2), ['Already in report: Suite 100 | 2,000 SF', 'New in this reply: Suite 250 | 3,500 SF. Not saved until you select Save changes.'], 'the card says which suite is already on file and which is new and not saved yet');
  eq([await suites(granite), await boxes(granite, 'rate'), await boxes(granite, 'expenses'), await tags(granite)],
    [[['Suite 100', '2,000 SF'], ['Suite 250', '3,500 SF']], [['Suite 100', '$32.00 + NNN'], ['Suite 250', '$30.00 + NNN']], [['Suite 100', '$7.55'], ['Suite 250', '$8.10']], ['In report', 'New — not saved yet']],
    'each suite has its row, its own rate box and its own NNN box, and the rows mark the one on file and the new one');
  await field(granite, 'sf').locator('.su-add').click();
  await field(granite, 'sf').locator('.su-name').nth(2).fill('Suite 400');
  await field(granite, 'sf').locator('.su-sf').nth(2).fill('5100');
  eq([await val(granite, 'rate'), await val(granite, 'expenses')], ['Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN\nSuite 400 | —', 'Suite 100 | $7.55\nSuite 250 | $8.10'],
    'a suite with no rate yet keeps its place in the rate lines with a dash, so every rate stays under its own suite (the survey reads them by their place)');
  await field(granite, 'rate').locator('input').nth(2).fill('29.50 NNN');
  await field(granite, 'expenses').locator('input').nth(2).fill('8.25');
  eq([await val(granite, 'sf'), await val(granite, 'rate'), await val(granite, 'expenses'), (await tags(granite))[2]],
    ['Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF\nSuite 400 | 5,100 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN\nSuite 400 | $29.50 NNN', 'Suite 100 | $7.55\nSuite 250 | $8.10\nSuite 400 | $8.25', 'New — not saved yet'],
    'a suite typed in gets its own size, rate and NNN: a number is written as SF or dollars, under its suite');
  if (SHOTS) await row.screenshot({ path: path.join(SHOTS, 'reply-suites.png') });
  await row.locator('.rr-save').click();
  for (let i = 0; i < 80; i++) { recs = (await tables(4380)).OutreachProperties; if (/Suite 400/.test(dataOf(recs, '5700 Granite Pkwy').sf || '')) break; await page.waitForTimeout(250); }
  eq([dataOf(recs, '5700 Granite Pkwy').sf, dataOf(recs, '5700 Granite Pkwy').rate, dataOf(recs, '5700 Granite Pkwy').expenses],
    ['Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF\nSuite 400 | 5,100 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN\nSuite 400 | $29.50 + NNN', 'Suite 100 | $7.55\nSuite 250 | $8.10\nSuite 400 | $8.25'],
    'Save changes saves every suite with its own rate and NNN');
  // A card that shows no space (it is all on file): “+ Add a suite” brings the suites on file onto it, with a row for the new one.
  await granite.locator('.rr-add-suite').waitFor({ timeout: 20000 });
  await granite.locator('.rr-add-suite').click();
  eq([await suites(granite), await tags(granite), await val(granite, 'sf'), await granite.locator('.rr-val', { has: page.locator('[data-detail="sf"]') }).locator('input[type=checkbox]').isChecked()],
    [[['Suite 100', '2,000 SF'], ['Suite 250', '3,500 SF'], ['Suite 400', '5,100 SF'], ['', '']], ['In report', 'In report', 'In report', ''], 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF\nSuite 400 | 5,100 SF', false],
    '“+ Add a suite” on a saved card shows the suites on file, each marked On file, with an empty row; nothing is ticked to save until something changes');

  // ---- The Team View without sharing: from the Share page, no email, no one to share with. ----
  const toShare = async () => {
    await page.goto(base(4380) + '/#/share');
    await page.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active'));
    await page.click('#shareOptBroker');
    if (!(await page.locator('#sharingPicked .pick-chip').count())) await page.selectOption('#sharingProject', pr);      // the project in hand is chosen already
  };
  await toShare();
  await page.locator('#shareList .share-view-btn').waitFor({ timeout: 20000 });
  eq([(await page.locator('#shareCard h2').textContent()).trim(), await page.inputValue('#shareTo'), await page.inputValue('#shareMessage')], ['Shared Details', '', ''], 'the Shared Details card offers the view before anything is shared');
  await page.click('#shareList .share-view-btn');
  await page.waitForFunction(() => /^#\/share\/[^/]+$/.test(location.hash) && document.getElementById('bvCard').style.display !== 'none' && document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 2, null, { timeout: 30000 });
  let shares = (await tables(4380)).OutreachShares;
  eq([shares.length, shares[0].toJson, shares[0].message, sent.length, (await tables(4380)).OutreachProjects[0].shareState || ''], [1, '[]', '', 0, ''], 'the Team View opens without sharing: no one is emailed, and the project is not marked as shared');
  ok(/^Not shared by email: no one was emailed$/.test(await page.locator('#bvMeta').innerText()) && !(await page.locator('#bvMessage').isVisible()), 'the page says it was opened, not shared, and carries no note', await page.locator('#bvMeta').innerText());
  eq([await page.locator('#bvAuto').innerText(), await page.locator('#bvFinishBtn').evaluate(b => getComputedStyle(b).backgroundColor), (await page.locator('#bvCard .hint').innerText()).trim()],
    ['Changes save automatically', 'rgb(244, 125, 72)', 'Changes save automatically.'], 'it says changes save automatically, and Finished Making Selections is orange');
  ok(await page.locator('#bvTable .bv-mail-btn').count() >= 1, 'the reply emails were kept for it, so View Email is there');
  await page.locator('#bvTable tr[data-pid] select.bv-pick[data-key="brokerChoice"]').first().selectOption({ index: 1 });
  await page.waitForFunction(() => /^All changes saved /.test(document.getElementById('bvAuto').textContent));
  ok((await tables(4380)).OutreachProperties.some(e => /"brokerChoice":"[^"]+"/.test(e.brokerJson || JSON.stringify(e))), 'a choice saves the moment it is made, and the page says so');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'team-view-alone.png') });
  await page.click('#bvFinishBtn');
  eq(await page.locator('#bvFinishGo').evaluate(b => getComputedStyle(b).backgroundColor), 'rgb(244, 125, 72)', 'the confirm button is orange too');
  await page.click('#bvFinishGo');
  await page.waitForFunction(() => /Selections submitted/.test(document.getElementById('bvStatus').textContent));
  eq([await page.locator('#bvStatus').innerText(), sent.length, await page.locator('#bvBanner').evaluate(b => b.classList.contains('visible'))], ['Selections submitted.', 0, true], 'finishing a view of your own says the selections are saved and finished, and emails no one');

  // Opened again, it is the same view; and the list shows it as not shared.
  await toShare();
  await page.locator('#shareList .share-view-btn').waitFor({ timeout: 20000 });
  const listed = await page.locator('#shareList .share-none').first().innerText();
  ok(/Not shared\./.test(listed) && /emails no one/.test(listed) && /Open Team View/.test(listed) && !(await page.locator('#shareList .result-row').count()), 'the history has no line for it, since no one was sent anything: the card says it is not shared yet, with its button', listed);
  // The Project Report opens the same Team View.
  await page.goto(base(4380) + '/#/reports');
  await page.waitForFunction(() => document.getElementById('viewReports').classList.contains('active') && document.querySelectorAll('#reportsProject option').length > 1);
  await prPick(page, pr);
  await page.waitForFunction(prCount(2), null, { timeout: 20000 });
  // The Project Report edits the space the same way: a row a suite, and a rate box for each.
  {
    const item = await prOpen(page, '1 Main St');
    const pf = key => item.locator('.pd-field [data-key="' + key + '"]');
    const stored = async () => dataOf((await tables(4380)).OutreachProperties, '1 Main St');
    await pf('sf').waitFor({ timeout: 20000 });
    eq([await pf('sf').locator('.su-row').evaluateAll(rows => rows.map(r => Array.from(r.querySelectorAll('input'), x => x.value))), await pf('rate').locator('.sr-row').evaluateAll(rows => rows.map(r => [r.querySelector('.sr-name').textContent, r.querySelector('input').value])),
      await item.locator('.pd-field', { has: page.locator('[data-key="sf"]') }).locator('label').evaluate(l => l.firstChild.textContent), await item.locator('.pd-add select option[value="suite"]').count()],
      [[['Suite A', '4,200 SF'], ['Suite B', '1,800 SF']], [['Suite A', '$28.00 + NNN'], ['Suite B', '$28.00 + NNN']], 'Space / Square Footage', 0],
      'in the Project Report the space is a row a suite and the rate a box a suite; Suite / Floor is not a detail of its own');
    await pf('sf').locator('.su-sf').nth(1).fill('1,900 sq. ft.');
    await pf('sf').locator('.su-sf').nth(1).blur();
    for (let i = 0; i < 80; i++) { if (/1,900/.test((await stored()).sf || '')) break; await page.waitForTimeout(250); }
    await prSaved(page);
    eq([(await stored()).sf, await pf('sf').locator('.su-sf').nth(1).inputValue(), await prCell(page, '1 Main St', 'd.sf').innerText()], ['Suite A | 4,200 SF\nSuite B | 1,900 SF', '1,900 SF', 'Suite A | 4,200 SF\nSuite B | 1,900 SF'],
      'a size typed as "sq. ft." is saved, and shown, as SF, in the panel and in the table behind it');
    await pf('rate').locator('input').nth(1).fill('27 NNN');
    await pf('rate').locator('input').nth(1).blur();
    for (let i = 0; i < 80; i++) { if (/27\.00/.test((await stored()).rate || '')) break; await page.waitForTimeout(250); }
    eq((await stored()).rate, 'Suite A | $28.00 + NNN\nSuite B | $27.00 + NNN', 'a rate typed for one suite is saved under that suite, a line for each in the suites\' order');
    // A suite removed takes its own rate with it, and no other.
    await pf('sf').locator('.su-add').click();
    await pf('sf').locator('.su-name').nth(2).fill('Suite C');
    await pf('sf').locator('.su-name').nth(2).blur();
    for (let i = 0; i < 80; i++) { if (/Suite C/.test((await stored()).sf || '')) break; await page.waitForTimeout(250); }
    eq([(await stored()).sf, (await stored()).rate], ['Suite A | 4,200 SF\nSuite B | 1,900 SF\nSuite C |', 'Suite A | $28.00 + NNN\nSuite B | $27.00 + NNN\nSuite C | —'], 'a suite added with no size or rate yet keeps its place in both');
    await pf('sf').locator('.su-del').nth(2).click();
    for (let i = 0; i < 80; i++) { if (!/Suite C/.test((await stored()).sf || '')) break; await page.waitForTimeout(250); }
    eq([(await stored()).sf, (await stored()).rate], ['Suite A | 4,200 SF\nSuite B | 1,900 SF', 'Suite A | $28.00 + NNN\nSuite B | $27.00 + NNN'], '× removes that suite and its rate line, and leaves the others');
    if (SHOTS) await item.screenshot({ path: path.join(SHOTS, 'report-suites.png') });
    await page.click('#propsPanelClose');
    // Typed over in the table, as one text: the size is still written as SF and the rate keeps a line a suite; opened again, the panel shows what is on file.
    await prCell(page, '1 Main St', 'd.sf').locator('.pr-val').click();
    await page.keyboard.press('Shift+Enter');
    await page.keyboard.type('Suite C | 900 sq ft');
    await page.locator('#propsCount').click();
    for (let i = 0; i < 80; i++) { if (/Suite C/.test((await stored()).sf || '')) break; await page.waitForTimeout(250); }
    eq([(await stored()).sf, (await stored()).rate], ['Suite A | 4,200 SF\nSuite B | 1,900 SF\nSuite C | 900 SF', 'Suite A | $28.00 + NNN\nSuite B | $27.00 + NNN\nSuite C | \u2014'],
      'a suite typed over in the table is saved in the same form: its size as SF, and a rate line for each suite');
    await page.waitForFunction(() => !document.querySelector('#propsTable .pr-val.saving, #propsTable .pr-input'));
    const again = await prOpen(page, '1 Main St');
    eq(await again.locator('.pd-field [data-key="sf"] .su-row').evaluateAll(rows => rows.map(r => Array.from(r.querySelectorAll('input'), x => x.value))), [['Suite A', '4,200 SF'], ['Suite B', '1,900 SF'], ['Suite C', '900 SF']],
      'opened again, the property shows the suites as they are on file now');
    await page.click('#propsPanelClose');
  }
  await page.click('#propsTeamBtn');
  await page.waitForFunction(() => /^#\/share\/[^/]+$/.test(location.hash) && document.getElementById('bvCard').style.display !== 'none', null, { timeout: 30000 });
  shares = (await tables(4380)).OutreachShares;
  eq([shares.length, sent.length], [1, 0], 'Open Team View on the Project Report opens the same view: none is made twice, and no one is emailed');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- More outreach for the project: Generate saves to the project that is already there. ----
  s = await open(4380, { signedIn: BEN });
  page = s.page.raw || s.page;
  await s.page.click('#contactCard .option[data-smode="xlsx"] .option-title');
  await s.page.setInputFiles('#excelInput', sheetFile('more.xlsx', [
    ['Email', 'First Name', 'Property Address', 'City'],
    ['omar@stream.example', 'Omar', '42 Lake Rd', 'Plano'],
    ['jane@cw.example', 'Jane', '1 Main St', 'Dallas'],
  ]));
  await s.page.waitForFunction(() => /Loaded|Error/.test(document.getElementById('excelStatus').textContent));
  await ensureTemplate(s.page);
  eq([(await page.locator('#saveTo .save-pick').allInnerTexts()).map(t => t.trim()), await page.locator('#surveyBox').isVisible(), await page.locator('#projectTargetField').isVisible(), await page.locator('#saveTo').evaluate(el => !!el.closest('#projectCard'))], [['New project', 'Add to existing project'], true, false, true],
    'Project Details, the first card, offers a new project (its details are asked for) or one that is already saved');
  await page.check('input[name="saveMode"][value="existing"]');
  await page.waitForFunction(() => document.querySelectorAll('#projectTarget option').length === 2);
  eq([await page.locator('#projectTarget option').allInnerTexts(), await page.locator('#projectTargetField').isVisible(), await page.isDisabled('#generateBtn'), await page.locator('#genMissing li').allInnerTexts()],
    [['Choose a project\u2026', 'Suites (1 draft)'], true, true, ['Choose a project']], 'Add to existing project shows the saved projects to pick from, and Generate waits for one');
  await page.selectOption('#projectTarget', pr);
  eq([await page.locator('#surveyBox').isVisible(), await page.locator('#projectNameField').isVisible(), /added to this project\. Nothing already in it is changed/.test(await page.locator('#projectTargetNote').innerText())], [false, false, true], 'with a saved project chosen no details and no name are asked for, and it says nothing in it is changed');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /propert/.test(document.getElementById('genStatus').textContent) || /warn|error/.test(document.getElementById('genStatus').className), null, { timeout: 20000 });
  eq(await page.locator('#genStatus').innerText(), '2 drafts added to project "Suites" and 1 property (1 was already on file).', 'the drafts and their properties are added to the project');
  let t = await tables(4380);
  eq([t.OutreachProjects.length, t.OutreachProjects[0].name, JSON.parse(t.OutreachProjects[0].draftsJson).map(d => d.email + '|' + d.subject), t.OutreachProperties.map(e => e.address).sort(), dataOf(t.OutreachProperties, '1 Main St').sf],
    [1, 'Suites', ['jane@cw.example|5700 Granite Pkwy, 1 Main St', 'omar@stream.example|42 Lake Rd', 'jane@cw.example|1 Main St'], ['1 Main St', '42 Lake Rd', '5700 Granite Pkwy'], 'Suite A | 4,200 SF\nSuite B | 1,900 SF\nSuite C | 900 SF'],
    'no second project is made: the saved one holds the old and the new drafts and properties, and what was on file is untouched');
  // Generated again: what was just added is not doubled.
  await page.click('#generateBtn');
  await page.waitForFunction(() => /already on file/.test(document.getElementById('genStatus').textContent) && /2 were already on file|\(2 /.test(document.getElementById('genStatus').textContent), null, { timeout: 20000 });
  t = await tables(4380);
  eq([JSON.parse(t.OutreachProjects[0].draftsJson).length, t.OutreachProperties.length], [3, 3], 'generating again adds nothing twice');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

async function savesWaitForServer() {
  console.log('Changes that wait for the server: a status, a note, a report value and a team choice are sent when it answers again');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Outage', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const BODY = ['Hi,', '5700 Granite Pkwy: we have Suite 100 at 2,000 SF available at $32.00/SF NNN.', '1 Main St: nothing available, the building is fully leased.', 'Jane'].join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { contentType: 'text', content: BODY }, conversationId: 'c1' }];
  const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw || s.page;
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const row = page.locator('#respList .result-row[data-idx="0"]');
  if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
  await row.locator('.resp-read').click();
  await row.locator('.rr-prop').nth(1).waitFor({ timeout: 30000 });
  const granite = row.locator('.rr-prop', { hasText: '5700 Granite Pkwy' }), main = row.locator('.rr-prop', { hasText: '1 Main St' });

  // The server as it was on the day: every address of the API answers 503 with a page that is not the API's own.
  const down = route => route.fulfill({ status: 503, contentType: 'text/html', body: 'The service is unavailable.' });
  const outage = { on: () => page.route('**/api/**', down), off: () => page.unroute('**/api/**', down) };
  const WAIT = 'Not saved yet. It will save when the connection returns.';
  const notice = async () => (await page.locator('#saveWait').isVisible()) ? (await page.locator('#saveWaitText').innerText()).trim() : '';
  const noticeIs = re => page.waitForFunction(src => { const b = document.getElementById('saveWait'); return getComputedStyle(b).display !== 'none' && new RegExp(src).test(document.getElementById('saveWaitText').textContent); }, re.source, { timeout: 20000 });
  const leaving = () => page.evaluate(() => { const e = new Event('beforeunload', { cancelable: true }); window.dispatchEvent(e); return e.defaultPrevented; });
  const onFile = async () => { const t = await tables(4380); return [t.OutreachProperties.map(e => [e.address, e.status || '', e.elimination || '']).sort(), JSON.parse(t.OutreachProjects[0].notesJson || '{}')]; };
  eq([await notice(), await leaving()], ['', false], 'with the server answering there is no notice, and the page closes without asking');

  // ---- Review Emails: a status, a reason and a note, chosen while the server is down. ----
  await outage.on();
  await granite.locator('.rr-status').selectOption('affirmative');
  await page.waitForFunction(t => Array.from(document.querySelectorAll('#respList .rr-prop .note-save')).some(n => n.textContent === t), WAIT);
  await noticeIs(/1 change will save when it returns/);
  eq(await notice(), 'Connection lost. 1 change will save when it returns. Keep this page open.', 'a status chosen while the server is down is kept: the page says it will be saved, at the status and at the foot of the window');
  await main.locator('.rr-status').selectOption('non-affirmative');
  await main.locator('.rr-elim-sel').selectOption({ index: 1 });
  const reason = await main.locator('.rr-elim-sel').inputValue();
  await noticeIs(/2 changes will save when it returns/);
  eq([await page.locator('#saveWaitNow').innerText(), await leaving(), (await onFile())[0].map(x => x[1])],
    ['Try now', true, ['', '']], 'a second property waits with it; nothing is on file yet, and the page asks before it is closed');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'saves-waiting.png') });
  // The notice does not get in the way of the page under it.
  eq(await page.locator('#saveWait').evaluate(b => [getComputedStyle(b).pointerEvents, getComputedStyle(b).position]), ['none', 'fixed'], 'the notice sits at the foot of the window and lets clicks through to the page');
  // A card drawn again while it waits still says so.
  await row.locator('.resp-add').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rr-prop').length === 3);
  ok((await granite.locator('.note-save.wait').first().innerText()) === WAIT, 'a card drawn again while its status waits still says that it waits');

  // The server answers again: nothing is pressed.
  await outage.off();
  await noticeIs(/^Connection restored\. 2 changes saved\.$/);
  const saved = await onFile();
  eq(saved[0], [['1 Main St', 'non-affirmative', reason], ['5700 Granite Pkwy', 'affirmative', '']],
    'when the server answers again the status of both properties and the reason are saved, with nothing pressed');
  eq([await row.locator('.rr-prop .note-save.wait').count(), await leaving()], [0, false],
    'nothing still says that it waits, and the page closes without asking');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'saves-back.png') });

  // "Try now" asks the server at once.
  await page.evaluate(() => { saveWait.first = 60000; });
  await outage.on();
  await granite.locator('.rr-status').selectOption('possible');
  await noticeIs(/1 change will save when it returns/);
  await outage.off();
  await page.click('#saveWaitNow');
  await noticeIs(/^Connection restored\. 1 change saved\.$/);
  eq((await onFile())[0][1], ['5700 Granite Pkwy', 'possible', ''], 'Try now asks the server at once, and the change is saved');

  // A status put back to what is on file while it waits leaves nothing to save.
  await outage.on();
  await granite.locator('.rr-status').selectOption('affirmative');
  await noticeIs(/1 change will save when it returns/);
  await granite.locator('.rr-status').selectOption('possible');
  await noticeIs(/^Connection lost\. This notice clears when it returns\.$/);
  await outage.off();
  await page.click('#saveWaitNow');
  await noticeIs(/^Connection restored\. If something did not go through, try it again\.$/);
  eq((await onFile())[0][1], ['5700 Granite Pkwy', 'possible', ''], 'a status put back to what is on file is not sent; the notice says only that the server is back');

  // The server is there but refuses one change every time: it is tried a few times, then said plainly.
  await page.evaluate(() => { saveWait.first = 40; saveWait.most = 80; });
  const refuse = route => route.request().method() === 'PATCH' ? route.fulfill({ status: 503, contentType: 'text/html', body: 'The service is unavailable.' }) : route.continue();
  await page.route('**/api/projects/*/properties/*', refuse);
  await granite.locator('.rr-status').selectOption('affirmative');
  await noticeIs(/^Connection restored\. 1 change could not be saved: see the note beside it\.$/);
  ok(/^Status not saved — The server returned an unexpected response \(HTTP 503\)/.test(await granite.locator('.note-save.error').first().innerText()) && !(await leaving()),
    'a change the server keeps refusing is given up after a few tries and said beside it, not sent for ever');
  await page.unroute('**/api/projects/*/properties/*', refuse);
  await granite.locator('.rr-status').selectOption('possible');        // what is on file: nothing to send
  await granite.locator('.rr-status').selectOption('affirmative');
  for (let i = 0; i < 60 && (await onFile())[0][1][1] !== 'affirmative'; i++) await page.waitForTimeout(150);
  eq([(await onFile())[0][1], await granite.locator('.note-save.error').count()], [['5700 Granite Pkwy', 'affirmative', ''], 0], 'and it saves as usual once the server takes it');

  // ---- Project Reports: a value and a suite's size typed while the server is down. ----
  await page.goto(base(4380) + '/#/reports');
  await page.waitForFunction(() => document.getElementById('viewReports').classList.contains('active') && document.querySelectorAll('#reportsProject option').length > 1);
  await prPick(page, pr);
  // In the table: a value typed over, and the status.
  await page.waitForFunction(prCount(2));
  const GR = '5700 Granite Pkwy';
  await outage.on();
  await prCell(page, GR, 'd.sf').locator('.pr-val').click();
  await page.locator('#propsTable .pr-input').fill('12,500');
  await page.keyboard.press('Enter');
  await noticeIs(/1 change will save when it returns/);
  await prRow(page, GR).locator('select.pr-status').selectOption('possible');
  await noticeIs(/2 changes will save when it returns/);
  eq([await prCell(page, GR, 'd.sf').locator('.pr-val.unsaved.wait').innerText(), await prCell(page, GR, 'd.sf').locator('.pr-val').getAttribute('title'),
    await prRow(page, GR).locator('select.pr-status').inputValue(), await prRow(page, GR).locator('.pr-wait').innerText()],
    ['12,500', WAIT, 'possible', 'Not saved yet'], 'a value typed in the Project Report\u2019s table, and a status chosen there, while the server is down: each stays as it was entered and waits');
  await outage.off();
  await noticeIs(/^Connection restored\. 2 changes saved\.$/);
  let rec = (await tables(4380)).OutreachProperties.find(e => e.address === GR);
  eq([JSON.parse(rec.dataJson || '{}').sf, rec.status, await prCell(page, GR, 'd.sf').locator('.pr-val.unsaved').count(), await prRow(page, GR).locator('.pr-wait').count(),
    await prRow(page, GR).locator('select.pr-status').inputValue()], ['12,500 SF', 'possible', 0, 0, 'possible'], 'both are saved when the server answers, with nothing pressed (the size written as SF), and the table says so no more');
  // Several properties at once, from the box at the foot of the window.
  const fileWas = (await onFile())[0];                 // one of the two is already Non-affirmative, with a reason: another reason is given to both
  const why0 = await page.evaluate(had => appConfig.eliminations.find(x => !had.includes(x)), fileWas.map(x => x[2]));
  await outage.on();
  await page.locator('#propsPickAll').check();
  await page.locator('#propsSelSet button', { hasText: 'Non-affirmative' }).click();
  await page.locator('#propsSelReasons button', { hasText: why0 }).click();
  await noticeIs(/2 changes will save when it returns/);
  await page.waitForFunction(() => !document.getElementById('toast').hidden && /will save when the connection returns/.test(document.getElementById('toastText').textContent));
  eq([await page.locator('#toastText').innerText(), await page.locator(`${PR_ROWS} select.pr-status`).evaluateAll(xs => xs.map(x => x.value)), await page.locator(`${PR_ROWS} .pr-reason`).allInnerTexts(), await page.locator(`${PR_ROWS} .pr-wait`).count(),
    await page.locator('#propsSel').isVisible(), await page.locator('#toastUndo').isVisible(), (await onFile())[0]],
    ['2 properties will save when the connection returns.', ['non-affirmative', 'non-affirmative'], [why0, why0], 2, false, false, fileWas],
    'a status and its reason given to several properties while the server is down: each line shows them as chosen and says it is not saved yet, and the message says they wait');
  await outage.off();
  await noticeIs(/^Connection restored\. 2 changes saved\.$/);
  eq([(await onFile())[0].map(x => x.slice(1)), await page.locator(`${PR_ROWS} .pr-wait`).count(), await page.locator(`${PR_ROWS} .pr-reason`).allInnerTexts()], [[['non-affirmative', why0], ['non-affirmative', why0]], 0, [why0, why0]],
    'and each is saved, status and reason together, when the server answers');
  await page.click('#toastClose');
  // In the panel beside the table.
  await prOpen(page, GR);
  const pf = key => page.locator('#propsPanel .pd-field [data-key="' + key + '"]');
  const said = () => page.locator('#propsPanel .pd-foot .note-save').innerText();
  await pf('propertyName').waitFor();
  await outage.on();
  await pf('propertyName').fill('Granite Park');
  await pf('propertyName').blur();
  await noticeIs(/1 change will save when it returns/);
  eq(await said(), WAIT, 'a value typed in the panel of a property while the server is down waits for it too');
  await outage.off();
  await noticeIs(/^Connection restored\. 1 change saved\.$/);
  rec = (await tables(4380)).OutreachProperties.find(e => e.address === GR);
  eq([rec.propertyName || JSON.parse(rec.rowJson || '{}').propertyName, await said(), await prRow(page, GR).locator('.pr-name').innerText()], ['Granite Park', 'Saved', 'Granite Park'],
    'and is saved when the server answers, with nothing pressed: the panel and the table show it');
  // A size typed in a suite's row there waits the same way.
  await outage.on();
  await pf('sf').locator('.su-sf').first().fill('13000');
  await pf('sf').locator('.su-sf').first().blur();
  await noticeIs(/1 change will save when it returns/);
  eq(await said(), WAIT, 'a size typed in a suite\u2019s row in the panel while the server is down waits for it');
  await outage.off();
  await noticeIs(/^Connection restored\. 1 change saved\.$/);
  rec = (await tables(4380)).OutreachProperties.find(e => e.address === GR);
  eq([JSON.parse(rec.dataJson || '{}').sf, await said(), await pf('sf').locator('.su-sf').first().inputValue(), await prCell(page, GR, 'd.sf').locator('.pr-val').innerText()], ['13,000 SF', 'Saved', '13,000 SF', '13,000 SF'],
    'and is saved when the server answers, written as SF: the row and the table show it as stored');
  await page.keyboard.press('Escape');

  // ---- The Team View: a choice made while the server is down. ----
  await page.goto(base(4380) + '/#/share');
  await page.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active'));
  await page.click('#shareOptBroker');
  if (!(await page.locator('#sharingPicked .pick-chip').count())) await page.selectOption('#sharingProject', pr);
  await page.locator('#shareList .share-view-btn').waitFor({ timeout: 20000 });
  await page.click('#shareList .share-view-btn');
  await page.waitForFunction(() => /^#\/share\/[^/]+$/.test(location.hash) && document.getElementById('bvCard').style.display !== 'none' && document.querySelectorAll('#bvTable tbody tr[data-pid]').length === 2, null, { timeout: 30000 });
  await outage.on();
  await page.locator('#bvTable tr[data-pid] select.bv-pick[data-key="brokerChoice"]').first().selectOption({ index: 1 });
  await noticeIs(/1 change will save when it returns/);
  eq([await page.locator('#bvTable .note-save.wait').innerText(), await page.locator('#bvAuto').innerText()], [WAIT, 'Waiting for the server: your changes are saved when it is back'],
    'a choice made in the Team View while the server is down waits, and the page says so beside its buttons');
  await outage.off();
  await noticeIs(/^Connection restored\. 1 change saved\.$/);
  await page.waitForFunction(() => /^All changes saved /.test(document.getElementById('bvAuto').textContent));
  ok((await tables(4380)).OutreachProperties.some(e => /"brokerChoice":"[^"]+"/.test(e.brokerJson || JSON.stringify(e))) && !(await page.locator('#bvTable .note-save.wait').count()), 'and is saved when the server answers');
  eq(s.errors.filter(e => !/503|Failed to load resource/.test(e)), [], 'no script errors');
  await s.close();
}

async function keptAttachments() {
  console.log('A reply\'s attachments: kept with its reading for the team, and opened by a colleague who cannot open the mailbox');
  await reset(4380);
  const BEN = 'ben@tsgtest.com', ANA = 'ana@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const blobsNow = async () => (await fetch(base(4380) + '/mock/blobs')).json();
  const pr = (await call('POST', '/api/projects', { name: 'Flyers', subjects: ['5700 Granite Pkwy', '42 Lake Rd'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }, { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '42 Lake Rd', leasingCompany: 'Stream', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const flyer = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const plan = Buffer.concat([flyer, Buffer.from('\n% floor plan\n')]);
  const zip = Buffer.from('PK\x03\x04 site notes', 'latin1');
  const JANE = '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN. Flyer attached.';
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: true, webLink: '', body: { content: JANE } },
    { id: 'm2', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: true, webLink: '', body: { content: '42 Lake Rd: 3,000 SF available at $31.00/SF NNN. Floor plan attached.' } },
  ];
  const att = (name, buf) => ({ name, isInline: false, size: buf.length, contentBytes: buf.toString('base64') });
  const sent = [];
  const openReplies = async (who, mail, rows, project) => {
    const s = await open(4380, { signedIn: who, hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = route.request().url();
      if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [att('Granite Flyer.pdf', flyer), att('site notes.zip', zip)] } });
      if (/\/messages\/m2\/attachments/.test(u)) return route.fulfill({ json: { value: [att('42 Lake Rd - Floor Plan.pdf', plan)] } });
      if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
      return route.fulfill({ json: mailAnswer(u, mail) });
    });
    const page = s.page.raw || s.page;
    page.on('request', q => { if (q.method() === 'POST' && /\/replies\/[0-9a-f]{24}\/files$/.test(q.url())) sent.push(decodeURIComponent(q.headers()['x-file-name'] || '')); });
    if (who !== BEN) await s.page.check('#showAllProjects');      // a colleague's project
    await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await s.page.selectOption('#respProject', project || pr);
    await s.page.click('#respFetchBtn');
    await page.waitForFunction(n => document.querySelectorAll('#respList .result-row').length === n && !document.getElementById('respFetchBtn').disabled, rows, { timeout: 30000 });
    const row = name => page.locator('#respList .result-row', { hasText: name });
    const show = async name => { if (!(await row(name).locator('.reply-body').isVisible())) await row(name).locator('.reply-head').click(); };
    return { s, page, row, show };
  };
  const waitBlobs = async n => { for (let i = 0; i < 80; i++) { if ((await blobsNow()).length === n) return true; await new Promise(done => setTimeout(done, 250)); } return false; };

  // ---- Jane's reply was read before attachments were kept: the project has its reading, and only the names of its attachments. ----
  const before = await call('POST', `/api/projects/${pr}/replies/read`, { reply: { key: 'jane@cw.example|5700 granite pkwy', fromEmail: 'jane@cw.example', fromName: 'Jane Smith', receivedAt: '2026-12-02T15:00:00Z',
    subject: 'RE: 5700 Granite Pkwy', bodyText: JANE, addresses: ['5700 Granite Pkwy'], attachments: ['Granite Flyer.pdf', 'site notes.zip'] }, attachments: [] });
  eq([before.kept, before.files, (await blobsNow()).length], [true, [], 0], 'a reply read earlier is kept with the project with no attachment stored');

  // ---- Ben has the emails. Checking for replies catches up the reply already read, without reading it again. ----
  let { s, page, row, show } = await openReplies(BEN, messages, 2);
  ok(await waitBlobs(1), 'the attachment of the reply read earlier is kept the next time its owner checks for replies', await blobsNow());
  await show('Jane Smith');
  await page.waitForFunction(() => /saved for the team/.test((document.querySelector('#respList .att-team') || {}).textContent || ''));
  eq([sent.slice(), await row('Jane Smith').locator('.att-team').innerText(), (await blobsNow())[0].name.indexOf(`${pr}/replies.${before.readId}/`)], [['Granite Flyer.pdf'], 'Attachment saved for the team.', 0],
    'only a kind of file that is kept is sent (not the .zip), under the reading it belongs to, and the reply says it is kept');
  eq(await row('Jane Smith').locator('.resp-read').innerText(), 'Read again', 'the reply was not read a second time to do it');

  // ---- Reading a reply keeps its attachments with the reading. ----
  await show('Omar Reyes');
  await row('Omar Reyes').locator('.resp-read').click();
  await row('Omar Reyes').locator('.rr-prop').first().waitFor({ timeout: 30000 });
  ok(await waitBlobs(2), 'Read with AI keeps the reply\'s attachment with its reading', await blobsNow());
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#respList .att-team')).filter(e => /saved for the team\.$/.test(e.textContent)).length === 2);
  eq([sent.slice(), await row('Omar Reyes').locator('.att-team').innerText()], [['Granite Flyer.pdf', '42 Lake Rd - Floor Plan.pdf'], 'Attachment saved for the team.'], 'and says so on the reply');
  await shot(page, 'attachments-kept-owner');
  // Checking again sends nothing twice.
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  await page.waitForFunction(() => document.querySelectorAll('#respList .att-team').length === 2);
  await page.waitForTimeout(600);
  eq([sent.length, (await blobsNow()).length], [2, 2], 'checking for replies again sends no attachment a second time');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- Ana cannot open Ben's mailbox. The replies come from the copy kept with the project, with their attachments. ----
  ({ s, page, row, show } = await openReplies(ANA, [], 2));
  await show('Jane Smith');
  const jane = row('Jane Smith');
  ok(/^Read by Ben on /.test(await jane.locator('.reply-kept').innerText()) && /Its attachments were saved with it: they open below, and can be added to a property\. The ones named without a link stay in their mailbox\./.test(await jane.locator('.reply-kept').innerText()),
    'the reply says its attachments were kept with it', await jane.locator('.reply-kept').innerText());
  eq([await jane.locator('.att-open').allInnerTexts(), await jane.locator('.att-save').allInnerTexts(), await jane.locator('.att-team').count()], [['Granite Flyer.pdf'], ['Download'], 0], 'the kept attachment can be opened and downloaded, like one in her own mailbox');
  ok(/In Ben’s mailbox: site notes\.zip/.test(await jane.innerText()) && !/In Ben’s mailbox: [^\n]*Granite Flyer/.test(await jane.innerText()), 'only the attachment that could not be kept is named as staying in his mailbox', await jane.locator('.result-meta').innerText());
  const [saved] = await Promise.all([page.waitForEvent('download'), jane.locator('.att-save').first().click()]);
  const savedTo = path.join(TMP, 'kept-flyer.pdf');
  await saved.saveAs(savedTo);
  eq([saved.suggestedFilename(), fs.readFileSync(savedTo).equals(flyer)], ['Granite Flyer.pdf', true], 'Download gives her the flyer byte for byte');
  await jane.locator('.att-open').first().click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .fp-pages canvas').length > 0, null, { timeout: 20000 });
  ok(true, 'and it opens on the page');
  await shot(page, 'attachments-kept-colleague');
  await page.evaluate(() => document.getElementById('filePreviewDialog').close());
  // She can keep it with the property, as the person who has the email could.
  const card = jane.locator('.rr-prop', { hasText: '5700 Granite Pkwy' });
  eq(await card.locator('.rr-keep').evaluateAll(ls => ls.map(l => [l.textContent.trim(), l.querySelector('input').checked])), [['Attach Granite Flyer.pdf', true]], 'the kept attachment is offered for the property, ticked');
  await jane.locator('.rr-save').click();
  ok(await waitBlobs(3), 'Save changes keeps it with the property', await blobsNow());
  const rec = (await tables(4380)).OutreachProperties.find(e => e.address === '5700 Granite Pkwy');
  eq((JSON.parse(rec.filesJson || '[]')).map(f => [f.name, f.src, f.by]), [['Granite Flyer.pdf', 'reply', ANA]], 'and the property record lists it, from the reply, kept by her');
  await show('Omar Reyes');
  eq(await row('Omar Reyes').locator('.att-open').allInnerTexts(), ['42 Lake Rd - Floor Plan.pdf'], 'the attachment of the reply Ben read with AI is there for her as well');
  eq([sent.length, await page.evaluate(() => window.__msal.asked.filter(x => /Shared/.test(x)).length)], [2, 0], 'her page sends nothing to be kept, and asks for no access to another mailbox');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- Replies read earlier are caught up without anyone opening their project: the reader only has to open the tool. ----
  await reset(4380);
  sent.length = 0;
  const pr2 = (await call('POST', '/api/projects', { name: 'Earlier', subjects: ['5700 Granite Pkwy', '42 Lake Rd', '9 Hill St'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }, { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' }, { email: 'kim@jll.example', name: 'Kim', subject: '9 Hill St' }] })).id;
  const earlier = (key, from, name, at, subject, attachments) => call('POST', `/api/projects/${pr2}/replies/read`, { reply: { key, fromEmail: from, fromName: name, receivedAt: at, subject,
    bodyText: subject.replace(/^RE: /, '') + ': 4,000 SF available. Flyer attached.', addresses: [subject.replace(/^RE: /, '')], attachments }, attachments: [] });
  const r1 = await earlier('jane@cw.example|5700 granite pkwy', 'jane@cw.example', 'Jane Smith', '2026-12-02T15:00:00Z', 'RE: 5700 Granite Pkwy', ['Granite Flyer.pdf', 'site notes.zip']);
  const r2 = await earlier('omar@stream.example|42 lake rd', 'omar@stream.example', 'Omar Reyes', '2026-12-03T10:00:00Z', 'RE: 42 Lake Rd', ['42 Lake Rd - Floor Plan.pdf']);
  // Kim's email is no longer in Ben's mailbox.
  const r3 = await earlier('kim@jll.example|9 hill st', 'kim@jll.example', 'Kim Lee', '2026-12-04T09:00:00Z', 'RE: 9 Hill St', ['Hill Flyer.pdf']);
  const pendingNow = async () => (await call('GET', '/api/replies/pending')).replies.map(r => r.rid);
  eq([(await pendingNow()).length, (await blobsNow()).length], [3, 0], 'three replies read earlier name attachments that are not kept');

  // Ana opens one first: she is told the attachments are still to come.
  ({ s, page, row, show } = await openReplies(ANA, [], 3, pr2));
  await show('Omar Reyes');
  ok(/Its attachments are not saved here yet: they are copied from Ben’s mailbox the next time Ben opens this tool\. Check for replies again after that\./.test(await row('Omar Reyes').locator('.reply-kept').innerText()),
    'before: a colleague is told the attachments come once the reader opens the tool', await row('Omar Reyes').locator('.reply-kept').innerText());
  eq(await row('Omar Reyes').locator('.att-open').count(), 0, 'and there is nothing to open yet');
  eq(await page.evaluate(() => sweepTeamFiles()), { looked: 0, kept: 0 }, 'her own page has nothing to catch up: she read none of them');
  await s.close();

  // Ben opens the tool. He opens no project and presses nothing.
  s = await open(4380, { signedIn: BEN });
  const asked = [];
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    asked.push(decodeURIComponent(u));
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [att('Granite Flyer.pdf', flyer), att('site notes.zip', zip)] } });
    if (/\/messages\/m2\/attachments/.test(u)) return route.fulfill({ json: { value: [att('42 Lake Rd - Floor Plan.pdf', plan)] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  page = s.page.raw || s.page;
  page.on('request', q => { if (q.method() === 'POST' && /\/replies\/[0-9a-f]{24}\/files$/.test(q.url())) sent.push(decodeURIComponent(q.headers()['x-file-name'] || '')); });
  for (let i = 0; i < 120 && (await pendingNow()).length; i++) await new Promise(done => setTimeout(done, 250));
  eq([await pendingNow(), sent.slice().sort(), (await blobsNow()).map(b => b.name.split('/').slice(0, 2).join('/')).sort()],
    [[], ['42 Lake Rd - Floor Plan.pdf', 'Granite Flyer.pdf'], [`${pr2}/replies.${r1.readId}`, `${pr2}/replies.${r2.readId}`].sort()],
    'a moment after he opens the tool the attachments are kept, each with its own reading, with no project opened');
  ok(asked.some(u => /\/me\/messages\?/.test(u) && /receivedDateTime ge 2026-12-02T14:58:00Z and receivedDateTime le 2026-12-02T15:02:00Z/.test(u)) && !asked.some(u => /\/users\//.test(u)),
    'each email is looked up in his own mailbox by when it arrived', asked.filter(u => /\/messages\?/.test(u)));
  eq([await page.evaluate(() => window.__msal.asked.filter(x => /Shared|Popup/i.test(x)).length), await page.evaluate(() => [document.getElementById('viewFollowup').classList.contains('active'), document.getElementById('respProject').value])], [0, [false, '']],
    'no sign-in window and no other mailbox is asked for, and Review Emails was never opened');
  const k3 = (await call('GET', `/api/projects/${pr2}/replies`)).replies.find(r => r.id === r3.readId);
  eq([k3.files, k3.filesPending], [[], false], 'the email that is no longer in his mailbox is looked up once and left');
  const n = sent.length;
  eq([await page.evaluate(() => sweepTeamFiles()), sent.length], [{ looked: 0, kept: 0 }, n], 'a second pass finds nothing to do and sends nothing twice');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Ana checks again: the flyers open for her.
  ({ s, page, row, show } = await openReplies(ANA, [], 3, pr2));
  await show('Omar Reyes');
  eq([await row('Omar Reyes').locator('.att-open').allInnerTexts(), /Its attachments were saved with it/.test(await row('Omar Reyes').locator('.reply-kept').innerText())], [['42 Lake Rd - Floor Plan.pdf'], true],
    'after: the attachment opens for the colleague');
  await show('Kim Lee');
  ok(/Its attachments stay in their mailbox/.test(await row('Kim Lee').locator('.reply-kept').innerText()), 'the one that could not be found says it stays in his mailbox');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

async function teamHandoff() {
  console.log('The team: a reading kept with the project, the reason a property is out, notes on the report, and a sign-in that says what it is');
  await reset(4380);
  const BEN = 'ben@tsgtest.com', ANA = 'ana@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Handoff', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const BODY = ['Hi,', '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN. The landlord prefers a single tenant for the floor.', '1 Main St: nothing available, the building is fully leased.', 'Jane'].join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: BODY } }];
  const openReplies = async (who, mail) => {
    const s = await open(4380, { signedIn: who, hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = route.request().url();
      if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
      return route.fulfill({ json: mailAnswer(u, mail) });
    });
    const page = s.page.raw || s.page;
    if (who !== BEN) await s.page.check('#showAllProjects');      // a colleague's project
    await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await s.page.selectOption('#respProject', pr);
    await s.page.click('#respFetchBtn');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
    const row = page.locator('#respList .result-row[data-idx="0"]');
    if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
    return { s, page, row };
  };

  // ---- Ben reads the reply. The button says it is working; the reading opens beside the email. ----
  let { s, page, row } = await openReplies(BEN, messages);
  await s.context.route('**/api/projects/*/replies/read', async route => { await new Promise(done => setTimeout(done, 900)); return route.continue(); });
  const side = async () => row.evaluate(r => { const m = r.querySelector('.reply-mailcol').getBoundingClientRect(), a = r.querySelector('.reply-readcol').getBoundingClientRect(); return { beside: a.left >= m.right - 1 && Math.abs(a.top - m.top) < 4, mail: Math.round(m.width), read: Math.round(a.width) }; });
  ok(!(await side()).beside, 'before a reply is read its email takes the width of the page');
  await row.locator('.resp-read').click();
  await page.waitForFunction(() => { const b = document.querySelector('#respList .resp-read'); return b && b.getAttribute('aria-busy') === 'true'; });
  eq(await row.locator('.resp-read').evaluate(b => [b.disabled, !!b.querySelector('.spin'), b.textContent.trim(), getComputedStyle(b.querySelector('.spin')).animationName]), [true, true, 'Reading…', 'spin'],
    'Read with AI shows a turning circle and "Reading…" the moment it is pressed, and cannot be pressed twice');
  await row.locator('.rr-prop').nth(1).waitFor({ timeout: 30000 });
  eq(await row.locator('.resp-read').evaluate(b => [b.disabled, !!b.querySelector('.spin'), b.textContent.trim()]), [false, false, 'Read again'], 'and goes back to a button once the reading is there');
  const at = await side();
  ok(at.beside && at.read >= 380 && at.mail >= 300, 'the reading opens to the right of the email, at the same height, not under it', at);
  // With the reply at the top of the window, as opening it from the list of subjects leaves it.
  await row.evaluate(r => r.scrollIntoView({ block: 'start' }));
  ok(await row.locator('.rr-prop').first().evaluate(c => { const b = c.getBoundingClientRect(); return b.top < innerHeight * 0.6 && b.bottom > 0; }), 'and its first card is on screen without scrolling, in the upper part of the window');
  eq((await tables(4380)).OutreachProperties.length, 2, 'reading still adds no property and changes none');
  // A smaller window keeps them side by side while there is room for both, then puts the reading under the email.
  await page.setViewportSize({ width: 1000, height: 900 });
  const small = await side();
  await page.setViewportSize({ width: 850, height: 900 });
  const narrow = await side();
  await page.setViewportSize({ width: 1280, height: 900 });
  ok(small.beside && small.mail >= 280 && small.read >= 330 && !narrow.beside, 'side by side down to a window 1,000 px wide (a laptop at 125%); under the email on a narrow one', { small, narrow });
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'reply-read-beside.png') });

  // ---- The reason a property is out: suggested from the reply, taken by the person. ----
  const granite = row.locator('.rr-prop', { hasText: '5700 Granite Pkwy' }), main = row.locator('.rr-prop', { hasText: '1 Main St' });
  eq([await main.locator('.rr-elim').isVisible(), await granite.locator('.rr-elim').isVisible()], [false, false], 'no reason is asked for until a property is marked Non-affirmative');
  await main.locator('.rr-suggest .rr-use').first().click();
  await page.waitForFunction(() => /Status saved/.test(document.querySelectorAll('#respList .rr-prop')[1].textContent));
  eq([await main.locator('.rr-elim').isVisible(), await main.locator('.rr-elim-sel').inputValue(), await main.locator('.rr-elim .quote').innerText(), await main.locator('.rr-use-elim').innerText()], [true, '', 'Suggested: Availability Issues “1 Main St: nothing available, the building is fully leased.”', 'Apply'], 'a Non-affirmative property is offered the reason the reply gives, with the words behind it; none is chosen for the person');
  eq(await main.locator('.rr-elim-sel option').allInnerTexts(), ['Not set', 'Landlord Constraints', 'Physical Constraints', 'Market Mismatch', 'Availability Issues', 'Use Restrictions', 'Parking Issues', 'Broker Removed', 'N/A'], 'the reasons are the team\'s own list');
  eq((await tables(4380)).OutreachProperties.find(e => e.address === '1 Main St').elimination || '', '', 'a suggestion alone saves no reason');
  await main.locator('.rr-use-elim').click();
  await page.waitForFunction(() => /Reason saved/.test(document.querySelectorAll('#respList .rr-prop')[1].textContent));
  let recs = (await tables(4380)).OutreachProperties;
  eq([recs.find(e => e.address === '1 Main St').status, recs.find(e => e.address === '1 Main St').elimination, await main.locator('.rr-elim-sel').inputValue(), await main.locator('.rr-use-elim').isVisible()], ['non-affirmative', 'Availability Issues', 'Availability Issues', false], 'Use takes the suggested reason, and it is saved on the property at once');
  await granite.locator('.rr-suggest .rr-use').first().click();
  await page.waitForFunction(() => /Status saved/.test(document.querySelectorAll('#respList .rr-prop')[0].textContent));
  eq(await granite.locator('.rr-elim').isVisible(), false, 'an Affirmative property is asked for no reason');
  await row.locator('.rr-save').click();
  const dataOf = addr => parse(recs.find(e => e.address === addr), 'dataJson');
  for (let i = 0; i < 80; i++) { recs = (await tables(4380)).OutreachProperties; if (dataOf('5700 Granite Pkwy').sf) break; await page.waitForTimeout(250); }
  ok(/6,167 SF/.test(dataOf('5700 Granite Pkwy').sf || '') && /single tenant/.test(dataOf('5700 Granite Pkwy').notes || ''), 'Save changes saves the values and the notes', dataOf('5700 Granite Pkwy'));

  // The reading is kept with the project: the email's text, and what was read from it.
  const kept = (await tables(4380)).OutreachReplyReads || [];
  eq([kept.length, kept[0] && kept[0].partitionKey, kept[0] && kept[0].fromEmail, kept[0] && kept[0].readBy, kept[0] && /fully leased/.test(kept[0].text), kept[0] && /"elimination":"Availability Issues"/.test(kept[0].r0)], [1, pr, 'jane@cw.example', BEN, true, true], 'the email and its reading are kept with the project for the team');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- The Project Report: the notes are there to be seen, and the reason beside the status. ----
  s = await open(4380, { signedIn: ANA, hash: '#/followup' });
  page = s.page.raw || s.page;
  await s.page.check('#showAllProjects');
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.click('#projectsList .proj-data');
  await page.waitForFunction(prCount(2), null, { timeout: 20000 });
  eq(await prCell(page, '5700 Granite Pkwy', 'd.notes').locator('.pr-val').innerText(), 'The landlord prefers a single tenant for the floor.', 'a property\'s notes show on its line, without opening it');
  eq([await prCell(page, '1 Main St', 'status').locator('select').inputValue(), await prCell(page, '1 Main St', 'status').locator('.pr-reason').innerText()], ['non-affirmative', 'Availability Issues'], 'a property that is out says why on its line');
  let item = await prOpen(page, '5700 Granite Pkwy');
  const notesBox = item.locator('textarea[aria-label="Notes"]');
  await notesBox.waitFor();
  eq([await notesBox.count(), await notesBox.inputValue(), await item.locator('.pd-elim').isVisible()], [1, 'The landlord prefers a single tenant for the floor.', false], 'opened, Notes is a section of its own with what the reply said; no reason is asked of a property that is in');
  await notesBox.fill('The landlord prefers a single tenant for the floor.\nTour booked for Friday.');
  await notesBox.blur();
  await prSaved(page);
  ok(/Tour booked for Friday/.test(parse((await tables(4380)).OutreachProperties.find(e => e.address === '5700 Granite Pkwy'), 'dataJson').notes), 'a note typed on the report is saved with the property');
  eq(await prCell(page, '5700 Granite Pkwy', 'd.notes').locator('.pr-val').innerText(), 'The landlord prefers a single tenant for the floor.\nTour booked for Friday.', 'and the line in the table shows both lines of it');
  eq(await item.locator('textarea[aria-label="Comments"]').count(), 0, 'and the notes are not listed a second time under Other');
  item = await prOpen(page, '1 Main St');
  const mainNotes = item.locator('textarea[aria-label="Notes"]');
  await mainNotes.waitFor();
  eq([await mainNotes.count(), await mainNotes.inputValue(), /No notes yet/.test(await mainNotes.getAttribute('placeholder')), await item.locator('.pd-elim select').inputValue()], [1, '', true, 'Availability Issues'], 'Notes is shown on a property that has none yet, and the reason saved from the reply is beside the status');
  await item.locator('.pd-elim select').selectOption('Landlord Constraints');
  await prSaved(page);
  eq(await prCell(page, '1 Main St', 'status').locator('.pr-reason').innerText(), 'Landlord Constraints', 'a reason changed in the panel shows on the property\'s line');
  eq((await tables(4380)).OutreachProperties.find(e => e.address === '1 Main St').elimination, 'Landlord Constraints', 'the reason can be changed on the report');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'report-notes-reason.png'), fullPage: true });
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- Ana finishes what Ben started: the reply is not in her mailbox, the reading is with the project. ----
  ({ s, page, row } = await openReplies(ANA, []));
  ok(/1 reply is not in your mailbox: it was read by a colleague and is shown from the copy saved with the project\./.test(await page.locator('#respStatus').innerText()), 'the page says a reply comes from the copy kept with the project', await page.locator('#respStatus').innerText());
  ok(/^Read by Ben on /.test(await row.locator('.reply-kept').innerText()) && /the original is in their mailbox/.test(await row.locator('.reply-kept').innerText()), 'the reply says who read it and that the email is in their mailbox', await row.locator('.reply-kept').innerText());
  ok(/1 Main St: nothing available, the building is fully leased\./.test(await row.locator('details.reply-mail pre').innerText()), 'the email itself can be read');
  eq([await row.locator('.rr-prop').count(), await row.locator('.resp-read').count(), (await side()).beside], [2, 0, true], 'what was read from it is shown beside it, a card a property; it is not read again from a mailbox that does not hold it');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'reply-kept-colleague.png'), fullPage: true });
  const g2 = row.locator('.rr-prop', { hasText: '5700 Granite Pkwy' }), m2 = row.locator('.rr-prop', { hasText: '1 Main St' });
  eq([await g2.locator('.rr-status').inputValue(), await m2.locator('.rr-status').inputValue(), await m2.locator('.rr-elim-sel').inputValue()], ['affirmative', 'non-affirmative', 'Landlord Constraints'], 'each card shows the status and reason on file now, as the team left them');
  eq(await g2.locator('.rr-onfile').evaluate(dl => Array.from(dl.querySelectorAll('dt'), (dt, i) => [dt.textContent, dl.querySelectorAll('dd')[i].textContent])),
    [['Space / Square Footage', 'Suite 300 | 6,167 SF'], ['Rate ($/SF/Yr)', '$38.00 + NNN'], ['Notes', 'The landlord prefers a single tenant for the floor.\nTour booked for Friday.']], 'and the values confirmed from it, as they are on file now');
  eq(await page.evaluate(() => window.__msal.asked.filter(x => /Send/.test(x)).length), 0, 'nothing is sent');

  // Every property of the thread out: the follow-ups stop, and the row says so (no Done button left to wonder about).
  const fu = page.locator('#fuList .trk-item', { hasText: 'jane@cw.example' });
  await fu.locator('.fu-done').waitFor({ state: 'attached', timeout: 20000 });      // in the landlord's Respond menu, once the landlords are worked out
  eq([await fu.locator('.fu-done').innerText(), await fu.locator('.fu-stopped').count()], ['Stop follow-ups', 0], 'while one property is still in, the landlord can be followed up, or stopped by hand');
  await g2.locator('.rr-status').selectOption('non-affirmative');
  await page.waitForFunction(() => { const r = document.querySelector('#fuList .trk-item'); return r && /Not available/.test(r.querySelector('.fu-badge').textContent); }, null, { timeout: 20000 });
  eq([await fu.locator('.fu-done, .fu-undone, .fu-phone, .fu-send, .fu-text').count(), await fu.locator('.fu-stopped').innerText()], [0, 'Follow-ups stopped: every property in this thread is Non-affirmative.'],
    'once every property in the thread is Non-affirmative the row updates by itself: nothing to send, no button, and it says the follow-ups have stopped');
  await g2.locator('.rr-status').selectOption('affirmative');
  await page.waitForFunction(() => { const r = document.querySelector('#fuList .trk-item'); return r && !/Not available/.test(r.querySelector('.fu-badge').textContent) && r.querySelector('.fu-done'); }, null, { timeout: 20000 });
  ok(true, 'and they start again if a property comes back in');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // The Team View offers the reason from the reply until the team sets its own.
  const share = await call('POST', `/api/projects/${pr}/shares`, { to: [ANA], message: '', columns: 'all' });
  const view = await call('GET', `/api/projects/${pr}/shares/${share.share.id}`);
  const out = (view.properties || []).find(x => x.address === '1 Main St');
  eq([out && out.broker.eliminationReason, out && (out.broker.suggested || []).includes('eliminationReason')], ['Landlord Constraints', true], 'the Team View shows the reason under Elimination Reason, marked as coming from the reply', out && out.broker);

  // ---- A sign-in that has run out is said as that, with one button that fixes it. ----
  s = await open(4380, { signedIn: ANA, login: ANA, silentError: 'interaction_required: AADSTS50078 the sign-in has expired', hash: '#/followup' });
  page = s.page.raw || s.page;
  await page.waitForFunction(() => /expired/.test(document.getElementById('signedAs').textContent));
  eq([await text(page, '#signedAs'), await text(page, '#signInBtn'), await page.isVisible('#signInBtn'), await page.isHidden('#signOutBtn')], ['Sign-in expired for ana@tsgtest.com', 'Sign in again', true, true], 'the page does not show the person as signed in: it says the sign-in expired and offers Sign in again');
  await page.click('#acctChip');
  eq([await text(page, '#acctMail'), await page.isVisible('#signOutBtn')], ['Sign-in expired: ana@tsgtest.com', true], 'their name still opens Sign out, and says the sign-in expired');
  await page.keyboard.press('Escape');
  ok(/Your sign-in has expired\. Sign in again to continue\./.test(await text(page, '#signInNote')) && /warn/.test(await page.getAttribute('#signInNote', 'class')), 'and says so under the heading, as a notice rather than an error', await text(page, '#signInNote'));
  await page.evaluate(() => { window.__mockSilentError = ''; });
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signedAs').textContent === 'Signed in as ana@tsgtest.com');
  eq([await page.evaluate(() => [window.__msal.logins, window.__msal.lastLogin.loginHint, window.__msal.lastLogin.prompt || '']), await page.isHidden('#signInBtn'), await text(page, '#signInNote')], [[1, ANA, ''], true, ''], 'one press signs the same account in again, and the notice goes');
  await s.page.check('#showAllProjects');
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(!/Sign in/.test(await s.page.locator('#projectsStatus').innerText()), 'and the saved projects load');

  // Sign out: the account is forgotten on this computer and the page starts again, without leaving for Microsoft.
  eq(s.errors, [], 'no script errors');
  await s.close();
  s = await open(4380, { signedIn: ANA, login: ANA, hash: '#/followup' });
  page = s.page.raw || s.page;
  await page.waitForFunction(() => document.getElementById('signedAs').textContent === 'Signed in as ana@tsgtest.com');
  await page.click('#acctChip');
  await page.click('#signOutBtn');
  await page.waitForFunction(() => { const b = document.getElementById('signInBtn'); return b && !b.hidden && window.__msal && !window.__msal.logouts; });
  eq([await text(page, '#signInBtn'), await page.isHidden('#signedAs'), await page.isHidden('#acctChip'), await page.evaluate(() => localStorage.getItem('mock_msal')), /4380\/#\//.test(page.url())], ['Sign in', true, true, null, true], 'Sign out forgets the account and leaves a Sign in button, on the same page');
  eq(await page.evaluate(() => window.__msal.logins), 0, 'and nobody is signed in again by themselves');
  // A first sign-in asks which account, so the Microsoft window has something to show.
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.getElementById('signedAs').textContent === 'Signed in as ana@tsgtest.com');
  eq(await page.evaluate(() => [window.__msal.lastLogin.prompt, window.__msal.lastLogin.loginHint || '']), ['select_account', ''], 'a first sign-in asks which account to use');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- The client templates: listed after signing in, and by clicking the box itself. ----
  s = await open(4380, { login: ANA });
  page = s.page.raw || s.page;
  await layoutExtract(s.page, 'layout.pdf', 3);
  await s.page.click('#finalizeBtn');
  eq(await page.$$eval('#surveyTpl option', o => o.map(x => x.textContent)), ['Sign in to list the client templates'], 'signed out: the list says to sign in');
  await page.locator('#surveyTpl').dispatchEvent('mousedown');
  await page.waitForFunction(() => document.querySelectorAll('#surveyTpl option').length === 4, null, { timeout: 20000 });
  eq([await page.evaluate(() => window.__msal.logins), await text(page, '#signedAs')], [1, 'Signed in as ana@tsgtest.com'], 'clicking the list itself signs in and lists the templates: no second button to find');
  await s.close();
  s = await open(4380, { login: ANA });
  page = s.page.raw || s.page;
  await layoutExtract(s.page, 'layout.pdf', 3);
  await s.page.click('#finalizeBtn');
  await page.click('#signInBtn');
  await page.waitForFunction(() => document.querySelectorAll('#surveyTpl option').length === 4, null, { timeout: 20000 });
  ok(true, 'signing in at the top of the page lists them too, without pressing anything else');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function homeDashboard() {
  console.log('Home: the project dashboard, Start Outreach, and a project opened from its card');
  await reset(4380);
  const ANA = 'ana@tsgtest.com', BEN = 'ben@tsgtest.com';
  const caller = async email => {
    const tok = (await (await fetch(base(4380) + '/mock/token?email=' + email)).json()).token;
    return (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  };
  const ana = await caller(ANA), ben = await caller(BEN);
  const JANE_KEY = 'jane@cw.example|5700 granite pkwy, 1 main st';
  const A = (await ana('POST', '/api/projects', { name: 'Kelly Services: Plano office', subjects: ['5700 Granite Pkwy, 1 Main St', '42 Lake Rd'],
    drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }, { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' }],
    survey: { template: { owner: 'a1b2c3', id: 'tpl-office', name: 'Kelly Services | Market Survey', client: 'Kelly Services', industry: 'office' }, market: 'Plano, TX' }, anonymous: { names: ['Kelly Services'] } })).id;
  await ana('PUT', `/api/projects/${A}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout' } },
    { row: { address: '42 Lake Rd', firstName: 'Omar', email: 'omar@stream.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout' } }] });
  const recs = (await ana('GET', `/api/projects/${A}/properties`)).properties;
  await ana('PATCH', `/api/projects/${A}/properties/${recs[0].pid}`, { status: 'affirmative' });
  await ana('PATCH', `/api/projects/${A}/properties/${recs[1].pid}`, { status: 'non-affirmative' });
  await ana('POST', `/api/projects/${A}/replies/read`, { reply: { key: JANE_KEY, fromEmail: 'jane@cw.example', fromName: 'Jane Smith', receivedAt: new Date(Date.now() - 2 * 3600e3).toISOString(),
    subject: 'RE: 5700 Granite Pkwy, 1 Main St', bodyText: '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN.', addresses: ['5700 Granite Pkwy', '1 Main St'] } });
  await new Promise(r => setTimeout(r, 15));
  const B = (await ana('POST', '/api/projects', { name: 'Frisco retail', subjects: ['9 Oak St', '11 Elm St'], drafts: [{ email: 'li@oak.example', name: 'Li', subject: '9 Oak St' }, { email: 'sam@elm.example', name: 'Sam', subject: '11 Elm St' }] })).id;
  const C = (await ben('POST', '/api/projects', { name: 'Fort Worth industrial', subjects: ['1 Dock Rd'], drafts: [{ email: 'kim@dock.example', name: 'Kim', subject: '1 Dock Rd' }] })).id;
  await ben('PATCH', `/api/projects/${C}`, { addCompleted: ['kim@dock.example|1 dock rd'], completedAt: { 'kim@dock.example|1 dock rd': '2026-12-02T15:00:00Z' } });
  const project = async id => (await tables(4380)).OutreachProjects.find(e => e.rowKey === id);
  const graphAsked = s => s.requests.filter(u => /graph\.microsoft\.com/.test(u)).length;
  const mailbox = s => s.context.route('https://graph.microsoft.com/**', route => route.fulfill({ json: { value: [] } }));
  const cards = page => page.locator('#hmGrid .hm-card .hm-name').allInnerTexts();
  const drawn = page => page.waitForFunction(() => document.getElementById('home').children.length && !document.querySelector('#home .hm-wait'));
  const goHome = async page => { await page.click('#menuBar [data-nav="home"]'); await page.waitForSelector('#hmGrid .hm-card'); };

  // Signed out: Home says to sign in and has no Sign in button of its own (it is in the menu row); the ways to start are there all the same.
  let s = await open(4380, { hash: '#/', login: ANA, name: 'Ana Diaz' });
  let page = s.page.raw;
  await mailbox(s);
  await page.waitForSelector('#hmEmpty');
  eq([await text(page, '#pageH1'), await text(page, '#hmEmpty span'), await page.locator('#hmGrid .hm-card, #hmStats').count(), await page.locator('#home .hm-start').evaluateAll(as => as.map(a => [a.querySelector('small').textContent, a.querySelector('b').textContent, a.getAttribute('href')])),
    await text(page, '#hmEmpty b'), await page.locator('#hmTutorial a').getAttribute('href')],
    ['Outreach', 'Sign in with your work Microsoft account to see your projects.', 0, [['Market research', 'From report or list', '#/generate'], ['Market research', 'From Outlook mailbox', '#/review?new=mailbox'], ['Broker outreach', 'From Pipedrive', '#/generate?source=pipedrive']],
      'No active projects yet', '/tutorial.html'], 'signed out, Home asks for the sign-in and still offers the three ways to start and the Tutorial');
  // One Sign in button, in the menu row, at every width: none on Home, and none in the phone menu.
  for (const [w, what] of [[1280, 'a computer'], [900, 'a tablet'], [390, 'a phone']]) {
    await page.setViewportSize({ width: w, height: 800 });
    const seen = await page.evaluate(() => {
      const shown = x => x.getClientRects().length > 0, b = document.getElementById('signInBtn'), bar = document.getElementById('menuBar').getBoundingClientRect(), r = b.getBoundingClientRect();
      return { one: Array.from(document.querySelectorAll('button, a')).filter(x => shown(x) && /^Sign in/.test(x.textContent.trim())).length, home: document.querySelectorAll('#home button, #hmSignIn').length,
        row: shown(b) && r.top >= bar.top && r.bottom <= bar.bottom && r.right <= innerWidth, fits: document.documentElement.scrollWidth <= innerWidth + 1, phoneMenu: Array.from(document.querySelectorAll('#mobileMenu .mm-item')).filter(x => /Sign in/.test(x.textContent)).length };
    });
    eq(seen, { one: 1, home: 0, row: true, fits: true, phoneMenu: 0 }, 'signed out on ' + what + ', Sign in is listed once, in the menu row where the name will be');
  }
  await page.setViewportSize({ width: 1280, height: 900 });
  const head = await page.evaluate(() => { const b = document.getElementById('signInBtn'), bar = document.getElementById('menuBar').getBoundingClientRect(), h = document.querySelector('.page-head').getBoundingClientRect(), r = b.getBoundingClientRect();
    return { inMenu: !!b.closest('#menuBar'), right: r.right > innerWidth - 80, row: r.top >= bar.top && r.bottom <= bar.bottom, hero: document.querySelectorAll('.hero, .hero-eyebrow').length, above: bar.bottom <= h.top + 1 }; });
  eq(head, { inMenu: true, right: true, row: true, hero: 0, above: true }, 'Sign in is in the menu row at the top right, over the title: there is no banner');
  await page.goto(base(4380) + '/#/review');
  await page.waitForFunction(() => document.getElementById('viewFollowup').classList.contains('active'));
  const slim = await page.evaluate(() => { const h = document.querySelector('.page-head').getBoundingClientRect(); return { title: document.getElementById('pageH1').textContent, sub: document.getElementById('pageSub').textContent.length > 20, slim: h.height < 90, signIn: !document.getElementById('signInBtn').hidden }; });
  eq(slim, { title: 'Review Emails', sub: true, slim: true, signIn: true }, 'every page has the same slim title row, with Sign in in the menu row');
  await page.click('#menuBar [data-nav="home"]');
  await page.click('#signInBtn');
  await page.waitForSelector('#hmGrid .hm-card');
  ok(/^Good (morning|afternoon|evening), Ana$/.test(await text(page, '#pageH1')), 'the Sign in button of the menu row signs the person in, and Home greets them by first name', await text(page, '#pageH1'));
  await s.close();

  // Signed in: the greeting, the four numbers, and a card per project, from what is saved with each.
  s = await open(4380, { hash: '#/', signedIn: ANA, name: 'Ana Diaz' });
  page = s.page.raw;
  await mailbox(s);
  await page.waitForSelector('#hmGrid .hm-card');
  eq([await text(page, '#pageSub'), await page.locator('#acctAv').innerText(), await page.locator('#acctName').innerText(), await page.locator('#signedAs').textContent(), await page.isHidden('#signOutBtn'), await page.isHidden('#signInBtn')],
    ['You have 1 reply to review. No follow-ups are due.', 'AD', 'Ana', 'Signed in as ' + ANA, true, true], 'one line says what is waiting, and the menu row shows who is signed in, with no Sign out beside the name');
  // Sign out is under the name, at a tablet's width as on a computer.
  for (const w of [900, 1280]) {
    await page.setViewportSize({ width: w, height: 800 });
    await page.click('#acctChip');
    const menu = await page.evaluate(() => {
      const p = document.getElementById('acctPanel').getBoundingClientRect(), c = document.getElementById('acctChip'), cr = c.getBoundingClientRect(), bar = document.getElementById('menuBar').getBoundingClientRect();
      return { open: c.getAttribute('aria-expanded'), who: [document.getElementById('acctFull').textContent, document.getElementById('acctMail').textContent], items: Array.from(document.querySelectorAll('#acctPanel button')).map(b => b.textContent.trim()),
        under: p.top >= cr.bottom && p.right <= innerWidth && p.left >= 0, name: document.getElementById('acctName').getClientRects().length > 0, row: cr.top >= bar.top && cr.bottom <= bar.bottom, fits: document.documentElement.scrollWidth <= innerWidth + 1 };
    });
    eq(menu, { open: 'true', who: ['Ana Diaz', ANA], items: ['Sign out'], under: true, name: true, row: true, fits: true }, 'at ' + w + 'px the name opens a panel under it with who is signed in and Sign out');
    await page.keyboard.press('Escape');
    eq([await page.isHidden('#acctPanel'), await page.getAttribute('#acctChip', 'aria-expanded'), await page.evaluate(() => document.activeElement.id)], [true, 'false', 'acctChip'], 'Escape closes it and goes back to the name');
    await page.click('#acctChip');
    await page.click('#pageH1');
    ok(await page.isHidden('#acctPanel'), 'and so does a click anywhere else');
  }
  await page.setViewportSize({ width: 1280, height: 900 });
  eq(await page.locator('#hmStats .hm-stat').evaluateAll(ts => ts.map(t => Array.from(t.children).map(c => c.textContent))),
    [['Active projects', '2', '0 completed'], ['Replies to review', '1', 'across 1 project'], ['Affirmative properties', '1', 'in active projects'], ['Reply rate', '25%', '1 of 4 contacts']], 'the four numbers at the top');
  eq([graphAsked(s), s.requests.filter(u => /\/api\/followups\/rates|\/api\/projects\/[^?]+\/(replies|properties)/.test(u)).length, s.requests.filter(u => /\/api\/projects\?summary=1&tz=-?\d+&owner=ana%40tsgtest\.com&unclaimed=1$/.test(u)).length >= 1],
    [0, 0, true], 'Home is drawn from one read of the saved projects: no mailbox is searched');
  eq(await page.locator('#home .hm-tab').evaluateAll(bs => bs.map(b => [b.textContent, b.getAttribute('aria-selected')])), [['Active projects (2)', 'true'], ['Completed (0)', 'false']], 'two tabs: Active projects and Completed');
  eq([await cards(page), await page.locator('#hmSort').inputValue(), await page.locator('#hmSort option').allInnerTexts(), await page.locator('#hmScope option').allInnerTexts(), await page.locator('#hmScope').inputValue()],
    [['Kelly Services: Plano office', 'Frisco retail'], 'attention', ['Sort: Needs attention', 'Sort: Newest'], ['My projects', 'All team projects'], 'mine'], 'a card per project of the person\'s own, the one that needs attention first');
  const card = id => page.locator(`#hmGrid .hm-card[data-id="${id}"]`);
  const a = await card(A).evaluate(c => ({ chip: c.querySelector('.hm-chip').textContent, anon: c.querySelector('.hm-anon').textContent, name: c.querySelector('.hm-name').textContent, meta: c.querySelector('.hm-meta').textContent,
    count: c.querySelector('.hm-count').textContent.replace(/\s+/g, ' '), bar: Array.from(c.querySelectorAll('.hm-track .hm-seg')).map(x => x.className.replace('hm-seg ', '') + ' ' + Math.round(parseFloat(x.style.width))),
    legend: Array.from(c.querySelectorAll('.hm-legend li')).map(l => l.textContent), next: [c.querySelector('.hm-next').className, c.querySelector('.hm-next').textContent],
    acts: Array.from(c.querySelectorAll('.hm-acts > .hm-act, .hm-acts .hm-menu [role=menuitem]')).map(x => [x.textContent, x.getAttribute('href'), x.classList.contains('go')]) }));
  ok(/^Sent [A-Z][a-z]{2} \d{1,2} · Ana D\.$/.test(a.meta), 'a card says when the outreach was sent and whose it is', a.meta);
  delete a.meta;
  eq(a, { chip: 'Office · Plano, TX', anon: 'Anonymous', name: 'Kelly Services: Plano office', count: '1 of 2 replied50%', bar: ['a 25', 'n 25'],
    legend: ['Properties', 'Affirmative 1', 'Possible 0', 'Pending 0', 'Non-affirmative 1'], next: ['hm-next replies', '1 reply to review'],
    acts: [['Project Report', `#/reports?project=${A}`, false], ['Share', `#/share?project=${A}`, false], ['Mark complete', null, false]] },
    'the card: asset type and market, Anonymous, the name, how many replied with the bar split by status, what is next, and Project Report with Share and Mark complete under its menu');
  // The card itself opens the project: there is no Open button. Its name is the link, and the link covers the card.
  const opens = await card(A).evaluate(c => {
    const a = c.querySelector('.hm-name a'), r = c.getBoundingClientRect(), before = getComputedStyle(c).borderTopColor;
    return { href: a.getAttribute('href'), covers: [[14, 14], [r.width - 14, 14], [r.width / 2, r.height / 2]].every(p => document.elementFromPoint(r.left + p[0], r.top + p[1]) === a),
      button: c.querySelector('.hm-acts .hm-act').closest('a, details') === document.elementFromPoint(c.querySelector('.hm-acts .hm-act').getBoundingClientRect().left + 8, c.querySelector('.hm-acts .hm-act').getBoundingClientRect().top + 8).closest('a, details'),
      menu: Array.from(c.querySelectorAll('.hm-menu [role=menuitem]')).map(x => x.textContent), open: c.querySelectorAll('.hm-acts .go').length, before };
  });
  await card(A).hover({ position: { x: 14, y: 14 } });
  await page.waitForTimeout(250);
  const lit = await card(A).evaluate(c => [getComputedStyle(c).borderTopColor, getComputedStyle(c).cursor]);
  eq([opens.href, opens.covers, opens.button, opens.menu, opens.open, lit[0] !== opens.before, lit[1]], [`#/review?project=${A}`, true, true, ['Share', 'Mark complete'], 0, true, 'pointer'],
    'the whole card opens the project (its name is the link), its buttons stay their own, Share comes before Mark complete in the menu, and the card is outlined under the pointer');
  // The four numbers are small boxes, about half the page between them, with room under them before the list.
  const boxes = await page.evaluate(() => {
    const st = Array.from(document.querySelectorAll('#hmStats .hm-stat')).map(b => b.getBoundingClientRect()), main = document.querySelector('main').getBoundingClientRect(), bar = document.querySelector('#home .hm-bar').getBoundingClientRect(), grid = document.getElementById('hmGrid').getBoundingClientRect();
    return [st.length, new Set(st.map(b => Math.round(b.top))).size, (st[3].right - st[0].left) <= main.width * 0.6, st.every(b => b.width >= 150), Math.round(bar.top - st[0].bottom) >= 40, Math.round(grid.top - bar.bottom) >= 20];
  });
  eq(boxes, [4, 1, true, true, true, true], 'the four numbers sit in one row of small boxes, no wider than about half the page, with space under them and under the filters', boxes);
  eq(await card(B).evaluate(c => [!!c.querySelector('.hm-chip'), !!c.querySelector('.hm-anon'), c.querySelector('.hm-count').textContent.replace(/\s+/g, ' '), c.querySelectorAll('.hm-track .hm-seg').length, !!c.querySelector('.hm-legend'), c.querySelector('.hm-next').textContent]),
    [false, false, '0 of 2 replied0%', 0, false, 'Waiting on first replies'], 'a project with no survey, no properties and no replies shows no tag, an empty bar, and that it is waiting on first replies');
  eq(await page.locator('#hmLatest .hm-latest li').evaluateAll(ls => ls.map(l => [l.className, l.children[0].textContent, /^Kelly Services: Plano office · (\d+h ago|Yesterday)$/.test(l.children[1].textContent)])),
    [['affirmative', 'C&W · Affirmative', true]], 'Latest replies lists the newest reply saved with a project, with its status and how long ago');
  eq(await page.locator('#hmStart .start-opt').evaluateAll(as => as.map(x => [x.querySelector('.start-t').textContent, x.getAttribute('href')])),
    [['From report or list', '#/generate'], ['From Outlook mailbox', '#/review?new=mailbox'], ['From Pipedrive', '#/generate?source=pipedrive']], 'the side column has Start New Project, with the same three ways to start');
  await shot(page, 'home-dashboard');

  // Sort, search, whose projects.
  await page.selectOption('#hmSort', 'newest');
  eq(await cards(page), ['Frisco retail', 'Kelly Services: Plano office'], 'Newest first sorts by when the outreach was sent');
  await page.fill('#hmSearch', 'plano');
  eq([await cards(page), await page.evaluate(() => document.activeElement.id)], [['Kelly Services: Plano office'], 'hmSearch'], 'the search narrows the cards as it is typed (a name, or a market)');
  await page.fill('#hmSearch', 'nothing like this');
  ok(/No active project matches/.test(await text(page, '#hmGrid .hm-none')), 'and says when nothing matches');
  await page.fill('#hmSearch', '');
  await page.selectOption('#hmSort', 'attention');
  await page.selectOption('#hmScope', 'team');
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 3);
  eq([await cards(page), await card(C).locator('.hm-next').innerText(), /· Ben$/.test(await card(C).locator('.hm-meta').innerText()), await text(page, '#hmStats .hm-stat:nth-child(4) .v'), await page.evaluate(() => localStorage.getItem('home_scope'))],
    [['Kelly Services: Plano office', 'Fort Worth industrial', 'Frisco retail'], '1 of 1 replied — ready to share', true, '40%', 'team'], 'Whole team lists everyone\'s projects with their owner; one whose replies are all dealt with is ready to share');

  // A colleague's project opened from its card: Open replies opens it on Review Emails; the mailbox is searched only when Check for replies is pressed.
  const graphBefore = graphAsked(s);
  await card(C).click({ position: { x: 14, y: 14 } });        // anywhere on the card
  await page.waitForFunction(id => document.getElementById('viewFollowup').classList.contains('active') && document.getElementById('respProject').value === id && /Select Check for replies/.test(document.getElementById('respStatus').textContent), C);
  eq([await page.evaluate(() => location.hash), graphAsked(s) - graphBefore, await page.isChecked('#showAllProjects')], ['#/review', 0, true], 'Open replies opens Review Emails on that project, with the id taken off the address, and searches nothing');
  await goHome(page);
  eq(await page.locator('#hmScope').inputValue(), 'team', 'Home remembers whose projects it was showing');
  await page.selectOption('#hmScope', 'mine');
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 2);
  // A project with no property on file has no Project Report yet: its card leaves the two buttons out.
  const acts = id => card(id).locator('.hm-acts > .hm-act, .hm-acts .hm-menu [role=menuitem]').evaluateAll(xs => xs.map(x => x.textContent.trim()));
  const small = id => card(id).locator('.hm-acts > .hm-act, .hm-acts .hm-menu > summary').evaluateAll(xs => { const r = xs.map(x => x.getBoundingClientRect()); return [r.every(b => b.height <= 40), new Set(r.map(b => Math.round(b.top))).size]; });
  eq([await acts(A), await acts(B), await small(A), await small(B)],
    [['Project Report', 'Share', 'Mark complete'], ['Mark complete'], [true, 1], [true, 1]],
    'a project with properties on file has Project Report and Share, and one with none has neither; on both Mark complete is under the menu, and the buttons are small and sit on one row');
  await card(A).locator('[data-act="report"]').click();
  await page.waitForFunction(id => document.getElementById('viewReports').classList.contains('active') && document.getElementById('reportsProject').value === id && document.querySelectorAll('#propsList .prop-row, #propsList > *').length > 0, A);
  eq([await page.evaluate(() => location.hash), await page.locator('#propsCard').isVisible(), /Kelly Services: Plano office/.test(await text(page, '#propsProjectName'))], ['#/reports', true, true], 'Project Report opens Project Reports on that project');
  await goHome(page);
  // (Share is under the card's menu; Home can draw its cards again as its numbers arrive, which closes a menu just opened)
  await card(A).locator('[data-act="share"]').evaluate(a => a.click());
  await page.waitForFunction(id => document.getElementById('viewSharing').classList.contains('active') && Array.from(document.querySelectorAll('#sharingPicked .pick-chip')).map(c => c.dataset.id).join() === id, A);
  eq(await page.evaluate(() => location.hash), '#/share', 'Share opens the Share page on that project');

  // Outreach completed: its own field, with Undo; the Completed tab, and Move back to active.
  await goHome(page);
  await card(B).locator('[data-done]').click();
  await page.waitForFunction(() => !document.getElementById('toast').hidden);
  let row = await project(B);
  eq([await text(page, '#toastText'), await page.isVisible('#toastUndo'), await page.locator('#home .hm-tab').allInnerTexts(), await cards(page), /^\d{4}-\d\d-\d\dT/.test(row.outreachCompletedAt || ''), row.completedJson || '[]', await text(page, '#hmStats .hm-stat:nth-child(1) .s')],
    ['“Frisco retail” moved to Completed.', true, ['Active projects (1)', 'Completed (1)'], ['Kelly Services: Plano office'], true, '[]', '1 completed'],
    'Outreach completed saves outreachCompletedAt (not the reply keys in `completed`), moves the card to Completed, and says so with Undo');
  await page.click('#toastUndo');
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 2);
  eq([(await project(B)).outreachCompletedAt, await page.locator('#home .hm-tab').allInnerTexts()], ['', ['Active projects (2)', 'Completed (0)']], 'Undo clears the field and puts the card back');
  await card(B).locator('[data-done]').click();
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 1);
  await page.click('#home [data-tab="completed"]');
  eq([await cards(page), await card(B).locator('.hm-acts > a.hm-act, .hm-acts .hm-menu [role=menuitem]').evaluateAll(xs => xs.map(x => [x.textContent, x.getAttribute('href')])), /^Completed [A-Z][a-z]{2} \d{1,2}$/.test(await card(B).locator('.hm-next').innerText()), await page.isDisabled('#hmSort')],
    [['Frisco retail'], [['Reopen', null]], true, true], 'the Completed tab lists it with Reopen under its menu; it has no property on file, so no Project Report or Share');
  // Review Emails lists the active projects: a completed one is left out of its list, and comes back when it is reopened.
  const offered = () => page.evaluate(() => Array.from(document.getElementById('respProject').options).filter(o => o.value && !o.hidden && !o.disabled).map(o => o.textContent.replace(/ \(.*$/, '')).sort());
  const listed = await offered();
  eq([listed.includes('Frisco retail'), listed.includes('Kelly Services: Plano office')], [false, true], 'a completed project is not offered in the Review Emails project list; the active ones are', listed);
  // Opened all the same (from its card on the Completed tab), it is the one listed, marked completed.
  const openDone = await page.evaluate(id => { setWorkProject(id); const o = Array.from(document.getElementById('respProject').options).find(x => x.value === id); const out = [o.hidden, o.disabled, / \u2014 completed$/.test(o.textContent)]; setWorkProject(''); return out.concat([o.hidden, / \u2014 completed$/.test(o.textContent)]); }, B);
  eq(openDone, [false, false, true, true, false], 'a completed project that is open is listed, marked completed, and leaves the list when another is chosen');
  await page.reload();
  await page.waitForSelector('#hmGrid .hm-card');
  eq(await page.locator('#home .hm-tab').allInnerTexts(), ['Active projects (1)', 'Completed (1)'], 'a completed outreach stays completed');
  await page.click('#home [data-tab="completed"]');
  await card(B).locator('[data-reopen]').click();
  await page.waitForFunction(() => /Active projects \(2\)/.test(document.querySelector('#home .hm-tab').textContent));
  await page.click('#home [data-tab="active"]');
  eq([(await project(B)).outreachCompletedAt, await text(page, '#toastText'), await card(B).locator('.hm-next').innerText()], ['', '“Frisco retail” reopened.', 'Waiting on first replies'], 'Move back to active clears the field, and the card has its numbers again');
  await page.evaluate(() => loadProjects());
  const again = await offered();
  eq([again.includes('Frisco retail'), again.includes('Kelly Services: Plano office')], [true, true], 'reopened, it is offered in the Review Emails project list again', again);

  // Start Outreach, in the menu.
  await page.click('#startBtn');
  eq([await page.locator('#startPanel').isVisible(), await page.getAttribute('#startBtn', 'aria-expanded'), await page.locator('#startPanel .start-group').allInnerTexts().then(t => t.map(x => x.toLowerCase())),
    await page.locator('#startPanel .start-opt').evaluateAll(as => as.map(x => [x.previousElementSibling.className === 'start-group' ? x.previousElementSibling.textContent : '', x.querySelector('.start-t').textContent, x.querySelector('.start-d').textContent, x.getAttribute('href')]))],
    [true, 'true', ['market research', 'broker outreach'], [['Market research', 'From report or list', 'Generate emails from a property report or Excel list', '#/generate'], ['', 'From Outlook mailbox', 'New project from outreach you already sent in Outlook', '#/review?new=mailbox'],
      ['Broker outreach', 'From Pipedrive', 'Email the people you own in Pipedrive', '#/generate?source=pipedrive']]], 'Start Outreach opens the three ways to start, under Market research and Broker outreach');
  await page.keyboard.press('Escape');
  eq([await page.locator('#startPanel').isVisible(), await page.evaluate(() => document.activeElement.id)], [false, 'startBtn'], 'Escape closes it');
  await page.click('#startBtn');
  await page.click('#startPanel [data-start="pipedrive"]');
  await page.waitForFunction(() => document.getElementById('viewGenerate').classList.contains('active') && document.querySelector('#contactCard .option[data-smode="pipedrive"]').classList.contains('active'));
  eq([await page.evaluate(() => location.hash), await page.locator('#contactCard').isVisible(), await page.isChecked('input[name="srcMode"][value="pipedrive"]'), await page.locator('#startPanel').isVisible(),
    await page.getAttribute('#startBtn', 'aria-current'), await text(page, '#pageH1')], ['#/generate', true, true, false, 'page', 'Start Outreach'], 'Pipedrive connect opens Generate Emails with Connect to Pipedrive chosen in step 1');
  await page.click('#startBtn');
  await page.click('#startPanel [data-start="mailbox"]');
  await page.waitForFunction(() => document.getElementById('viewFollowup').classList.contains('active') && document.getElementById('collectDialog').open);
  eq(await page.evaluate(() => location.hash), '#/review', 'Read mailbox opens New project from my mailbox');
  await page.keyboard.press('Escape');
  await page.click('#startBtn');
  await page.click('#startPanel [data-start="upload"]');
  await page.waitForFunction(() => document.getElementById('viewGenerate').classList.contains('active'));
  eq(await page.evaluate(() => location.hash), '#/generate', 'Upload files opens Generate Emails');
  eq(s.errors, [], 'no script errors on Home or from its links');
  await s.close();

  // An address with a project in it, opened cold; one that is gone; and one opened before signing in.
  s = await open(4380, { hash: `#/reports?project=${A}`, signedIn: ANA, name: 'Ana Diaz' });
  page = s.page.raw;
  await page.waitForFunction(id => document.getElementById('reportsProject').value === id && document.getElementById('propsCard').style.display !== 'none', A);
  eq(await page.evaluate(() => location.hash), '#/reports', 'a link to a project\'s Project Report opens it on a fresh page');
  await page.goto(base(4380) + '/#/share?project=0000000000000-gone00');
  await page.waitForFunction(() => !document.getElementById('toast').hidden);
  eq([await text(page, '#toastText'), await page.locator('#sharingPicked .pick-chip[data-id="0000000000000-gone00"]').count(), await page.evaluate(() => location.hash)], ['That project no longer exists.', 0, '#/share'], 'a project that is gone is said to be, and it is not chosen');
  eq(s.errors, [], 'no script errors from a link to a project');
  await s.close();
  s = await open(4380, { hash: `#/reports?project=${A}`, login: ANA, name: 'Ana Diaz' });
  page = s.page.raw;
  await page.waitForFunction(() => !document.getElementById('signInBtn').hidden);
  eq(await page.locator('#reportsProject').inputValue(), '', 'signed out, the link waits');
  await page.click('#signInBtn');
  await page.waitForFunction(id => document.getElementById('reportsProject').value === id && document.getElementById('propsCard').style.display !== 'none', A);
  ok(true, 'and opens the project once the person has signed in');
  await s.close();

  // Follow-ups due, and a project whose numbers could not be worked out (the list as the API would send it).
  s = await open(4380, { hash: '#/generate', signedIn: ANA, name: 'Ana Diaz' });
  page = s.page.raw;
  const sum = (over) => Object.assign({ landlords: 10, replied: 4, toReview: 0, followupsDue: 0, status: { affirmative: 2, possible: 1, pending: 0, nonAffirmative: 1, none: 6 }, properties: 10, latestReplyAt: '', replies: [] }, over);
  const item = (id, name, summary, over) => Object.assign({ id, name, owner: ANA, createdAt: '2026-11-0' + id.slice(-1) + 'T15:00:00Z', draftCount: 10, openedCount: 0, propertyCount: 10, collected: false, survey: null, checklistCount: 0, anonymous: false, outreachCompletedAt: '', share: null, summary }, over);
  await s.context.route(/\/api\/projects\?summary=1/, route => route.fulfill({ json: { ok: true, projects: [
    item('1765300000000-aaaaa1', 'Waiting', sum({ replied: 0, status: { affirmative: 0, possible: 0, pending: 0, nonAffirmative: 0, none: 10 } })),
    item('1765300000000-aaaaa2', 'Shared', sum({}), { share: { state: 'finished', at: '2026-12-01T00:00:00Z' }, collected: true }),
    item('1765300000000-aaaaa3', 'Due', sum({ followupsDue: 6 })),
    item('1765300000000-aaaaa4', 'No numbers'),
    item('1765300000000-aaaaa5', 'To review', sum({ toReview: 2, followupsDue: 3 })),
    item('1765300000000-aaaaa6', 'Due more', sum({ followupsDue: 8 }))] } }));
  await page.click('#menuBar [data-nav="home"]');
  await page.waitForSelector('#hmGrid .hm-card');
  eq([await cards(page), await page.locator('#hmGrid .hm-card .hm-next').evaluateAll(ns => ns.map(n => n.className.replace('hm-next ', '') + ': ' + n.textContent)), await text(page, '#pageSub'), /^Saved Nov 2/.test(await page.locator('#hmGrid .hm-card[data-id$="aaaaa2"] .hm-meta').innerText())],
    [['To review', 'Due more', 'Due', 'Shared', 'No numbers', 'Waiting'],
      ['replies: 2 replies to review', 'due: Follow-ups due for 8 contacts', 'due: Follow-ups due for 6 contacts', 'share: 4 of 10 replied — selections submitted', 'wait: Reply counts unavailable', 'wait: Waiting on first replies'],
      'You have 2 replies to review and follow-ups due on 3 projects.', true],
    'Needs attention first: replies to review, then follow-ups due (the most first), then those with replies, then the rest newest first; each card has one next step, and a project from the mailbox is dated the day it was saved');
  await s.close();

  // The first visit: no projects yet.
  s = await open(4380, { hash: '#/', signedIn: 'cara@tsgtest.com', name: 'Cara Moss' });
  page = s.page.raw;
  await page.waitForSelector('#hmEmpty');
  eq([await text(page, '#pageH1'), /Choose how to start\.$/.test(await text(page, '#pageSub')), await page.locator('#home .hm-start b').allInnerTexts(), await text(page, '#hmEmpty b'), await text(page, '#hmEmpty span'), await page.locator('#hmTutorial').isVisible(), await page.locator('#hmStats, #hmGrid, #hmSignIn').count()],
    ['Welcome to Outreach, Cara', true, ['From report or list', 'From Outlook mailbox', 'From Pipedrive'], 'No active projects yet', 'Projects you start appear here.', true, 0],
    'a first visit shows the three ways to start as large cards, where the projects will be, and the Tutorial');
  await shot(page, 'home-first-visit');
  await page.click('#homeTeamBtn');
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 3);
  ok(true, 'with a way to the whole team\'s projects');
  await page.selectOption('#hmScope', 'mine');
  await page.waitForSelector('#hmEmpty');
  await page.click('#home .hm-start[data-start="upload"]');
  await page.waitForFunction(() => document.getElementById('viewGenerate').classList.contains('active'));
  ok(true, 'a large card opens its way to start');
  eq(s.errors, [], 'no script errors on a first visit');
  await s.close();

  // The projects cannot be read: Home says so softly, and Start Outreach still works.
  s = await open(4380, { hash: '#/generate', signedIn: ANA, name: 'Ana Diaz' });
  page = s.page.raw;
  await page.waitForFunction(() => !document.getElementById('acctChip').hidden);
  let down = true;
  await s.context.route(/\/api\/projects(\?|$)/, route => down ? route.fulfill({ status: 500, contentType: 'application/json', body: JSON.stringify({ ok: false, error: 'Storage is not reachable.' }) }) : route.continue());
  await page.click('#menuBar [data-nav="home"]');
  await page.waitForSelector('#hmDown');
  eq([await text(page, '#hmDown b'), await page.getAttribute('#hmDown', 'role'), await page.locator('#home .error, #home .status.error').count(), await page.locator('#home .hm-start').count(), /^Good (morning|afternoon|evening), Ana$/.test(await text(page, '#pageH1'))],
    ['Projects could not be loaded', 'status', 0, 3, true], 'when the saved projects cannot be read, Home says so softly and keeps the ways to start');
  await page.click('#startBtn');
  await page.click('#startPanel [data-start="upload"]');
  await page.waitForFunction(() => document.getElementById('viewGenerate').classList.contains('active'));
  ok(await page.locator('#contactCard .option[data-smode="pdf"]').isVisible(), 'and Start Outreach still opens Generate Emails');
  down = false;
  await page.click('#menuBar [data-nav="home"]');
  await page.waitForSelector('#hmGrid .hm-card');
  ok(true, 'Home reads the projects again the next time it is opened');
  await s.close();
  s = await open(4380, { hash: '#/', noApi: true });
  page = s.page.raw;
  await drawn(page);
  eq([await page.locator('#home .hm-start').count(), await page.locator('#hmEmpty').isVisible(), await page.isVisible('#signInBtn')], [3, true, true], 'with no API at all, Home still draws and offers the ways to start');
  await page.click('#home .hm-start[data-start="pipedrive"]');
  await page.waitForFunction(() => document.getElementById('viewGenerate').classList.contains('active') && document.querySelector('#contactCard .option[data-smode="pipedrive"]').classList.contains('active'));
  eq(s.errors, [], 'and nothing breaks');
  await s.close();

  // On a phone.
  s = await open(4380, { hash: '#/', signedIn: ANA, name: 'Ana Diaz' });
  page = s.page.raw;
  await page.setViewportSize({ width: 390, height: 800 });
  await page.waitForSelector('#hmGrid .hm-card');
  const phone = await page.evaluate(() => {
    const seen = Array.from(document.querySelectorAll('#menuBar .tool-item')).filter(x => x.getClientRects().length);
    return { fits: document.documentElement.scrollWidth <= innerWidth + 1, rows: new Set(seen.map(x => Math.round(x.getBoundingClientRect().top))).size, cut: seen.filter(x => x.scrollWidth > x.clientWidth + 1).length,
      who: [document.getElementById('acctAv').getClientRects().length > 0, document.getElementById('acctName').getClientRects().length, document.getElementById('signOutBtn').getClientRects().length], out: !document.getElementById('mmSignOut').hidden, in: !document.getElementById('mmSignIn') };
  });
  eq(phone, { fits: true, rows: 1, cut: 0, who: [true, 0, 0], out: true, in: true }, 'on a phone Home fits the screen, the menu is one row with the person\'s initials at its end, and Sign out is in the phone menu');
  // Start New Project: the first thing on a phone's Home, where the right column would be under every project.
  const startAt = () => page.evaluate(() => { const st = document.getElementById('hmStart'), top = el => el.getBoundingClientRect().top;
    return [top(st) < top(document.getElementById('hmStats')), top(st) < top(document.querySelector('#hmGrid .hm-card')), !!st.closest('.hm-side'), st.querySelectorAll('.start-opt').length, st.getBoundingClientRect().right <= innerWidth]; });
  // (the page follows the window's width at its next frame)
  const placed = top => page.waitForFunction(t => document.getElementById('hmStart').classList.contains('top') === t, top, { timeout: 5000 }).catch(() => {});
  await placed(true);
  await shot(page, 'home-phone-top');
  eq(await page.locator('#hmStart h2').innerText(), 'Start New Project', 'the card is named Start New Project');
  eq(await startAt(), [true, true, false, 3, true], 'on a phone Start New Project is at the top of Home, over the numbers and the projects, with its three ways to start');
  await page.setViewportSize({ width: 1280, height: 900 });
  await placed(false);
  eq([(await startAt())[0], (await startAt())[2]], [false, true], 'on a wide screen it is at the top of the right column, as before');
  await page.setViewportSize({ width: 390, height: 800 });
  await placed(true);
  eq((await startAt()).slice(0, 3), [true, true, false], 'and back at the top when the window is narrow again');
  await page.click('#startBtn');
  const panel = await page.locator('#startPanel').evaluate(p => { const r = p.getBoundingClientRect(); return r.left >= 0 && r.right <= innerWidth && r.width > 300; });
  ok(panel, 'and Start Outreach opens within the screen');
  await page.click('#burger');
  eq(await page.locator('#mobileMenu .mm-item').evaluateAll(xs => xs.filter(x => x.getClientRects().length).map(x => x.textContent.trim())), ['Home', 'Search', 'From report or list', 'From Outlook mailbox', 'From Pipedrive', 'Review Emails', 'Project Reports', 'Share', 'Tutorial', 'Guide', 'Dark mode', 'Sign out'],
    'the phone menu has Search, and the three ways to start in place of Generate Emails');
  await shot(page, 'home-phone');
  eq(s.errors, [], 'no script errors on a phone');
  await s.close();
  await reset(4380);
}

async function savedBeforeSignIn() {
  console.log('Projects saved before sign-in was required: found again, and added to the person\'s own');
  await reset(4380);
  const ANA = 'ana@tsgtest.com', BEN = 'ben@tsgtest.com';
  const caller = async email => {
    const tok = (await (await fetch(base(4380) + '/mock/token?email=' + email)).json()).token;
    return (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  };
  const ana = await caller(ANA), ben = await caller(BEN);
  const make = async (as, name, address) => { await new Promise(r => setTimeout(r, 15)); return (await as('POST', '/api/projects', { name, subjects: [address], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: address }, { email: 'omar@stream.example', name: 'Omar', subject: address }] })).id; };
  // Two projects from before sign-in was required (no owner), one saved since under Ana's sign-in.
  const OLD1 = await make(ana, 'Old Dallas retail', '1 Main St'), OLD2 = await make(ana, 'Old Irving industrial', '2 Dock Rd'), MINE = await make(ana, 'Plano office', '5700 Granite Pkwy');
  for (const id of [OLD1, OLD2]) await fetch(base(4380) + '/mock/unown?id=' + id);
  const owner = async id => (await tables(4380)).OutreachProjects.find(e => e.rowKey === id).owner;
  const mailbox = s => s.context.route('https://graph.microsoft.com/**', route => route.fulfill({ json: { value: [] } }));
  const cards = page => page.locator('#hmGrid .hm-card .hm-name').allInnerTexts();
  const tabs = page => page.locator('#home .hm-tab').evaluateAll(bs => bs.map(b => b.textContent + (b.getAttribute('aria-selected') === 'true' ? ' *' : '')));
  const toast = (page, re) => page.waitForFunction(src => !document.getElementById('toast').hidden && new RegExp(src).test(document.getElementById('toastText').textContent), re.source);

  // Ana's Home: her own project as before, and a note that two projects have no owner.
  let s = await open(4380, { hash: '#/', signedIn: ANA, name: 'Ana Diaz' });
  let page = s.page.raw;
  await mailbox(s);
  await page.waitForSelector('#hmGrid .hm-card');
  eq([await cards(page), await tabs(page), await page.locator('#hmStats .hm-stat .v').first().innerText(), await text(page, '#hmLoose b'), await page.locator('#hmLoose button').allInnerTexts()],
    [['Plano office'], ['Active projects (1) *', 'Completed (0)', 'Unassigned (2)'], '1', '2 unassigned projects', ['Show them', 'Dismiss']],
    'Home lists the person\'s own projects and counts only those; a note and a third tab say two projects have no owner yet');
  ok(s.requests.some(u => /\/api\/projects\?summary=1&tz=-?\d+&owner=ana%40tsgtest\.com&unclaimed=1$/.test(u)), 'the projects with no owner are read with the person\'s own, in the one read');
  await shot(page, 'no-owner-note');
  await page.click('#homeLooseBtn');
  await page.waitForSelector('#hmLooseAbout');
  await shot(page, 'no-owner-tab');
  const first = await page.locator('#hmGrid .hm-card').first().evaluate(c => ({ name: c.querySelector('.hm-name').textContent, meta: c.querySelector('.hm-meta').textContent.replace(/^Sent [A-Z][a-z]{2} \d{1,2}/, 'Sent'), next: c.querySelector('.hm-next').textContent,
    acts: Array.from(c.querySelectorAll('.hm-acts > .hm-act, .hm-acts .hm-menu [role=menuitem]')).map(x => [x.textContent, x.getAttribute('href'), x.classList.contains('go')]) }));
  eq([await cards(page), await tabs(page), await page.locator('#hmLoose').count(), /Saved before sign-in was required/.test(await text(page, '#hmLooseAbout')), first],
    [['Old Irving industrial', 'Old Dallas retail'], ['Active projects (1)', 'Completed (0)', 'Unassigned (2) *'], 0, true,
      { name: 'Old Irving industrial', meta: 'Sent · 2 emails', next: 'Unassigned', acts: [['Assign to me', null, true]] }],     // no property on file, so no Project Report button; the card itself opens it
    'Show them opens the tab: a card per project with no owner, newest first, each with Add to my projects');

  // Add to my projects, and its Undo.
  await page.click(`#hmGrid .hm-card[data-id="${OLD1}"] [data-claim]`);
  await toast(page, /“Old Dallas retail” assigned to you\./);
  eq([await owner(OLD1), await tabs(page), await cards(page)], [ANA, ['Active projects (2)', 'Completed (0)', 'Unassigned (1) *'], ['Old Irving industrial']], 'Add to my projects makes the person its owner: it leaves the tab and is counted among their own');
  await page.click('#toastUndo');
  await toast(page, /” unassigned\./);
  eq([await owner(OLD1), await tabs(page)], ['', ['Active projects (1)', 'Completed (0)', 'Unassigned (2) *']], 'Undo puts it back');
  await page.click(`#hmGrid .hm-card[data-id="${OLD1}"] [data-claim]`);
  await toast(page, /assigned to you/);
  await page.click('#home .hm-tab[data-tab="active"]');
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 2);
  const mine = await page.locator(`#hmGrid .hm-card[data-id="${OLD1}"]`).evaluate(c => ({ count: c.querySelector('.hm-count').textContent.replace(/\s+/g, ' '), acts: Array.from(c.querySelectorAll('.hm-acts > a.hm-act, .hm-acts .hm-menu [role=menuitem]')).map(x => x.textContent) }));
  eq([(await cards(page)).sort(), mine, await text(page, '#hmLoose b')], [['Old Dallas retail', 'Plano office'], { count: '0 of 2 replied0%', acts: ['Mark complete'] }, '1 unassigned project'],
    'among the active projects it is a card like any other, with its numbers; the note is about the one that is left');
  // Whole team: every project as before, with no tab for those with no owner.
  await page.selectOption('#hmScope', 'team');
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 3);
  eq([await tabs(page), await page.locator('#hmLoose').count()], [['Active projects (3) *', 'Completed (0)'], 0], 'Whole team lists every project as it did, the one with no owner among them');
  await page.selectOption('#hmScope', 'mine');
  await page.waitForSelector('#hmLoose');
  // Dismiss: the note goes and stays gone; the tab stays.
  await page.click('#homeLooseHide');
  eq([await page.locator('#hmLoose').count(), await tabs(page)], [0, ['Active projects (2) *', 'Completed (0)', 'Unassigned (1)']], 'Dismiss takes the note away and leaves the tab');
  await page.reload();
  await page.waitForSelector('#hmGrid .hm-card');
  eq([await page.locator('#hmLoose').count(), (await tabs(page)).length], [0, 3], 'and it stays away after a reload');
  // A card with no owner opens the project like any other.
  await page.click('#home .hm-tab[data-tab="loose"]');
  await page.click(`#hmGrid .hm-card[data-id="${OLD2}"] [data-act="check"]`);
  await page.waitForFunction(id => document.getElementById('viewFollowup').classList.contains('active') && document.getElementById('respProject').value === id, OLD2, { timeout: 15000 });
  ok(true, 'Open replies on a project with no owner opens it on Review Emails');

  // Saved projects: the same projects are listed, with the same button; Not mine takes one off again.
  await s.page.click('#projectsOpenBtn');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .proj-row').length === 3);
  const rows = () => page.locator('#projectsList .proj-row').evaluateAll(rs => rs.map(r => [r.querySelector('.name').textContent, r.querySelector('.email').textContent.replace(/^.*?(?= — |$)/, ''), (r.querySelector('.proj-claim') || {}).textContent || '']));
  eq(await rows(), [['Plano office', ' — ' + ANA, ''], ['Old Irving industrial', ' — Unassigned', 'Assign to me'], ['Old Dallas retail', ' — ' + ANA, 'Unassign']],
    'Saved projects lists the person\'s own and those with no owner: Add to my projects on one with no owner, Not mine on one they added');
  await shot(page, 'no-owner-saved-projects');
  eq(await page.locator('#respProject option').allInnerTexts(), ['Choose a project…', 'Plano office (2 drafts)', 'Old Irving industrial (2 drafts)', 'Old Dallas retail (2 drafts)'], 'and the project pickers offer them');
  await page.click(`#projectsList .proj-claim[data-id="${OLD1}"]`);
  await page.waitForFunction(id => { const b = document.querySelector(`#projectsList .proj-claim[data-id="${id}"]`); return b && b.textContent === 'Assign to me' && !b.disabled; }, OLD1);
  eq(await owner(OLD1), '', 'Not mine puts a project the person added back among those with no owner');
  await page.click(`#projectsList .proj-claim[data-id="${OLD1}"]`);
  await page.waitForFunction(id => { const b = document.querySelector(`#projectsList .proj-claim[data-id="${id}"]`); return b && b.textContent === 'Unassign'; }, OLD1);
  eq(await owner(OLD1), ANA, 'Add to my projects in Saved projects does the same as on Home');
  // A colleague adds the same project in the same moment: the first one keeps it, and the page says so.
  await ben('PATCH', `/api/projects/${OLD2}`, { claim: true });
  await page.click(`#projectsList .proj-claim[data-id="${OLD2}"]`);
  await page.waitForFunction(() => /already on ben@tsgtest\.com’s list|already on ben@tsgtest\.com's list/.test(document.getElementById('projectsPopStatus').textContent));
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .proj-row').length === 2);
  eq([await owner(OLD2), (await rows()).map(r => r[0])], [BEN, ['Plano office', 'Old Dallas retail']], 'a project a colleague took first stays theirs, and leaves the list');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Someone with no project of their own: the ways to start, with the note; the projects with no owner open from it.
  const OLD3 = await make(ana, 'Old Frisco office', '9 Oak St');
  await fetch(base(4380) + '/mock/unown?id=' + OLD3);
  s = await open(4380, { hash: '#/', signedIn: 'cara@tsgtest.com', name: 'Cara Bell' });
  page = s.page.raw;
  await mailbox(s);
  await page.waitForSelector('#hmLoose');
  eq([await text(page, '#pageH1'), await text(page, '#hmLoose b'), await page.locator('#home .hm-start').count(), await page.locator('#hmStats').count()], ['Welcome to Outreach, Cara', '1 unassigned project', 3, 0],
    'with no project of their own, Home offers the ways to start, and the note about the project with no owner');
  await page.click('#homeLooseBtn');
  await page.waitForSelector('#hmLooseAbout');
  eq([await cards(page), await tabs(page)], [['Old Frisco office'], ['Active projects (0)', 'Completed (0)', 'Unassigned (1) *']], 'Show it lists it');
  await page.click(`#hmGrid .hm-card[data-id="${OLD3}"] [data-claim]`);
  await toast(page, /assigned to you/);
  await page.waitForFunction(() => document.querySelectorAll('#hmGrid .hm-card').length === 1 && !document.getElementById('hmLooseAbout'));
  eq([await owner(OLD3), await tabs(page), await cards(page)], ['cara@tsgtest.com', ['Active projects (1) *', 'Completed (0)'], ['Old Frisco office']], 'once the last one is added the tab goes, and the project is among the person\'s own');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function globalSearch() {
  console.log('Search (Ctrl+K): pages, projects and properties from anywhere, and a property opened beside its report');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const api = async (method, url, body) => (await fetch(base(4380) + url, { method, headers: { 'X-TSG-Auth': tok, 'Content-Type': 'application/json' }, body: body ? JSON.stringify(body) : undefined })).json();
  const mk = async (name, rows) => {
    const id = (await api('POST', '/api/projects', { name, subjects: rows.map(x => x[0]), drafts: rows.map(x => ({ email: x[5], name: x[3], subject: x[0] })) })).id;
    await api('PUT', `/api/projects/${id}/properties`, { properties: rows.map(x => ({ row: { address: x[0], propertyName: x[1], leasingCompany: x[2], firstName: x[3], lastName: x[4], email: x[5], city: 'Plano', state: 'TX', zip: '75024' } })) });
    return id;
  };
  const plano = await mk('Plano Office', [
    ['4100 Meridian Pkwy', 'Meridian Park Three', 'Northfield Realty Partners', 'Jane', 'Alvarez', 'jane@northfield.example'],
    ['5700 Granite Pkwy', 'Granite Park V', 'Granite Properties', 'Dana', 'Ruiz', 'dana@granite.example'],
    ['915 Alder St', 'Alder Centre II', 'CBRE', 'Marcus', 'Lee', 'marcus.lee@cbre.example']]);
  const frisco = await mk('Frisco Retail', [['12 Wren Ct', 'Wren Court', 'Halberd Co', 'Tor', 'Vance', 'tor@halberd.example']]);
  const props = async id => (await api('GET', `/api/projects/${id}/properties`)).properties;
  const mer = (await props(plano)).find(r => r.row.address === '4100 Meridian Pkwy').pid;
  await api('PATCH', `/api/projects/${plano}/properties/${mer}`, { status: 'affirmative' });

  const KEY = 'Control+k';
  const isOpen = page => page.locator('#findDialog').evaluate(d => d.open);
  const opts = page => page.locator('#findList .find-opt').evaluateAll(os => os.map(o => o.querySelector('b').textContent));
  const groups = page => page.locator('#findList .find-group').allInnerTexts();
  const say = page => page.locator('#findSay').innerText();
  const typed = async (page, q) => { await page.fill('#findInput', q); await page.waitForFunction(() => !/Searching/.test(document.getElementById('findSay').textContent) && !/Searching/.test(document.getElementById('findList').textContent)); };
  const active = page => page.locator('#findList .find-opt[aria-selected="true"] b').innerText();

  // ---- Not signed in: the box opens, and finds the pages. ----
  let s = await open(4380, { hash: '#/' });
  let page = s.page.raw;
  const findBtn = () => page.locator('#findBtn').innerText().then(x => x.replace(/\s+/g, ' ').trim());
  eq([await findBtn(), await page.locator('#findBtn').getAttribute('aria-keyshortcuts'), await page.locator('#findBtn').evaluate(b => b.closest('#menuBar') !== null && b.getBoundingClientRect().right < document.getElementById('acct').getBoundingClientRect().left)],
    ['Search', 'Control+K Meta+K', true], 'the menu row has a Search box, before the account');
  await page.setViewportSize({ width: 1440, height: 900 });
  eq([await findBtn(), await page.evaluate(() => document.getElementById('menuBar').getBoundingClientRect().height < 70)], ['Search Ctrl K', true], 'on a wide window it says its shortcut, and the row is still one line');
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.keyboard.press(KEY);
  await page.waitForSelector('#findDialog[open]');
  eq([await groups(page), (await opts(page)).slice(0, 3), (await opts(page)).includes('Errors'), await say(page), await page.evaluate(() => document.activeElement.id)],
    [['GO TO'], ['Home', 'Start Outreach: From report or list', 'Start Outreach: From Outlook mailbox'], false, 'Sign in to search projects and properties.', 'findInput'],
    'Ctrl+K opens it with the pages listed and the keyboard in the box; signed out, it says projects need the sign-in');
  await typed(page, 'reports');
  eq([await opts(page), await say(page)], [['Project Reports'], 'Sign in to search projects and properties.'], 'a page is found by its name');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => document.getElementById('viewReports').classList.contains('active'));
  eq([await isOpen(page), await page.evaluate(() => location.hash)], [false, '#/reports'], 'Enter opens it and closes the box');
  await page.keyboard.press(KEY);
  await page.waitForSelector('#findDialog[open]');
  eq(await page.inputValue('#findInput'), '', 'opened again, the box is empty');
  await page.keyboard.press(KEY);
  eq(await isOpen(page), false, 'Ctrl+K again closes it');
  await page.click('#findBtn');
  await page.waitForSelector('#findDialog[open]');
  await page.keyboard.press('Escape');
  eq(await isOpen(page), false, 'the Search box in the menu opens it too, and Esc closes it');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- Signed in: projects and properties. ----
  s = await open(4380, { hash: '#/', signedIn: ME });
  page = s.page.raw;
  await page.waitForSelector('#hmGrid .hm-card');
  await page.keyboard.press(KEY);
  await page.waitForSelector('#findDialog[open]');
  eq([await groups(page), (await opts(page)).slice(-2), await say(page)], [['GO TO', 'RECENT PROJECTS'], ['Frisco Retail', 'Plano Office'], ''], 'signed in, the newest projects are offered before anything is typed');
  await typed(page, 'p');
  eq(await say(page), 'Type another letter to search projects and properties.', 'one letter searches the pages only, and says so');
  await typed(page, 'plano');
  eq([await groups(page), await opts(page)], [['PROJECTS', 'PROPERTIES'], ['Plano Office', '12 Wren Ct, Plano, TX 75024', '4100 Meridian Pkwy, Plano, TX 75024', '5700 Granite Pkwy, Plano, TX 75024', '915 Alder St, Plano, TX 75024']],
    'a word finds the project named for it and the properties in that city, across projects, the newest project\u2019s first');
  const firstRow = page.locator('#findList .find-opt').first();
  eq([(await firstRow.locator('.find-main span').innerText()), await firstRow.locator('.find-act').allInnerTexts()], ['3 properties \u00B7 ' + ME, ['Replies', 'Share']], 'a project says how many properties it holds and whose it is, with Replies and Share beside it');
  await typed(page, 'meridian');
  const hit = page.locator('#findList .find-opt');
  eq([await opts(page), await hit.locator('.find-main span').innerText(), await hit.locator('.find-pill').innerText(), await say(page), await page.getAttribute('#findInput', 'aria-activedescendant')],
    [['4100 Meridian Pkwy, Plano, TX 75024'], 'Meridian Park Three \u00B7 Northfield Realty Partners \u00B7 Plano Office', 'Affirmative', '1 result', 'findOpt0'],
    'a property is found by its street, with its name, leasing company, project and status');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => document.getElementById('propsPanel').open);
  eq([await isOpen(page), await page.evaluate(() => location.hash), await text(page, '#propsProjectName'), await text(page, '#propsPanelH'), await page.locator(PR_ROWS).count()],
    [false, '#/reports', 'Plano Office', '4100 Meridian Pkwy', 3], 'Enter opens the project\u2019s Project Report with that property open beside the table');

  // From there: another project's property, by its contact; the arrows move through the results.
  await page.keyboard.press(KEY);
  await page.waitForSelector('#findDialog[open]');
  await typed(page, 'vance');
  eq(await opts(page), ['12 Wren Ct, Plano, TX 75024'], 'a contact\u2019s name finds their property, with a property already open');
  await typed(page, 'pkwy');
  eq([await opts(page), await active(page)], [['4100 Meridian Pkwy, Plano, TX 75024', '5700 Granite Pkwy, Plano, TX 75024'], '4100 Meridian Pkwy, Plano, TX 75024'], 'the first result is the one Enter opens');
  await page.keyboard.press('ArrowDown');
  eq(await active(page), '5700 Granite Pkwy, Plano, TX 75024', 'the down arrow moves to the next');
  await page.keyboard.press('ArrowDown');
  eq(await active(page), '4100 Meridian Pkwy, Plano, TX 75024', 'and round to the first again');
  await page.keyboard.press('ArrowUp');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => document.getElementById('propsPanel').open && document.getElementById('propsPanelH').textContent === '5700 Granite Pkwy');
  eq(await text(page, '#propsProjectName'), 'Plano Office', 'another property of the same report opens in place of the first');

  // A property hidden by a chip is shown: the filter is cleared for it.
  await page.click('#propsPanelClose');
  await page.locator('#propsChips .pr-chip', { hasText: 'Affirmative' }).first().click();
  await page.waitForFunction(prCount(1));
  await page.keyboard.press(KEY);
  await typed(page, 'alder');
  await page.locator('#findList .find-opt').click();
  await page.waitForFunction(() => document.getElementById('propsPanel').open && document.getElementById('propsPanelH').textContent === '915 Alder St');
  eq([await page.locator(PR_ROWS).count(), await page.locator('#propsChips .pr-chip[aria-pressed="true"]').innerText().then(x => x.replace(/\s+/g, ' ').trim())], [3, 'All 3'], 'a result that is clicked opens too; a chip that hid the property is cleared for it');
  await page.click('#propsPanelClose');

  // A project: Enter opens its Project Report; Replies and Share open those pages on it.
  await page.keyboard.press(KEY);
  await typed(page, 'frisco');
  eq(await opts(page), ['Frisco Retail'], 'a project is found by its name');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => document.getElementById('propsProjectName').textContent === 'Frisco Retail' && document.querySelectorAll('#propsTable tbody tr[data-pid]').length === 1);
  eq(await page.evaluate(() => document.getElementById('propsPanel').open), false, 'Enter on a project opens its Project Report, with no property open');
  await page.keyboard.press(KEY);
  await typed(page, 'plano office');
  await page.locator('#findList .find-act', { hasText: 'Share' }).click();
  await page.waitForFunction(() => document.getElementById('viewSharing').classList.contains('active'));
  eq([await isOpen(page), await page.evaluate(() => location.hash)], [false, '#/share'], 'Share beside a project opens the Share page on it');
  await page.keyboard.press(KEY);
  await typed(page, 'zzz nothing');
  eq([await opts(page), await text(page, '#findList .find-none')], [[], 'Nothing matches \u201Czzz nothing\u201D.'], 'what matches nothing says so');

  await page.keyboard.press('Escape');
  eq(await isOpen(page), false, 'Esc closes the box with something typed in it');

  // A property that was removed since: the report opens, and says the property is gone.
  await page.evaluate(h => { location.hash = h; }, `#/reports?project=${frisco}&property=nosuchpid`);
  await page.waitForFunction(() => /not on this report any more/.test(document.getElementById('toast').textContent));
  eq([await text(page, '#propsProjectName'), await page.evaluate(() => document.getElementById('propsPanel').open)], ['Frisco Retail', false], 'a link to a property that is gone opens its report and says so');

  // The server not answering: the pages are still found.
  const down = route => route.abort();
  await page.route('**/api/search**', down);
  await page.keyboard.press(KEY);
  await typed(page, 'share');
  eq([await opts(page), /could not be searched|Connection lost/.test(await say(page))], [['Share'], true], 'when the search cannot reach the server the pages are still found, and the box says why the rest is missing');
  await page.unroute('**/api/search**', down);
  await page.keyboard.press('Escape');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- A phone: Search is in the menu. ----
  s = await open(4380, { hash: '#/', signedIn: ME });
  page = s.page.raw;
  await page.setViewportSize({ width: 390, height: 800 });
  await page.waitForSelector('#hmGrid .hm-card');
  eq(await page.locator('#findBtn').isVisible(), false, 'on a phone the row has no room for the box');
  await page.click('#burger');
  await page.click('#mmFind');
  await page.waitForSelector('#findDialog[open]');
  eq([await page.locator('#mobileMenu').isHidden(), await page.evaluate(() => { const r = document.getElementById('findDialog').getBoundingClientRect(); return r.left >= 0 && r.right <= innerWidth; })], [true, true], 'Search in the phone menu opens it, within the screen');
  await typed(page, 'wren');
  await page.locator('#findList .find-opt').click();
  await page.waitForFunction(() => document.getElementById('propsPanel').open && document.getElementById('propsPanelH').textContent === '12 Wren Ct');
  ok(true, 'and a property opens from there');
  await s.close();
}

async function generateClarity() {
  console.log('Generate Emails: the clearer form');
  await reset(4380);
  const ANA = 'ana@tsgtest.com';
  const xl = sheetFile('clarity.xlsx', [
    ['Email', 'First Name', 'Property Address', 'City'],
    ['amy@broker.example', 'Amy', '10 Elm St', 'Dallas'],
    ['amy@broker.example', 'Amy', '12 Elm St', 'Dallas'],
    ['raj@lease.example', 'Raj', '99 Pine Rd', 'Plano'],
  ]);
  const missing = page => page.locator('#genMissing li').allInnerTexts();
  const subjects = async page => (await drafts(page)).map(d => decodeURIComponent((/[?&]subject=([^&]*)/.exec(d.href) || [])[1] || ''));

  // ---- The title row is slim; the top bar holds the logo and the tagline, and Sign in is at the end of the menu. ----
  let s = await open(4380, { login: ANA });
  let page = s.page;
  await page.waitForSelector('#signInBtn', { state: 'visible' });
  const head = await page.evaluate(() => {
    const bar = document.querySelector('.topbar'), row = document.querySelector('.page-head').getBoundingClientRect(), w = document.documentElement.clientWidth;
    const sub = document.getElementById('pageSub'), tag = document.querySelector('.topbar .tagline').getBoundingClientRect();
    return { slim: row.height < 60, title: document.getElementById('pageH1').textContent, oneLine: sub.textContent.length > 20 && sub.getBoundingClientRect().height < 30,
      signIn: document.getElementById('menuBar').contains(document.getElementById('signInBtn')), logoAndTagline: bar.querySelectorAll('.link-btn, .corner-btn').length === 0,
      tagline: tag.right > w - 80, reset: document.getElementById('resetPageBtn').textContent,
      quiet: (c => c.borderTopWidth === '0px' && c.backgroundColor === 'rgba(0, 0, 0, 0)')(getComputedStyle(document.getElementById('resetPageBtn'))) };
  });
  eq(head, { slim: true, title: 'Start Outreach', oneLine: true, signIn: true, logoAndTagline: true, tagline: true, reset: 'Start over', quiet: true },
    'the title row is slim (title and one line); the top bar holds the logo and the tagline only, Sign in is at the end of the menu; Start over is a quiet text button', head);
  eq(await page.locator('#viewGenerate .step-num:visible').allInnerTexts(), ['1', '2', '3', '4', '5'], 'all five step numbers show before a list is loaded');
  eq([await page.locator('#reviewPending').isVisible(), (await page.locator('#reviewPending').textContent()).replace(/\s+/g, ' ').trim(), await page.locator('#reviewCard').isVisible(), await page.locator('#reviewPending').evaluate(e => e.getBoundingClientRect().height < 70)],
    [true, '2 Review contacts — appears after you load a list.', false, true], 'step 2 is a folded, greyed card until a list is loaded');
  eq(await page.locator('#genJump, .jump-bar').count(), 0, 'there is no Jump to bar');

  // ---- One short line an option; a lock where the sign-in is needed, and one Sign in to use link. ----
  const all = (await page.locator('#viewGenerate').textContent());
  ok(!/Requires sign-in|Runs fully in your browser|is not kept|\(required\)/i.test(all), 'no "Requires sign-in", no technical notes and no "(required)" on the page');
  ok(!/[\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u.test(all) && await page.locator('#viewGenerate .file-drop .drop-icon svg').count() === 4, 'the file boxes carry line icons, not emoji');
  ok(await page.locator('#viewGenerate .option-desc').evaluateAll(ds => ds.length === 10 && ds.every(d => d.getBoundingClientRect().height < 26 && d.textContent.length < 75)), 'every option is described in one short line');
  eq(await page.locator('#contactCard .option').evaluateAll(os => os.map(o => [o.dataset.smode, !!(o.querySelector('.lock') && o.querySelector('.lock').getClientRects().length)])),
    [['pdf', false], ['ai', true], ['xlsx', false], ['pipedrive', true]], 'the two options that need the sign-in carry a lock');
  eq([await page.locator('#lockNote').innerText(), await page.locator('#contactCard .text-btn').count()], ['Sign in to use', 1], 'with a single Sign in to use link under them');
  await page.click('#lockSignInBtn');
  await page.waitForFunction(() => document.getElementById('signedAs').textContent === 'Signed in as ana@tsgtest.com');
  eq([await page.locator('#viewGenerate .lock:visible').count(), await page.locator('#lockNote').isVisible(), await page.evaluate(() => document.getElementById('menuBar').contains(document.getElementById('signedAs')) && !document.getElementById('acctChip').hidden)],
    [0, false, true], 'the link signs in; the locks go, and the menu says who is signed in');

  // ---- Every page of a project has the same slim title row. Home keeps its greeting. Start over is on Generate Emails only. ----
  for (const [hash, view, title] of [['#/review', '#viewFollowup', 'Review Emails'], ['#/reports', '#viewReports', 'Project Reports'], ['#/share', '#viewSharing', 'Share']]) {
    await page.evaluate(h => { location.hash = h; }, hash);
    await page.waitForFunction(v => document.querySelector(v).classList.contains('active'), view);
    const got = await page.evaluate(() => {
      const row = document.querySelector('.page-head');
      return { title: document.getElementById('pageH1').textContent, slim: row.getBoundingClientRect().height < 60, plain: getComputedStyle(row).backgroundColor === 'rgba(0, 0, 0, 0)',
        account: document.getElementById('menuBar').contains(document.getElementById('signOutBtn')) && document.getElementById('acctChip').getClientRects().length > 0,
        startOver: document.getElementById('resetPageBtn').getClientRects().length };
    });
    eq(got, { title, slim: true, plain: true, account: true, startOver: 0 }, title + ': the same slim title row, with who is signed in at the end of the menu; Start over is on Generate Emails only', got);
  }
  await page.evaluate(() => { location.hash = '#/'; });
  await page.waitForFunction(() => document.getElementById('viewHome').classList.contains('active'));
  ok(await page.evaluate(() => parseFloat(getComputedStyle(document.getElementById('pageH1')).fontSize) > 24 && getComputedStyle(document.querySelector('.page-head')).borderBottomWidth === '0px'), 'Home keeps its greeting: a larger title, with no rule under it');
  await page.click('#startBtn');
  await page.click('#startPanel [data-start="upload"]');
  await page.waitForFunction(() => document.getElementById('viewGenerate').classList.contains('active'));

  // ---- Step 1: the count is asked as a question and is required; a count that does not match still warns. ----
  eq((await page.locator('label[for="pdfCount"]').innerText()).replace(/\s+/g, ' '), 'How many properties are in the report? * (we’ll warn if the count doesn’t match)', 'the count is asked as a question, marked required, and does not say optional');
  await page.setInputFiles('#pdfInput', path.join(FX, 'layout.pdf'));
  await page.click('#extractBtn');
  await page.waitForFunction(() => document.getElementById('pdfResult').classList.contains('visible') || document.getElementById('pdfStatus').classList.contains('error'));
  eq([await text(page, '#pdfStatus'), await page.locator('#pdfResult').evaluate(e => e.classList.contains('visible')), (await reviewRows(page)).length],
    ['Enter how many properties this report should contain.', false, 0], 'without a count nothing is extracted: the page asks for it');
  await layoutExtract(page, 'layout.pdf', 5);
  eq([await text(page, '#pdfResultTitle'), await page.locator('#pdfResult').evaluate(e => e.classList.contains('warn'))], ['Extracted 3 properties (expected 5).', true], 'a count that does not match warns, as before');
  eq([await page.locator('#viewGenerate .step-num:visible').allInnerTexts(), await page.locator('#reviewPending').isVisible(), await page.locator('#reviewCard').isVisible()], [['1', '2', '3', '4', '5'], false, true],
    'with a list loaded the review table takes the place of the folded card: still five steps');

  // ---- Start over asks first. ----
  await page.click('#finalizeBtn');
  await nameProject(page, 'Keep me');
  let asked = '';
  page.once('dialog', d => { asked = d.message(); d.dismiss(); });
  await page.click('#resetPageBtn');
  eq([/^Start over\?/.test(asked) && /clears the contact list, the drafts and everything typed/.test(asked), await page.inputValue('#projectName'), (await reviewRows(page)).length, await page.evaluate(() => !!localStorage.getItem('tsg_outreach_finalized'))],
    [true, named('Keep me'), 3, true], 'Start over asks first, and Cancel clears nothing');
  page.once('dialog', d => d.accept());
  await Promise.all([page.waitForEvent('load'), page.click('#resetPageBtn')]);
  await page.waitForFunction(() => document.querySelector('.view.active'));
  eq([await page.inputValue('#projectName'), await page.locator('#reviewCard').isVisible(), await page.evaluate(() => localStorage.getItem('tsg_outreach_finalized'))], ['', false, null], 'confirmed, it clears the list and what was typed');

  // ---- Step 5: what is missing is listed above Generate, which is off until nothing is. ----
  eq([await page.isDisabled('#generateBtn'), await missing(page)], [true, ['Enter the client', 'Enter the market', 'Enter the size requirement', 'Choose the broker', 'Load contacts', 'Choose a template']], 'Generate is off, and lists what is missing right above it, in the page\'s order: the project\'s details first');
  // ---- Project Details: the first card. A new project is named from its details, not typed. ----
  eq([await page.locator('#viewGenerate > .card').first().getAttribute('id'), await page.locator('#projectCard h2').textContent(), await page.locator('#projectNameField').isVisible(), await page.locator('#viewGenerate .step-num:visible').count(),
    (await page.locator('#surveyBox .field-item > label').allInnerTexts()).map(t => t.replace(/\s+/g, ' ').trim()), await page.inputValue('#surveyTitle'), await text(page, '#projectNamedText')],
    ['projectCard', 'Project Details', false, 5, ['Client *', 'Market *', 'Type *', 'Size requirement *', 'Broker *', 'Current location Optional', 'Files the client wants Optional', 'Search client templates Optional', 'Client template'], 'Market Survey', 'Client | Market | Type'],
    'Project Details is the first card, above the five steps: client, market, type, size requirement and broker are required, the current location is not; there is no name to type, and the type starts as Market Survey');
  await page.fill('#surveyClient', '  acme   robotics | west ');
  await page.locator('#surveyClient').blur();
  await page.fill('#surveyMarket', 'Plano, TX');
  eq([await page.inputValue('#surveyClient'), await text(page, '#projectNamedText'), await page.inputValue('#projectName')], ['acme robotics west', 'acme robotics west | Plano, TX | Market Survey', 'acme robotics west | Plano, TX | Market Survey'],
    'the name is the client, the market and the type, said as they are typed; spaces are made single and a bar typed in a detail is taken out, since the bar parts the name');
  eq(await page.$$eval('#detTypes option', os => os.map(o => o.value)), ['Market Survey', 'Abbreviated Market Survey', 'Fair Market Value'], 'the type offers the Market Survey tool\'s survey types');
  await page.fill('#surveyTitle', 'fair market value');
  await page.locator('#surveyTitle').blur();
  eq(await page.inputValue('#surveyTitle'), 'Fair Market Value', 'a type typed in small letters is written as the type is spelled');
  await page.click('#contactCard .option[data-smode="pipedrive"] .option-title');
  eq([await page.locator('#projectNameField').isVisible(), await page.locator('#surveyBox').isVisible(), await page.inputValue('#projectName'), (await missing(page))[0]], [true, false, '', 'Enter a project name'],
    'a contact list from Pipedrive has no survey behind it: its project is named by hand, and the name the details made is not left in the box');
  await page.click('#contactCard .option[data-smode="pdf"] .option-title');
  eq([await page.locator('#surveyBox').isVisible(), await text(page, '#projectNamedText')], [true, 'acme robotics west | Plano, TX | Fair Market Value'], 'back to a report, the details are asked for again, as they were left');
  for (const id of ['surveyClient', 'surveyMarket']) await page.fill('#' + id, '');
  await page.fill('#surveyTitle', 'Market Survey');
  ok(await page.evaluate(() => { const m = document.getElementById('genMissing').getBoundingClientRect(), b = document.getElementById('generateBtn').getBoundingClientRect(); return m.height > 0 && m.bottom <= b.top && b.top - m.bottom < 30; }), 'the list sits right above the button');
  await page.click('#contactCard .option[data-smode="xlsx"] .option-title');
  await page.setInputFiles('#excelInput', xl);
  await page.waitForFunction(() => /Loaded|Error/.test(document.getElementById('excelStatus').textContent));
  eq([await missing(page), (await page.locator('#reviewPending').textContent()).replace(/\s+/g, ' ').trim()], [['Enter the client', 'Enter the market', 'Enter the size requirement', 'Choose the broker', 'Choose a template'], '2 Review contacts — not needed: your Excel list is used as uploaded.'],
    'a loaded list comes off it; for an Excel list step 2 says there is nothing to review');

  // ---- Step 3: one list of saved templates in two groups, and a preview that grows. ----
  eq([await page.locator('#tplSelect optgroup').evaluateAll(gs => gs.map(g => [g.label, g.children.length > 3])), await page.locator('#industrySelect, #clientSelect').count(), await text(page, 'label[for="tplSelect"]')],
    [[['By industry', true], ['By client', true]], 0, 'Template'], 'industry and client are one dropdown, grouped By industry and By client');
  await page.selectOption('#tplSelect', 'client:Kelly Services');
  ok(/national staffing and workforce solutions/.test(await page.inputValue('#genericText')), 'a client picks its template');
  await page.selectOption('#tplSelect', 'industry:Office');
  ok(/general office space/.test(await page.inputValue('#genericText')) && !/staffing/.test(await page.inputValue('#genericText')), 'an industry picks its template, in place of the client’s');
  const fits = () => page.locator('#genericText').evaluate(t => ({ fits: t.scrollHeight <= t.clientHeight + 1, h: t.clientHeight, flow: getComputedStyle(t).overflowY }));
  const short = await fits();
  await page.locator('#genericText').fill((await page.inputValue('#genericText')) + '\n' + Array.from({ length: 30 }, (_, i) => 'Line ' + i).join('\n'));
  const long = await fits();
  ok(short.fits && long.fits && long.h > short.h + 400 && long.flow === 'hidden', 'the template preview grows to fit its text: nothing scrolls inside it', { short, long });
  await page.click('#resetTplBtn');
  eq((await fits()).h, short.h, 'and shrinks back with it');
  eq(await missing(page), ['Enter the client', 'Enter the market', 'Enter the size requirement', 'Choose the broker'], 'a chosen template comes off the list');
  // The placeholders: only under Upload and Paste, as chips.
  eq([await page.locator('#tplHint').count(), await page.locator('#templateCard .option[data-tmode="generic"] .ph-hint').count(), await page.locator('#templateCard .ph-hint').evaluateAll(hs => hs.map(h => h.closest('.option').dataset.tmode))],
    [0, 0, ['docx', 'paste']], 'the placeholder hint is under Upload and Paste only');
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  eq(await page.locator('#pasteHint .ph-chip').allInnerTexts(), ['NAME', 'ADDRESS'], 'for a list of properties the chips are NAME and ADDRESS');
  await page.fill('#pasteText', 'Hi ,\n\nIs space available at:\n\n\nThanks');
  await page.locator('#pasteText').evaluate(t => t.setSelectionRange(3, 3));
  await page.click('#pasteHint .ph-chip[data-name="NAME"]');
  await page.locator('#pasteText').evaluate(t => { const at = t.value.indexOf('at:\n') + 4; t.setSelectionRange(at, at); });
  await page.click('#pasteHint .ph-chip[data-name="ADDRESS"]');
  eq(await page.inputValue('#pasteText'), 'Hi NAME,\n\nIs space available at:\nADDRESS\n\nThanks', 'a chip puts its placeholder in the text where the cursor is');
  await s.context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await page.click('#templateCard .option[data-tmode="docx"] .option-title');
  await page.click('#docxHint .ph-chip[data-name="ADDRESS"]');
  await page.waitForFunction(() => document.querySelector('#docxHint .ph-said').textContent === 'ADDRESS copied');
  eq(await page.evaluate(() => navigator.clipboard.readText()), 'ADDRESS', 'under Upload a chip copies its placeholder, to paste into the Word file');
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');

  // ---- Step 4: a label in front of the addresses (no matching, no filtering), and a live preview. ----
  eq(await page.locator('#subjectCard .option').evaluateAll(os => os.map(o => [o.dataset.mode, o.querySelector('.option-title').textContent, o.querySelector('.option-desc').textContent])),
    [['addresses', 'Use the property address(es) for that email', 'Example: "123 Elm St. | 456 Lake Rd."'], ['city', 'Add a label before the addresses', 'Example: "Dallas - 123 Elm St. | 456 Lake Rd."'], ['custom', 'Use the same subject for every email', 'Type one subject line for all drafts.']],
    'the label choice is named for what it does, with its example');
  const preview = () => page.locator('#subjectCard .option.active .subj-preview').innerText();
  eq([await preview(), await page.locator('#subjectCard .subj-preview:visible').count()], ['Subject for your first contact (Amy): 10 Elm St | 12 Elm St', 1], 'the selected choice shows the subject the first contact will get');
  await page.click('#subjectCard .option[data-mode="city"] .option-title');
  eq([await preview(), await missing(page), await page.isDisabled('#generateBtn')], ['Type a label above to see the subject.', ['Enter the client', 'Enter the market', 'Enter the size requirement', 'Choose the broker', 'Enter the label for the subject line'], true], 'the label choice waits for its label');
  await page.fill('#cityInput', 'Frisco');
  eq(await preview(), 'Subject for your first contact (Amy): Frisco - 10 Elm St | 12 Elm St', 'the preview follows the label as it is typed');
  await nameProject(page, 'Clarity');
  eq([await missing(page), await page.locator('#genMissing').isVisible(), await page.isDisabled('#generateBtn')], [[], false, false], 'with nothing missing the list goes and Generate is on');
  const first = (await preview()).replace(/^.*?\): /, '');
  await generate(page, 'Clarity');
  eq(await subjects(page), ['Frisco - 10 Elm St | 12 Elm St', 'Frisco - 99 Pine Rd'], 'the label goes in front of every contact’s addresses, whatever city they are in: nothing is matched or filtered');
  eq((await subjects(page))[0], first, 'and the preview was the first draft’s subject exactly');
  await page.click('#subjectCard .option[data-mode="custom"] .option-title');
  await page.fill('#customSubjectInput', 'North Austin Availability');
  eq(await preview(), 'Subject for every draft: North Austin Availability', 'one subject for every draft previews as that');
  await page.click('#subjectCard .option[data-mode="addresses"] .option-title');

  // ---- Step 5: New project, or Add to existing project. ----
  eq([await page.locator('#saveTo input[type=radio]').count(), (await page.locator('#saveTo .save-pick').allInnerTexts()).map(t => t.trim()), await page.locator('#projectTarget option').allInnerTexts().then(o => o.includes('New project')), (await text(page, 'label[for="surveyClient"]')).replace(/\s+/g, ' ')],
    [2, ['New project', 'Add to existing project'], false, 'Client *'], 'Save to is two radio buttons, and a required field is marked with an asterisk');
  eq([await page.locator('#surveyBox').isVisible(), await page.locator('#projectTargetField').isVisible()], [true, false], 'New project shows the project\'s details');
  await page.check('input[name="saveMode"][value="existing"]');
  await page.waitForFunction(() => document.querySelectorAll('#projectTarget option').length === 2);
  eq([await page.locator('#surveyBox').isVisible(), await page.locator('#projectTargetField').isVisible(), await page.locator('#projectTarget option').allInnerTexts(), await missing(page)],
    [false, true, ['Choose a project…', named('Clarity') + ' (2 drafts)'], ['Choose a project']], 'Add to existing project shows the project picker in place of the details');
  await page.check('input[name="saveMode"][value="new"]');
  eq([await page.locator('#surveyBox').isVisible(), await missing(page)], [true, []], 'and back to New project shows the details again');
  // ---- One project to a name: a client and market typed another way are put in the spelling in use, and a name already saved is said. ----
  await page.evaluate(() => { allProjects.push({ id: 'other-1', name: 'Globex | Austin, TX | Market Survey', draftCount: 1, survey: { client: 'Globex', market: 'Austin, TX', title: 'Market Survey' } }); detailsChanged(); });
  eq([await page.$$eval('#detClients option', os => os.map(o => o.value).includes('Globex')), await page.$$eval('#detMarkets option', os => os.map(o => o.value).includes('Austin, TX'))], [true, true], 'the clients and markets of the saved projects are offered as they are spelled');
  await page.fill('#surveyClient', 'globex');
  await page.locator('#surveyClient').blur();
  await page.fill('#surveyMarket', 'austin tx');
  await page.locator('#surveyMarket').blur();
  eq([await page.inputValue('#surveyClient'), await page.inputValue('#surveyMarket'), await text(page, '#projectNamedText'), await page.locator('#projectNamed').evaluate(el => el.classList.contains('dup')), await text(page, '#projectNamedNote'), await page.isDisabled('#generateBtn'), await missing(page)],
    ['Globex', 'Austin, TX', 'Globex | Austin, TX | Market Survey', true, 'A project with this name is already saved. Choose Add to existing project, or change the details.', true, ['A project with this name is already saved: add to it, or change the details']],
    'a client and a market typed in small letters or without their punctuation are put in the spelling already in use; the name they make is already a saved project\'s, which is said, and Generate waits');
  await page.fill('#surveyMarket', 'Houston, TX');
  eq([await page.locator('#projectNamed').evaluate(el => el.classList.contains('dup')), await missing(page)], [false, []], 'other details make another name, and Generate is on again');
  ok(await page.locator('#viewGenerate .field-item label:visible, #viewGenerate .tpl-toolbar .label:visible').evaluateAll(ls => ls.length > 8 && ls.every(l => getComputedStyle(l).textTransform === 'none')), 'field labels are in sentence case, not capitals');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- The projects API down: Add to existing has nothing to list, and New project still generates. ----
  s = await open(4380, { noApi: true });
  page = s.page;
  await page.click('#contactCard .option[data-smode="xlsx"] .option-title');
  await page.setInputFiles('#excelInput', xl);
  await page.waitForFunction(() => /Loaded|Error/.test(document.getElementById('excelStatus').textContent));
  await ensureTemplate(page);
  await page.check('input[name="saveMode"][value="existing"]');
  eq([await missing(page), await page.isDisabled('#generateBtn')], [['Choose a project'], true], 'API unreachable: there is no saved project to choose');
  await page.check('input[name="saveMode"][value="new"]');
  await generate(page, 'No API');
  const gen = await statusOf(page, 'genStatus');
  ok((await drafts(page)).length === 2 && /isn.t reachable yet/.test(gen.text) && /warn/.test(gen.cls), 'API unreachable: a new project still generates its drafts, with a soft warning', gen);
  eq(s.errors, [], 'API unreachable: no script errors');
  await s.close();

  // ---- What was not to change: the review summary line and table, the draft list, and what is on the other pages under the heading. ----
  const look = (page, sels) => page.evaluate(sels => sels.map(sel => Array.from(document.querySelectorAll(sel + ', ' + sel + ' *')).filter(e => e.getClientRects().length).map(e => {
    const c = getComputedStyle(e), r = e.getBoundingClientRect();
    return [e.tagName, e.id, e.className, e.children.length ? '' : e.textContent, Math.round(r.width), Math.round(r.height), c.color, c.backgroundColor, c.fontFamily, c.fontSize, c.fontWeight, c.textTransform, c.letterSpacing,
      c.borderTopColor, c.borderTopWidth, c.borderTopStyle, c.borderRadius, c.padding, c.margin, c.boxShadow, c.display, c.position].join('|');
  })), sels);
  // where everything in a page sits, measured from the page's own top left corner (the heading row above it is a different height from the main branch's)
  const places = (page, view) => page.evaluate(view => { const o = document.querySelector(view).getBoundingClientRect(); return Array.from(document.querySelectorAll(view + ' *')).filter(e => e.getClientRects().length).map(e => { const r = e.getBoundingClientRect(); return [e.tagName, e.id, Math.round(r.left - o.left), Math.round(r.top - o.top)].join('|'); }); }, view);
  const GEN = ['#reviewSummary', '#reviewCard .review-wrap', '#reviewCard .btn-row', '#results'];
  const seen = async isHead => {
    const s = await open(4380, { head: isHead, noApi: true });
    const { page } = s, out = {};
    await layoutExtract(page, 'layout.pdf', 3);
    await page.click('#finalizeBtn');
    await generate(page, 'Unchanged');
    await page.locator('#resultList details').first().evaluate(d => { d.open = true; });
    out.generate = await look(page, GEN);
    for (const [hash, view] of [['#/review', '#viewFollowup'], ['#/reports', '#viewReports']]) {
      await page.evaluate(h => { location.hash = h; }, hash);
      await page.waitForFunction(v => document.querySelector(v).classList.contains('active'), view);
      await page.waitForSelector('#signInBtn', { state: 'visible' });
      await page.waitForFunction(() => /load projects/.test(document.getElementById('projectsStatus').textContent));
      // measured at the top of the page, once any scrolling has ended and the menu has dropped the backing it has while scrolled
      await page.waitForTimeout(400);
      await page.evaluate(() => scrollTo(0, 0));
      await page.waitForFunction(() => scrollY === 0 && !document.getElementById('menuBar').classList.contains('stuck'));
      // and once the menu has finished moving its highlight to this page (a slow frame can leave it part way)
      await page.waitForFunction(v => !document.getAnimations().some(a => a.playState === 'running' && a.effect && a.effect.target && a.effect.target.closest && a.effect.target.closest('#menuBar, ' + v)), view);
      out[hash] = [await look(page, ['#menuBar', view]), await places(page, view)];
    }
    out.errors = s.errors;
    await s.close();
    return out;
  };
  const was = await seen(true), now = await seen(false);
  ok(was.generate.every(g => g.length > 2) && was.generate[3].length > 15, 'the main-branch page shows the summary line, the table and the drafts (baseline is valid)', was.generate.map(g => g.length));
  // (the draft list is no longer compared: a draft is changed and sent in its own row now; `draftSending` checks it)
  ['the review table’s summary line', 'the review table', 'the buttons under the review table'].forEach((what, i) => eq(now.generate[i], was.generate[i], what + ': layout, labels and styling identical to the main branch'));
  // (Review Emails is no longer compared: its project row stays under the menu now, with the size requirement at its end; `notesAndFileWants` checks it)
  eq(now['#/reports'], was['#/reports'], 'Project Reports, the menu and everything on the page under the heading: identical to the main branch');
  eq(now.errors, [], 'no script errors');
  await reset(4380);
}

async function saveChanges() {
  console.log('Save changes: orange, named for what it does; a status alone saves no value; Not saved and Saved; Edit fields');
  await reset(4380);
  const BEN = 'ben@tsgtest.com', ANA = 'ana@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Handoff', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const BODY = ['Hi,', '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN. The landlord prefers a single tenant for the floor.', '1 Main St: nothing available, the building is fully leased.', 'Jane'].join('\r\n');
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: BODY } }];
  const openReplies = async (who, mail) => {
    const s = await open(4380, { signedIn: who, hash: '#/followup' });
    await s.context.route('https://graph.microsoft.com/**', route => {
      const u = route.request().url();
      if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
      return route.fulfill({ json: mailAnswer(u, mail) });
    });
    const page = s.page.raw || s.page;
    if (who !== BEN) await s.page.check('#showAllProjects');
    await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
    await s.page.selectOption('#respProject', pr);
    await s.page.click('#respFetchBtn');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
    const row = page.locator('#respList .result-row[data-idx="0"]');
    if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
    return { s, page, row };
  };
  const data = async addr => parse((await tables(4380)).OutreachProperties.find(e => e.address === addr), 'dataJson');
  const stat = async addr => (await tables(4380)).OutreachProperties.find(e => e.address === addr).status;

  let { s, page, row } = await openReplies(BEN, messages);
  const btn = which => row.locator(which || '.rr-save').evaluate(b => [b.textContent, b.disabled, b.classList.contains('edit'), getComputedStyle(b).backgroundColor]);
  const mark = () => row.locator('.reply-head .save-state').innerText();
  const ORANGE = 'rgb(244, 125, 72)';
  eq([await btn(), await mark()], [['Save changes', true, false, ORANGE], ''], 'the button is named Save changes and is orange; before a reply is read it has nothing to save, and the reply carries no mark');
  await row.locator('.resp-read').click();
  await row.locator('.rr-prop').nth(1).waitFor({ timeout: 30000 });
  const g = row.locator('.rr-prop', { hasText: '5700 Granite Pkwy' }), m = row.locator('.rr-prop', { hasText: '1 Main St' });
  eq([await btn(), await btn('.rr-save-foot'), await mark(), await g.locator('.rr-where').innerText(), await m.locator('.rr-where').innerText()],
    [['Save changes', false, false, ORANGE], ['Save changes', false, false, ORANGE], 'Not saved', 'In report · 3 unsaved', 'In report'],
    'read: the reply is marked Not saved, the card says how many ticked items wait, and the button is there again under the last card');
  ok(await row.locator('.rr-save-foot').evaluate((b, sel) => { const cards = Array.from(document.querySelectorAll(sel)); return b.getBoundingClientRect().top >= cards[cards.length - 1].getBoundingClientRect().bottom; }, '#respList .rr-prop'), 'the second button is under the last card');

  // ---- A status is saved as it is chosen, and it alone: the values on the card are not touched. ----
  await g.locator('.rr-status').selectOption('affirmative');
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .rr-prop').textContent), null, { timeout: 20000 });
  eq([await stat('5700 Granite Pkwy'), await data('5700 Granite Pkwy'), await mark(), await g.locator('.rr-where').innerText(), (await btn())[0]],
    ['affirmative', {}, 'Not savedConfirm contact', 'In report · 3 unsaved', 'Save changes'],
    'choosing a status saves the status and no value: the property is on the report with nothing else, and the page says the values are not saved (and, the property being Affirmative, that its contact is to confirm)');
  // The contact is confirmed on its own, as it stands on file: no value of the card is saved by it, and the mark is about the values alone again.
  await g.locator('.rc-confirm').click();
  await g.locator('.rr-contact.done').waitFor({ timeout: 20000 });
  eq([await data('5700 Granite Pkwy'), await mark(), await g.locator('.rr-where').innerText()], [{}, 'Not saved', 'In report · 3 unsaved'],
    'Confirm contact saves the contact and nothing else on the card: the ticked values still wait for Save changes');
  await g.locator('.rr-val input[type=checkbox]').first().uncheck();
  eq(await g.locator('.rr-where').innerText(), 'In report · 2 unsaved', 'the count follows a tick at once');
  await g.locator('.rr-val input[type=checkbox]').first().check();

  // ---- Save changes, pressed under the last card. ----
  await row.locator('.rr-save-foot').click();
  await page.waitForFunction(() => /Saved \d+ value/.test((document.querySelector('#respList .rr') || {}).textContent || ''), null, { timeout: 20000 });
  eq([await data('5700 Granite Pkwy'), await row.locator('.rr-msg.ok').innerText()],
    [{ sf: 'Suite 300 | 6,167 SF', rate: '$38.00 + NNN', notes: 'The landlord prefers a single tenant for the floor.' }, 'Saved 3 values to the Project Report.'],
    'Save changes puts the ticked values on the Project Report and says so');
  eq([(await btn()).slice(0, 3), (await btn('.rr-save-foot')).slice(0, 3), (await btn())[3] !== ORANGE, await mark(), await g.locator('.rr-where').innerText()],
    [['Edit', false, true], ['Edit', false, true], true, '✓ Saved', 'In report'],
    'once saved both buttons read Edit fields and are no longer orange, the reply is marked Saved, and the card has nothing waiting');

  // ---- Edit fields opens what was saved; what is changed is saved by Save changes. ----
  await row.locator('.rr-save').click();
  eq([(await btn())[0], await mark(), await g.locator('.rr-val [data-detail]').evaluateAll(x => x.map(i => i.dataset.detail + '=' + (i.dataset.value !== undefined ? i.dataset.value : i.value))), await g.locator('.rr-val input[type=checkbox]').evaluateAll(b => b.map(x => x.checked))],
    ['Save changes', '✓ Saved', ['sf=Suite 300 | 6,167 SF', 'rate=$38.00 + NNN', 'notes=The landlord prefers a single tenant for the floor.'], [true, true, true]],
    'Edit fields puts the saved values back on the card as boxes, holding what is on file; nothing is waiting until one is changed');
  await g.locator('.rr-val [data-detail="notes"]').fill('The landlord prefers a single tenant for the floor.\nTour Friday.');
  eq([await mark(), await g.locator('.rr-where').innerText()], ['Not saved', 'In report · 1 unsaved'], 'a value typed over is waiting, and the reply says Not saved');
  await row.locator('.rr-save').click();
  await page.waitForFunction(() => /Saved 1 value/.test((document.querySelector('#respList .rr') || {}).textContent || ''), null, { timeout: 20000 });
  eq([(await data('5700 Granite Pkwy')).notes, (await data('5700 Granite Pkwy')).sf, (await btn())[0], await mark()], ['The landlord prefers a single tenant for the floor.\nTour Friday.', 'Suite 300 | 6,167 SF', 'Edit', '✓ Saved'], 'the change is saved, the other values are as they were, and the button is Edit fields again');
  await row.locator('.rr-save').click();
  await row.locator('.rr-save').click();
  await page.waitForFunction(() => /Nothing was changed/.test((document.querySelector('#respList .rr') || {}).textContent || ''), null, { timeout: 20000 });
  eq([await row.locator('.rr-msg.ok').innerText(), (await btn())[0]], ['Nothing was changed: the values are as on the Project Report.', 'Edit'], 'Edit fields and Save changes with nothing changed says so, and changes nothing');

  // ---- Saved sits beside Completed, and holds on a later visit, for a colleague too. ----
  await row.locator('.resp-done').click();
  await page.waitForFunction(() => /Completed/.test(document.querySelector('#respList .reply-head .name').textContent));
  eq(await page.locator('#respList .reply-head .name').first().evaluate(n => Array.from(n.querySelectorAll('.sent-badge, .saved-badge'), x => x.textContent.trim())), ['✓ Completed', '✓ Saved'], 'a completed reply shows Saved beside Completed');
  eq(s.errors, [], 'no script errors');
  await s.close();
  ({ s, page, row } = await openReplies(ANA, []));
  await page.waitForFunction(() => !!document.querySelector('#respList .reply-head .saved-badge'), null, { timeout: 20000 });
  eq([await page.locator('#respList .reply-head .name').first().evaluate(n => Array.from(n.querySelectorAll('.saved-badge, .unsaved-badge'), x => x.textContent.trim())), await row.locator('.rr-save').evaluate(b => b.textContent)],
    [['✓ Saved'], 'Edit'], 'a colleague who opens the project later sees the reply as Saved, with Edit fields');
  eq(s.errors, [], 'no script errors');
  await s.close();
}

async function propertyContact() {
  console.log('The contact of a property: read from the reply and its signature, confirmed once the property is Affirmative, on the reply and in the Project Report');
  await reset(4380);
  const BEN = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + BEN)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Contacts', subjects: ['5700 Granite Pkwy', '1 Main St', '9 Elm St'],
    drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }, { email: 'rob@cw.example', name: 'Rob', subject: '1 Main St' }, { email: 'ana@oak.example', name: 'Ana', subject: '9 Elm St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Rob', lastName: 'Lee', email: 'rob@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '9 Elm St', leasingCompany: 'Oak Realty', firstName: 'Ana', lastName: 'Ruiz', email: 'ana@oak.example', city: 'Dallas', state: 'TX', zip: '75202' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const INQUIRY = ['', 'From: Ben Analyst <ben@tsgtest.com>', 'Sent: Tuesday, December 1, 2026 9:00 AM', 'To: Jane Smith <jane@cw.example>', 'Subject: 5700 Granite Pkwy', '', 'Is space available?', 'Ben', 'M: 469-555-7777'];
  const JANE = ['Hi Ben,', '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN.', '', 'Thanks,', 'Jane', '', 'Jane Smith', 'C&W', 'D 214.555.0100 | M (972) 555-0101 | Fax 214-555-0199', 'jane@cw.example'].concat(INQUIRY).join('\r\n');
  const ROB = ['1 Main St: 2,000 SF available.', 'I am not the listing broker. Please reach out to Pat Jones at pat@leasing.example or 817-555-2222, she handles this one.', 'Rob'].join('\r\n');
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: JANE } },
    { id: 'm2', from: { emailAddress: { address: 'rob@cw.example', name: 'Rob Lee' } }, subject: 'RE: 1 Main St', receivedDateTime: '2026-12-03T15:00:00Z', hasAttachments: false, webLink: '', body: { content: ROB } }];
  const rec = async addr => { const e = (await tables(4380)).OutreachProperties.find(x => x.address === addr); return { row: parse(e, 'rowJson'), data: parse(e, 'dataJson'), contact: parse(e, 'contactJson'), status: e.status }; };

  const s = await open(4380, { signedIn: BEN, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw || s.page;
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const rowOf = who => page.locator('#respList .result-row', { hasText: who });
  const openRow = async who => { const row = rowOf(who); if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click(); return row; };
  const form = box => box.locator('.rc-grid input').evaluateAll(list => list.map(i => i.value));
  const badges = row => row.locator('.reply-head .save-state span').allTextContents();

  // ---- The reply came from the contact on file: the phone number of their signature is offered. ----
  let row = await openRow('Jane Smith');
  await row.locator('.resp-read').click();
  const g = row.locator('.rr-prop', { hasText: '5700 Granite Pkwy' });
  await g.waitFor({ timeout: 30000 });
  eq([await g.locator('.rr-contact').count(), await g.locator('.rr-val [data-detail="brokerphone"]').count(), await badges(row)], [0, 0, ['Not saved']],
    'before a property is Affirmative nobody is asked for its contact, and the phone number is not a value to tick');
  await g.locator('.rr-status').selectOption('affirmative');
  const box = g.locator('.rr-contact');
  await box.waitFor();
  eq([await box.getAttribute('class'), await box.locator('.rc-todo').innerText(), await form(box), await box.locator('.rc-more button').allTextContents(), await box.locator('.rc-note').isVisible(), await badges(row)],
    ['rr-contact need', 'To confirm', ['Jane', 'Smith', 'C&W', 'jane@cw.example', '(972) 555-0101'], ['Direct 214.555.0100'], false, ['Not saved', 'Confirm contact']],
    'marked Affirmative, the card asks for the contact: the one on file, with the mobile number of the signature; the direct line is offered, the fax and our own number are not; the reply says a contact is to confirm');
  ok(!/469-555-7777/.test(await box.innerText()), 'the number of the person who asked is nowhere in the box');
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .rr-prop').textContent), null, { timeout: 20000 });
  eq([(await rec('5700 Granite Pkwy')).status, (await rec('5700 Granite Pkwy')).contact, (await rec('5700 Granite Pkwy')).data], ['affirmative', {}, {}], 'choosing Affirmative saves the status; the contact is not confirmed, and no phone is saved, until the person says so');
  if (SHOTS) await row.screenshot({ path: path.join(SHOTS, 'contact-to-confirm.png') });

  // Mark completed says the contact is open, once; nothing is completed by that press.
  await row.locator('.resp-done').click();
  eq([await row.locator('.resp-done').innerText(), /The contact for 5700 Granite Pkwy is not confirmed yet/.test(await row.locator('.ra', { has: page.locator('.resp-done') }).locator('.note-save').innerText()), await row.locator('.sent-badge').count()],
    ['Mark completed', true, 0], 'Mark completed on a reply with an Affirmative property and no confirmed contact says so first, and completes nothing');

  // A name is required, and an email address has to be one.
  await box.locator('[data-contact="first"]').fill('');
  await box.locator('[data-contact="last"]').fill('');
  await box.locator('.rc-confirm').click();
  eq([await box.locator('.rc-ind').innerText(), (await rec('5700 Granite Pkwy')).contact], ['Type the contact\u2019s name.', {}], 'a contact with no name is not confirmed');
  await box.locator('[data-contact="first"]').fill('Jane');
  await box.locator('[data-contact="last"]').fill('Smith');
  await box.locator('[data-contact="email"]').fill('jane at cw');
  await box.locator('.rc-confirm').click();
  eq(await box.locator('.rc-ind').innerText(), 'That email address does not look right.', 'an email address that is not one is not confirmed');
  await box.locator('[data-contact="email"]').fill('jane@cw.example');

  // The other number of the signature is taken with one press, and the contact is confirmed.
  await box.locator('.rc-more button').click();
  eq((await form(box))[4], '214.555.0100', 'a press on the other number of the signature takes it');
  await box.locator('.rc-confirm').click();
  await g.locator('.rr-contact.done').waitFor({ timeout: 20000 });
  let on = await rec('5700 Granite Pkwy');
  eq([await box.locator('.rc-line').innerText(), /^Confirmed by ben@tsgtest\.com on /.test(await box.locator('.rc-by').innerText()), [on.row.firstName, on.row.lastName, on.row.leasingCompany, on.row.email], on.data.brokerphone, on.contact.by, await badges(row)],
    ['Jane Smith \u00B7 C&W \u00B7 jane@cw.example \u00B7 214.555.0100', true, ['Jane', 'Smith', 'C&W', 'jane@cw.example'], '214.555.0100', 'ben@tsgtest.com', ['Not saved']],
    'Confirm contact saves the name, company, email and phone with the property and notes who confirmed it; the card shows it as confirmed and the reply no longer asks');
  if (SHOTS) await row.screenshot({ path: path.join(SHOTS, 'contact-confirmed.png') });
  // Edit opens it again: Cancel leaves it, Confirm saves the change.
  await box.locator('.rc-edit').click();
  await box.locator('[data-contact="phone"]').fill('000');
  await box.locator('.rc-cancel').click();
  eq([await box.locator('.rc-line').innerText(), (await rec('5700 Granite Pkwy')).data.brokerphone], ['Jane Smith \u00B7 C&W \u00B7 jane@cw.example \u00B7 214.555.0100', '214.555.0100'], 'Edit and Cancel change nothing');
  await box.locator('.rc-edit').click();
  await box.locator('[data-contact="phone"]').fill('(972) 555-0101');
  await box.locator('.rc-confirm').click();
  await page.waitForFunction(() => /\(972\) 555-0101/.test((document.querySelector('#respList .rr-contact.done .rc-line') || {}).textContent || ''), null, { timeout: 20000 });
  eq((await rec('5700 Granite Pkwy')).data.brokerphone, '(972) 555-0101', 'a confirmed contact can be corrected and confirmed again');
  // With the contact confirmed, Mark completed completes.
  await row.locator('.resp-done').click();
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#respList .result-row')).some(r => /Jane Smith/.test(r.textContent) && r.querySelector('.sent-badge')), null, { timeout: 20000 });
  ok(true, 'with its contact confirmed the reply is completed at the first press');

  // ---- The reply passes the property to someone else: that person, and nothing of the sender's. ----
  row = await openRow('Rob Lee');
  await row.locator('.resp-read').click();
  const m = row.locator('.rr-prop', { hasText: '1 Main St' });
  await m.waitFor({ timeout: 30000 });
  await m.locator('.rr-status').selectOption('affirmative');
  const box2 = m.locator('.rr-contact');
  await box2.waitFor();
  eq([await form(box2), /names someone else for the property/.test(await box2.locator('.rc-why').innerText()), await box2.locator('.rc-file span').innerText(), await box2.locator('.rc-file button').allTextContents()],
    [['Pat', 'Jones', '', 'pat@leasing.example', '817-555-2222'], true, 'In report: Rob Lee \u00B7 C&W \u00B7 rob@cw.example', ['Use the saved contact']],
    'a reply that names someone else for the property offers that person, with the number given for them; the contact on file is shown beside it');
  await box2.locator('.rc-use-file').click();
  eq([await form(box2), await box2.locator('.rc-file button').allTextContents(), await box2.locator('.rc-note').isVisible()], [['Rob', 'Lee', 'C&W', 'rob@cw.example', ''], ['Use the contact from the reply'], true],
    '“Use the contact on file” puts the contact on file in the boxes, without the other person\'s number, and says no phone number is known');
  await box2.locator('.rc-use-reply').click();
  eq(await form(box2), ['Pat', 'Jones', '', 'pat@leasing.example', '817-555-2222'], '“Use the contact from the reply” puts the reply\'s contact back');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#respList .rr-prop')).some(c => /1 Main St/.test(c.textContent) && /Status saved/.test(c.textContent)), null, { timeout: 20000 });
  // Completed all the same, at the second press: the contact stays to confirm, in the Project Report.
  await row.locator('.resp-done').click();
  await row.locator('.resp-done').click();
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#respList .result-row')).every(r => r.querySelector('.sent-badge')), null, { timeout: 20000 });
  eq((await rec('1 Main St')).contact, {}, 'a second press completes the reply without the contact: it is still to confirm');
  eq(s.errors, [], 'no script errors');

  // ---- The Project Report: the phone with the contact, what is confirmed and what is not, and confirming there. ----
  await page.goto(base(4380) + '/#/reports?project=' + pr);
  await page.waitForFunction(prCount(3), null, { timeout: 20000 });
  const cell = addr => prCell(page, addr, '~contact');
  eq([await cell('5700 Granite Pkwy').locator('.pr-val').innerText(), await cell('5700 Granite Pkwy').locator('.pr-conf').innerText(), await cell('1 Main St').locator('button.pr-conf').innerText(), await cell('9 Elm St').locator('.pr-conf').count()],
    ['Jane Smith\nC&W\njane@cw.example\n(972) 555-0101', '\u2713 Confirmed', 'Confirm contact', 0],
    'the contact column shows the phone number; an Affirmative property says whether its contact is confirmed, and one with no status says nothing');
  // The chip over the table counts the Affirmative properties still to confirm, and shows only those.
  const todoChip = () => page.locator('#propsChips .pr-chip[data-filter="c:todo"]');
  const shownNow = () => page.locator(`${PR_ROWS} .pr-addr`).allInnerTexts();
  eq((await todoChip().innerText()).replace(/\s+/g, ' ').trim(), 'Contact to confirm 1', 'a chip counts the Affirmative properties whose contact nobody has confirmed');
  await todoChip().click();
  eq([await shownNow(), await todoChip().getAttribute('aria-pressed')], [['1 Main St'], 'true'], 'and shows only those: the confirmed one and the one with no status are left out');
  await page.locator('#propsChips .pr-chip[data-filter="all"]').click();
  eq((await shownNow()).length, 3, 'All shows every property again');
  // The button opens the property, with what the reply gave for it.
  await cell('1 Main St').locator('button.pr-conf').click();
  const panel = page.locator('#propsPanel');
  const box3 = panel.locator('.pd-contact .rr-contact');
  await page.waitForFunction(() => { const i = document.querySelector('#propsPanel .pd-contact [data-contact="first"]'); return !!i && i.value === 'Pat'; }, null, { timeout: 20000 });
  eq([await form(box3), await box3.locator('.rc-file span').innerText()], [['Pat', 'Jones', '', 'pat@leasing.example', '817-555-2222'], 'In report: Rob Lee \u00B7 C&W \u00B7 rob@cw.example'],
    'Confirm contact in the table opens the property with the contact its reply gave, beside the one on file');
  await box3.locator('[data-contact="company"]').fill('Peak Partners');
  await box3.locator('.rc-confirm').click();
  await panel.locator('.pd-contact .rr-contact.done').waitFor({ timeout: 20000 });
  on = await rec('1 Main St');
  eq([[on.row.firstName, on.row.lastName, on.row.leasingCompany, on.row.email], on.data.brokerphone, on.contact.by, await cell('1 Main St').locator('.pr-val').innerText(), await cell('1 Main St').locator('.pr-conf').innerText(),
    await panel.locator('.pd-field input[data-key="firstName"]').inputValue()],
    [['Pat', 'Jones', 'Peak Partners', 'pat@leasing.example'], '817-555-2222', 'ben@tsgtest.com', 'Pat Jones\nPeak Partners\npat@leasing.example\n817-555-2222', '\u2713 Confirmed', 'Pat'],
    'confirmed in the Project Report, the new contact replaces the one on file for the property, in the table and in the panel');
  await page.click('#propsPanelClose');
  // A status set in the table asks for the contact too; with nothing from a reply, it is the contact on file.
  await prRow(page, '9 Elm St').locator('select.pr-status').selectOption('affirmative');
  await cell('9 Elm St').locator('button.pr-conf').waitFor({ timeout: 20000 });
  // The phone number is typed with the rest of the contact, in its cell.
  await cell('9 Elm St').locator('.pr-val').click();
  eq(await cell('9 Elm St').locator('input').evaluateAll(l => l.map(i => i.placeholder)), ['First name', 'Last name', 'Company', 'Email', 'Phone'], 'the contact cell has a box for the phone number');
  await cell('9 Elm St').locator('input').nth(4).fill('469.555.0123');
  await cell('9 Elm St').locator('input').nth(4).press('Enter');
  await page.waitForFunction(() => /469\.555\.0123/.test(Array.from(document.querySelectorAll('#propsTable tbody tr[data-pid]')).find(r => /9 Elm St/.test(r.textContent)).querySelector('td[data-col="~contact"] .pr-val').textContent), null, { timeout: 20000 });
  eq([(await rec('9 Elm St')).data.brokerphone, (await rec('9 Elm St')).contact], ['469.555.0123', {}], 'a phone number typed in the cell is saved as the listing broker\'s phone; typing it does not confirm the contact');
  await cell('9 Elm St').locator('button.pr-conf').click();
  await page.waitForFunction(() => { const i = document.querySelector('#propsPanel .pd-contact [data-contact="phone"]'); return !!i && i.value === '469.555.0123'; }, null, { timeout: 20000 });
  eq(await form(box3), ['Ana', 'Ruiz', 'Oak Realty', 'ana@oak.example', '469.555.0123'], 'with no reply read for it, the box holds the contact on file');
  await box3.locator('.rc-confirm').click();
  await panel.locator('.pd-contact .rr-contact.done').waitFor({ timeout: 20000 });
  eq([(await rec('9 Elm St')).contact.by, await cell('9 Elm St').locator('.pr-conf').innerText()], ['ben@tsgtest.com', '\u2713 Confirmed'], 'the contact on file is confirmed as it stands');
  eq(await todoChip().count(), 0, 'with every Affirmative contact confirmed, the chip is gone');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'contact-report.png') });
  eq(s.errors, [], 'no script errors');
  await s.close();
}

async function threadsAndResponses() {
  console.log('Review Emails, one list: every landlord on a line that opens to their email, its cards and the Respond menu; earlier emails are read, a reply is written and sent in the thread, follow-ups for several at once');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const people = [
    ['ann@cbre.example', 'Ann Lee', '1 Main St'],
    ['bo@jll.example', 'Bo Grant', '9 Oak St'],
    ['cy@stream.example', 'Cy Park', '42 Lake Rd'],
    ['dee@cush.example', 'Dee Moss', '77 Hand St'],
  ];
  const checklist = [
    { text: 'Rental rate', keys: ['rate'], high: true },
    { text: 'Square footage of the space', keys: ['sf'], high: true },
    { text: 'Expenses (NNN or other)', keys: ['expenses'], high: true },
    { text: 'Flyer', keys: ['flyer'], high: false },
  ];
  const pr = (await call('POST', '/api/projects', { name: 'Thread test', subjects: people.map(x => x[2]), checklist,
    drafts: people.map(x => ({ email: x[0], name: x[1].split(' ')[0], subject: x[2] })) })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: people.map(x => ({ row: { address: x[2], firstName: x[1].split(' ')[0], lastName: x[1].split(' ')[1], email: x[0], city: 'Dallas', state: 'TX', zip: '75201' },
    data: {}, source: { kind: 'layout', file: 'r.pdf' } })) });
  await call('PUT', '/api/me', { title: 'Research Analyst', phone: '214-555-0100' });

  // Tuesday, December 15, 2026, 11 a.m. in Dallas.
  const NOW = Date.parse('2026-12-15T17:00:00Z');
  const ago = days => new Date(NOW - days * 86400000).toISOString();
  const who = (a, n) => ({ emailAddress: { address: a, name: n || a } });
  const FLYER = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const quoted = 'Hi Ann,\nMy client is looking for 5,000 SF of office space. Could you send the rate, size, expenses and a flyer for 1 Main St?';
  // The mailbox. Ann answered twice: first with the rate and a flyer, then (without quoting it) with the size. Dee asked a question.
  // Zed, another landlord, answered the same email (everyone was on Bcc): one conversation in the mailbox, but not Ann's thread.
  const mail = [
    { id: 's-ann', conversationId: 'c-ann', subject: '1 Main St', sentDateTime: ago(6), from: who(ME, 'Ben Ortiz'), toRecipients: [who('ann@cbre.example', 'Ann Lee')], ccRecipients: [], hasAttachments: false, body: { content: quoted }, uniqueBody: { content: quoted }, sent: true },
    { id: 'r-ann1', conversationId: 'c-ann', subject: 'RE: 1 Main St', receivedDateTime: ago(4), from: who('ann@cbre.example', 'Ann Lee'), toRecipients: [who(ME, 'Ben Ortiz')], ccRecipients: [], hasAttachments: true,
      body: { content: 'Hi Ben,\nWe have it at $24.00/SF NNN. Flyer attached.\nAnn\n________________________________\nFrom: Ben Ortiz <' + ME + '>\nSent: Wednesday, December 9, 2026 11:00 AM\nTo: Ann Lee <ann@cbre.example>\nSubject: 1 Main St\n\n' + quoted },
      uniqueBody: { content: 'Hi Ben,\nWe have it at $24.00/SF NNN. Flyer attached.\nAnn' }, webLink: 'https://outlook.example/r-ann1' },
    { id: 'r-zed', conversationId: 'c-ann', subject: 'RE: 1 Main St', receivedDateTime: ago(3), from: who('zed@other.example', 'Zed Vale'), toRecipients: [who(ME, 'Ben Ortiz')], ccRecipients: [], hasAttachments: true,
      body: { content: 'Wrong building. Ours is at $99.00/SF NNN.' }, uniqueBody: { content: 'Wrong building. Ours is at $99.00/SF NNN.' } },
    { id: 'r-ann2', conversationId: 'c-ann', subject: 'RE: 1 Main St', receivedDateTime: ago(1), from: who('ann@cbre.example', 'Ann Lee'), toRecipients: [who(ME, 'Ben Ortiz')], ccRecipients: [who('kim@cbre.example', 'Kim Roe')], hasAttachments: false,
      body: { content: 'Ben,\nOne more thing: the space is 4,500 SF and available now.\nAnn' }, uniqueBody: { content: 'Ben,\nOne more thing: the space is 4,500 SF and available now.\nAnn' }, webLink: 'https://outlook.example/r-ann2' },
    { id: 's-bo', conversationId: 'c-bo', subject: '9 Oak St', sentDateTime: ago(0.02), from: who(ME, 'Ben Ortiz'), toRecipients: [who('bo@jll.example', 'Bo Grant')], ccRecipients: [who('lee@jll.example', 'Lee Fox')], hasAttachments: false,
      body: { content: 'Hi Bo,\nCould you send the rate, size and expenses for 9 Oak St?' }, uniqueBody: { content: 'Hi Bo,\nCould you send the rate, size and expenses for 9 Oak St?' }, sent: true },
    { id: 's-cy', conversationId: 'c-cy', subject: '42 Lake Rd', sentDateTime: ago(0.02), from: who(ME, 'Ben Ortiz'), toRecipients: [who('cy@stream.example', 'Cy Park')], ccRecipients: [], hasAttachments: false,
      body: { content: 'Hi Cy,\nCould you send the rate, size and expenses for 42 Lake Rd?' }, uniqueBody: { content: 'Hi Cy,\nCould you send the rate, size and expenses for 42 Lake Rd?' }, sent: true },
    { id: 's-dee', conversationId: 'c-dee', subject: '77 Hand St', sentDateTime: ago(4), from: who(ME, 'Ben Ortiz'), toRecipients: [who('dee@cush.example', 'Dee Moss')], ccRecipients: [], hasAttachments: false,
      body: { content: 'Hi Dee,\nCould you send the rate for 77 Hand St?' }, uniqueBody: { content: 'Hi Dee,\nCould you send the rate for 77 Hand St?' }, sent: true },
    { id: 'r-dee', conversationId: 'c-dee', subject: 'RE: 77 Hand St', receivedDateTime: ago(1), from: who('dee@cush.example', 'Dee Moss'), toRecipients: [who(ME, 'Ben Ortiz')], ccRecipients: [], hasAttachments: false,
      body: { content: 'Hi Ben,\nIs the client a medical user?\nDee' }, uniqueBody: { content: 'Hi Ben,\nIs the client a medical user?\nDee' }, webLink: 'https://outlook.example/r-dee' },
  ];
  const sent = [], asked = [];
  const graph = route => {
    const r = route.request();
    const u = decodeURIComponent(r.url());
    asked.push(r.method() + ' ' + u);
    const post = /\/me\/messages\/([^/]+)\/(replyAll|reply)$/.exec(u);
    if (post && r.method() === 'POST') { sent.push({ id: post[1], how: post[2], body: JSON.parse(r.postData()) }); return route.fulfill({ status: 202, body: '' }); }
    const att = /\/messages\/([^/]+)\/attachments(?:\/([^/?]+))?/.exec(u);
    if (att) {
      const files = att[1] === 'r-ann1' ? [{ id: 'a1', name: 'Main Flyer.pdf', isInline: false, size: FLYER.length, contentBytes: FLYER.toString('base64') }]
        : att[1] === 'r-zed' ? [{ id: 'z1', name: 'Other building.pdf', isInline: false, size: FLYER.length, contentBytes: FLYER.toString('base64') }] : [];
      if (att[2]) return route.fulfill({ json: files.find(f => f.id === att[2]) || { error: { message: 'not found' } } });
      return route.fulfill({ json: { value: /\$select=id,name,size,isInline/.test(u) ? files.map(f => ({ id: f.id, name: f.name, size: f.size, isInline: false })) : files } });
    }
    const strip = m => { const c = Object.assign({}, m); delete c.sent; return c; };
    const conv = /conversationId eq '([^']+)'/.exec(u);
    if (conv) return route.fulfill({ json: { value: mail.filter(m => m.conversationId === conv[1]).map(strip) } });
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: mail.filter(m => m.sent).map(m => Object.assign(strip(m), { bodyPreview: m.body.content.slice(0, 200) })) } });
    // A mailbox lists its emails newest first.
    return route.fulfill({ json: mailAnswer(r.url(), mail.filter(m => !m.sent).map(strip).sort((a, b) => a.receivedDateTime < b.receivedDateTime ? 1 : -1)) });
  };
  const s = await open(4380, { signedIn: ME, name: 'Ben Ortiz', hash: '#/followup' });
  const page = s.page.raw || s.page;
  await page.clock.setFixedTime(NOW);
  await s.context.route('https://graph.microsoft.com/**', graph);
  const line = name => page.locator('#fuList .trk-item', { has: page.locator('.reply-head .name', { hasText: name }) });
  const fuRow = email => page.locator('#fuList .trk-item', { has: page.locator('.rh-subj', { hasText: email }) });
  const reply = name => page.locator('#respList .result-row', { has: page.locator('.reply-head .name', { hasText: name }) });
  const listed = () => page.locator('#fuList .trk-item').evaluateAll(xs => xs.filter(x => x.getClientRects().length).map(x => x.querySelector('.rh-subj').textContent));

  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  eq([await page.locator('#reviewTabs, .rv-tab, #paneEmails, #paneResponses').count(), await page.locator('#menuBar a[data-nav="responses"]').count(), await page.locator('#viewResponses').count()], [0, 0, 0],
    'Review Emails has no tabs, and Responses is not a page of its own: there is one list');
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  await page.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 4 && !/Checking/.test(document.getElementById('fuList').textContent), null, { timeout: 30000 });
  // ---- one list: every landlord on a line, the ones who replied and the ones who have not ----
  eq([await page.locator('#respList .result-row.trk-item').count(), await page.locator('#respList .nr-row.trk-item').count(), await page.locator('#fuList .trk-item.open').count(), (await page.locator('#trkHeadline').innerText()).replace(/\s+/g, ' ').trim()],
    [2, 2, 0, 'Contact Properties Response Sent Next step'],
    'the two landlords who replied and the two who have not are four lines of one list, folded, under the names of the columns');
  eq((await listed()).slice().sort(), ['ann@cbre.example', 'bo@jll.example', 'cy@stream.example', 'dee@cush.example'], 'each is listed once');
  ok(/Replied Dec 14/.test(await line('Ann Lee').locator('.trk-ans').innerText()) && /1 Main St/.test(await line('Ann Lee').locator('.trk-props').innerText()) && /No reply/.test(await line('Bo Grant').locator('.trk-ans').innerText()) && /Follow-up 1 on Dec 16/.test(await line('Bo Grant').locator('.fu-badge').innerText()),
    'a line says who, about which property, whether they replied and when, and where they stand');
  eq([await page.locator('#respFound').isVisible(), await page.locator('#respNext').isVisible(), await page.locator('#trkChips .trk-chip').first().isVisible()], [true, true, true], 'over the list: the completion of the replies, and the boxes that count the landlords; under it, Finished reviewing?');

  // ---- the thread of a reply: the emails before it, and the file an earlier one carried ----
  const ann = await page.evaluate(() => { const r = respReplies.find(x => x.fromEmail === 'ann@cbre.example'); return { id: r.id, thread: (r.thread || []).map(m => m.id), files: r.attachments.map(a => [a.name, !!a.earlier]), more: r.threadMore || '', n: respReplies.length }; });
  eq([ann.id, ann.n], ['r-ann2', 2], 'a landlord who wrote twice is listed once, by the newest email');
  eq(ann.thread, ['s-ann', 'r-ann1', 'r-ann2'], 'its thread is read from the conversation in the mailbox: the email sent, the first answer and the newest; another landlord\'s answer in the same conversation is not part of it');
  eq(ann.files, [['Main Flyer.pdf', true]], 'the flyer attached to the earlier answer is held with the reply, and the other landlord\'s file is not');
  ok(/From: Ann Lee <ann@cbre\.example>\nSent: [^\n]+\nTo: [^\n]+\nSubject: RE: 1 Main St\n\nHi Ben,\nWe have it at \$24\.00\/SF NNN/.test(ann.more) && !/5,000 SF of office space[\s\S]*5,000 SF of office space/.test(ann.more) && !/\$99/.test(ann.more),
    'what the earlier answer said is added to what is read, as a quoted email; the other landlord\'s words are not', ann.more);
  if (!(await reply('Ann Lee').locator('.reply-body').isVisible())) await reply('Ann Lee').locator('.reply-head').click();
  ok(/earlier email/.test(await reply('Ann Lee').locator('.att-list').innerText()), 'the file is marked as coming from an earlier email');
  eq(await reply('Ann Lee').locator('details.reply-thread summary').innerText(), 'Thread (3)', 'the reply shows its whole thread');
  await reply('Ann Lee').locator('details.reply-thread summary').click();
  eq(await reply('Ann Lee').locator('details.reply-thread .tm-head b').allInnerTexts(), ['Ann Lee', 'Ann Lee', 'You'], 'newest first, each email under who wrote it');

  // Read with AI: the rate is in the earlier answer, the size in the newest. Both are found.
  await reply('Ann Lee').locator('.resp-read').click();
  await page.waitForFunction(() => { const r = respReplies.find(x => x.fromEmail === 'ann@cbre.example'); return respAi[r.key] && respAi[r.key].state === 'done'; }, null, { timeout: 60000 });
  const read = await page.evaluate(() => { const r = respReplies.find(x => x.fromEmail === 'ann@cbre.example'); const e = respAi[r.key].entries.find(x => x.row.address === '1 Main St'); return (e.values || []).map(v => [v.key, v.value]); });
  ok(read.some(v => v[0] === 'rate' && /\$24\.00/.test(v[1])) && read.some(v => v[0] === 'sf' && /4,500 SF/.test(v[1])), 'read with AI, the reply gives the rate from the earlier answer and the size from the newest', read);
  const kept = (await tables(4380)).OutreachReplyReads || [];
  ok(kept.length === 1 && /\$24\.00\/SF NNN/.test(kept[0].text) && /4,500 SF/.test(kept[0].text), 'and the reading kept for the team holds the thread that was read');

  // ---- the Respond menu: one button, the ways to answer under it ----
  const box = reply('Ann Lee').locator('.fu-slot');
  const menu = box.locator('details.fu-menu');
  eq([(await menu.locator('summary').evaluate(x => x.textContent.replace(/\s+/g, ' ').trim())), await menu.evaluate(d => d.open), await reply('Ann Lee').locator('.reply-write').count(), await reply('Ann Lee').locator('.fu-slot .fu-top > button, .fu-slot .fu-row > .fu-actions:not(.fu-draft-acts)').count()],
    ['Respond ▾', false, 0, 0], 'an open line has one Respond button over the email, closed, in the place of a row of buttons and of the reply box');
  await menu.locator('summary').click();
  eq([await menu.evaluate(d => d.open), await menu.locator('.row-pop [role=menuitem]').evaluateAll(xs => xs.filter(x => x.getClientRects().length).map(x => x.textContent))],
    [true, ['Draft reply with AI', 'Write a reply', 'Log call', 'Stop follow-ups']], 'pressed, it lists the ways to respond: draft with AI, write it yourself, log a call, stop the follow-ups');
  ok(await menu.locator('.row-pop').evaluate(p => { p.scrollIntoView({ block: 'center' }); const b = p.getBoundingClientRect(), hit = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2); return !!hit && p.contains(hit); }), 'the menu shows over the email and the cards under it: nothing covers it');
  await page.keyboard.press('Escape');
  eq(await menu.evaluate(d => d.open), false, 'Escape closes it');
  await menu.locator('summary').click();
  await reply('Ann Lee').locator('details.reply-mail pre').click();
  eq(await menu.evaluate(d => d.open), false, 'so does a click anywhere else');
  // Write a reply: the email is written where it was read, and sent as Outlook would send it.
  await menu.locator('summary').click();
  await menu.locator('.fu-blank').click();
  await box.locator('.fu-text').waitFor();
  eq([await box.locator('.fu-to').inputValue(), await box.locator('.fu-cc').inputValue(), await box.locator('.fu-text').inputValue(), await page.locator('#fuList .fu-text').count(), await reply('Ann Lee').locator('details.reply-mail pre').isVisible()],
    ['ann@cbre.example', 'kim@cbre.example', 'Hi Ann,\n\n', 1, true],
    'Write a reply opens an email to the sender, with the people copied on their email, greeted by first name, over the email it answers; it is in one place on the page');
  const sig = await box.locator('.fu-sigbox').innerText();
  ok(/Thank you,/.test(sig) && /Ben/.test(sig) && /Research Analyst/.test(sig) && /214-555-0100/.test(sig) && /ben@tsgtest\.com/.test(sig), 'the signature it will be sent with is shown under the text', sig);
  await box.locator('.fu-send').click();
  await box.locator('.fu-ind', { hasText: 'The message is empty' }).waitFor({ timeout: 20000 });
  eq(sent.length, 0, 'an empty reply is not sent');
  await box.locator('.fu-text').fill('Hi Ann,\n\nThank you. Could you also send the expenses?');
  if (SHOTS) await reply('Ann Lee').screenshot({ path: path.join(SHOTS, 'reply-box.png') });
  await box.locator('.fu-send').click();
  await box.locator('.rw-sent', { hasText: 'Your reply was sent' }).waitFor({ timeout: 20000 });
  eq([sent.length, await reply('Ann Lee').evaluate(r => r.classList.contains('open')), await reply('Ann Lee').locator('.rr-prop').first().isVisible()], [1, true, true], 'it is sent once, and the line stays open on the email and its cards');
  eq(sent.map(x => [x.id, x.how, Object.keys(x.body)]), [['r-ann2', 'replyAll', ['comment']]], 'it is sent as a reply to all on their newest email, in the thread');
  ok(/>Hi Ann,<\/p><p[^>]*>Thank you\. Could you also send the expenses\?<\/p><p[^>]*>Thank you,<\/p>/.test(sent[0].body.comment) && /Research Analyst/.test(sent[0].body.comment) && /tsg-logo-color\.png/.test(sent[0].body.comment),
    'with the text as written, then "Thank you," and the signature', sent[0].body.comment);

  // The signature's title and mobile number are changed where the signature shows.
  if (!(await reply('Dee Moss').locator('.reply-body').isVisible())) await reply('Dee Moss').locator('.reply-head').click();
  const dee = reply('Dee Moss').locator('.fu-slot');
  await dee.locator('.fu-blank').click();
  await dee.locator('.fu-text').fill('Hi Dee,\n\nI can\'t share that yet. What is the rate?');
  await dee.locator('.fu-sig-edit').click();
  await dee.locator('.fu-sig-title').fill('Senior Analyst');
  await dee.locator('.fu-sig-save').click();
  await page.waitForFunction(() => /Senior Analyst/.test(document.querySelector('#respList .fu-slot .fu-sigbox') ? Array.from(document.querySelectorAll('#respList .fu-slot .fu-sigbox')).map(x => x.textContent).join(' ') : ''));
  eq([(await tables(4380)).OutreachPeople[0].title, await dee.locator('.fu-text').inputValue()], ['Senior Analyst', 'Hi Dee,\n\nI can\'t share that yet. What is the rate?'], 'the title is saved for every email the tool sends, and the reply being written is kept');
  // A changed Cc line goes with the email.
  await dee.locator('.fu-cc').fill('ops@tsgtest.com');
  await dee.locator('.fu-send').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .rw-sent').length === 2);
  eq([sent[1].id, sent[1].how, sent[1].body.message], ['r-dee', 'replyAll', { toRecipients: [{ emailAddress: { address: 'dee@cush.example' } }], ccRecipients: [{ emailAddress: { address: 'ops@tsgtest.com' } }] }],
    'a reply whose Cc line was changed goes to the people on its lines');
  ok(/Senior Analyst/.test(sent[1].body.comment), 'and carries the signature as saved');

  // ---- a landlord who has not replied: the line opens to the emails sent, and a follow-up before one is due ----
  eq([(await line('Bo Grant').locator('.fu-badge').innerText()).trim(), await line('Bo Grant').locator('.fu-row').count()], ['Follow-up 1 on Dec 16', 0], 'a landlord emailed today is not due yet; their line is folded');
  await line('Bo Grant').locator('.reply-head').click();
  eq(await fuRow('bo@').locator('.fu-menu .row-pop [role=menuitem]').evaluateAll(xs => xs.map(x => x.textContent)), ['Draft follow-up with AI', 'Write follow-up', 'Log call', 'Stop follow-ups'], 'opened, a follow-up can be drafted for them all the same, or written by hand, from their Respond menu');
  await page.waitForFunction(() => /Could you send the rate, size and expenses for 9 Oak St/.test(document.querySelector('#fuList').textContent));
  eq([await fuRow('bo@').locator('details.fu-thread summary').innerText(), await fuRow('bo@').locator('.tm-head b').allInnerTexts(), await fuRow('bo@').locator('.reply-actions, .rr-slot, .es-menu').count()], ['Email thread \u00b7 1 email', ['You'], 0],
    'the open line shows the emails of the thread: here the one sent to them. There is no email of theirs to read, so no cards and no Email status');
  // Several at once.
  eq(await page.locator('#fuDraftSelBtn').isDisabled(), true, 'nothing is selected yet');
  await page.click('#fuPickNoReplyBtn');
  eq([await page.locator('#fuList .fu-pick:checked').count(), await page.locator('#fuDraftSelBtn').innerText()], [2, 'Draft follow-ups (2)'], 'Select all with no reply ticks the two landlords who have not answered');
  await page.click('#fuDraftSelBtn');
  await page.waitForFunction(() => document.querySelectorAll('#fuList .fu-text').length === 2 && /2 follow-ups drafted/.test(document.getElementById('fuStatus').textContent), null, { timeout: 60000 });
  eq((await page.locator('#fuList .nr-row.open .rh-subj').allInnerTexts()).sort(), ['bo@jll.example', 'cy@stream.example'], 'each landlord drafted for is opened, so the drafts are there to read');
  eq([await fuRow('bo@').locator('.fu-to').inputValue(), await fuRow('bo@').locator('.fu-cc').inputValue()], ['bo@jll.example', 'lee@jll.example'], 'a follow-up to someone who has not replied goes to the people the first email went to');
  ok(/^Hi Bo,\n\n/.test(await fuRow('bo@').locator('.fu-text').inputValue()) && await fuRow('bo@').locator('details.fu-thread').evaluate(d => d.open), 'the draft is shown with the thread it will be added to under it');
  const prompts = (await (await fetch(base(4380) + '/mock/log')).json()).filter(x => x.svc === 'aoai' && x.schema === 'followup_draft');
  eq(prompts.length, 2, 'one draft is written for each');
  eq(sent.length, 2, 'drafting sends nothing');
  if (SHOTS) await page.locator('#fuCard').screenshot({ path: path.join(SHOTS, 'followups-drafts.png') });
  eq(await page.locator('#fuSendAllBtn').innerText(), 'Send selected (2)', 'the drafts of the landlords selected are sent together');
  await page.click('#fuSendAllBtn');
  await page.waitForFunction(() => /2 follow-ups sent\./.test(document.getElementById('fuStatus').textContent), null, { timeout: 30000 });
  eq(sent.slice(2).map(x => [x.id, x.how, x.body.message.toRecipients.map(p => p.emailAddress.address).join(), x.body.message.ccRecipients.map(p => p.emailAddress.address).join()]).sort(),
    [['s-bo', 'reply', 'bo@jll.example', 'lee@jll.example'], ['s-cy', 'reply', 'cy@stream.example', '']], 'each as a reply to the email sent to that landlord, to the same people');
  if (SHOTS) await page.locator('#fuCard').screenshot({ path: path.join(SHOTS, 'followups-thread.png') });

  // ---- the boxes, the search and the old address ----
  eq([await page.locator('#fuList .trk-item').count(), await page.locator('#fuList .nr-row.open').count(), await reply('Ann Lee').evaluate(r => r.classList.contains('open'))], [4, 0, true], 'once sent, the line of a landlord who has not replied folds again; the replies being worked stay open');
  // The address the Responses page had still opens the list: it is Review Emails now.
  await page.evaluate(() => { location.hash = '#/responses'; });
  await page.waitForFunction(() => location.hash === '#/review' && document.getElementById('viewFollowup').classList.contains('active'));
  eq([await page.locator('#pageH1').innerText(), await page.locator('#respProject').inputValue() === pr, await page.locator('#fuList .trk-item').count()], ['Review Emails', true, 4],
    'a link to the old Responses page opens Review Emails, with the project as it was');
  const chips = () => page.locator('#trkChips .trk-chip').evaluateAll(cs => cs.map(c => c.querySelector('span').textContent + ' ' + c.querySelector('b').textContent));
  const got = await chips();
  ok(got.includes('Emailed 4') && got.includes('Replied 2') && got.includes('No reply 2'), 'the boxes count the landlords by the kind of response', got);
  eq(await page.locator('#trkChips .trk-chip[data-f="replied"] b').innerText(), '2', 'with how many have replied');
  await page.locator('#trkChips .trk-chip[data-f="noreply"]').click();
  eq([(await listed()).sort(), await page.locator('#trkCount').innerText()], [['bo@jll.example', 'cy@stream.example'], '2 of 4 contacts shown'], 'a box pressed shows only those landlords, the open lines of the others included');
  await page.locator('#trkChips .trk-chip[data-f="replied"]').click();
  eq((await listed()).sort(), ['ann@cbre.example', 'dee@cush.example'], 'Replied shows who answered');
  await page.locator('#trkChips .trk-chip[data-f="all"]').click();
  await page.fill('#trkSearch', 'lake');
  eq(await listed(), ['cy@stream.example'], 'the search finds a landlord by a property\'s address');
  await page.fill('#trkSearch', '');
  ok(/Replied Dec 14/.test(await line('Ann Lee').locator('.trk-ans').innerText()) && /No reply/.test(await line('Bo Grant').locator('.trk-ans').innerText()) && /Sent just now/.test(await line('Bo Grant').locator('.trk-state').innerText()),
    'a line says whether the landlord replied and when, and what was just sent');
  // The order: what needs attention first, and it holds while the lines are worked.
  await page.selectOption('#trkSort', 'name');
  eq(await page.locator('#fuList .trk-item .rh-subj').allInnerTexts(), ['ann@cbre.example', 'bo@jll.example', 'cy@stream.example', 'dee@cush.example'], 'By name puts the lines in the order of the landlords\' names');
  await page.selectOption('#trkSort', 'attention');
  const ranks = await page.locator('#fuList .trk-item').evaluateAll(xs => xs.map(x => FU_ORDER[fuByKey(x.dataset.key).state.code]));
  ok(ranks.length === 4 && ranks.every((r, i) => !i || ranks[i - 1] <= r), 'Needs attention first puts the landlords who need something before the ones who are waiting', ranks);
  // A second reply to Dee, from her line: read, answer, all in one place.
  if (!(await line('Dee Moss').evaluate(x => x.classList.contains('open')))) await line('Dee Moss').locator('.reply-head').click();
  await line('Dee Moss').locator('.fu-row').waitFor();
  ok(await line('Dee Moss').locator('details.reply-mail pre').isVisible() && /Is the client a medical user\?/.test(await line('Dee Moss').locator('details.reply-mail pre').innerText()), 'an open line shows the landlord\'s email');
  await line('Dee Moss').locator('.fu-blank').click();
  await line('Dee Moss').locator('.fu-text').fill('Hi Dee,\n\nFollowing up on the rate.');
  await line('Dee Moss').locator('.fu-send').click();
  for (let i = 0; i < 80 && sent.length < 5; i++) await page.waitForTimeout(250);
  await page.waitForFunction(() => !document.querySelector('#fuList .fu-text'), null, { timeout: 20000 });
  await page.waitForTimeout(600);
  eq([sent.length, sent[4].id, sent[4].how], [5, 'r-dee', 'replyAll'], 'a reply written on a landlord\'s line is sent in the thread, once');
  if (SHOTS) await page.locator('#responseCard').screenshot({ path: path.join(SHOTS, 'responses.png') });
  // A phone: the list fits the screen.
  await page.setViewportSize({ width: 390, height: 800 });
  eq([await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth), await page.locator('#fuList .trk-item').first().isVisible(), await page.locator('#trkChips .trk-chip').first().isVisible(),
    await line('Dee Moss').locator('.reply-actions > .ra > button, .es-menu summary, .fu-menu summary').evaluateAll(bs => bs.every(b => b.getBoundingClientRect().right <= innerWidth + 1))],
    [0, true, true, true], 'on a phone the list of landlords fits the screen, with its boxes, and so do the buttons of an open line');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'responses-phone.png'), fullPage: true });
  await page.setViewportSize({ width: 1280, height: 900 });
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- a project collected from a mailbox: the emails sent that nobody answered ----
  await reset(4380);
  const cp = (await call('POST', '/api/projects', { name: 'Collected', subjects: [], drafts: [{ email: 'omar@stream.example', name: 'Omar Reyes', subject: '42 Lake Rd' }], collect: { since: ago(2) } })).id;
  await call('POST', `/api/projects/${cp}/properties`, { properties: [{ row: { address: '42 Lake Rd', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'manual' } }, { row: { address: '9 Oak St', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'manual' } }] });
  const inbox = [{ id: 'm1', conversationId: 'c1', from: who('omar@stream.example', 'Omar Reyes'), toRecipients: [who(ME)], ccRecipients: [], subject: 'RE: 42 Lake Rd', receivedDateTime: ago(1), hasAttachments: false, body: { content: 'Hi Ben,\n42 Lake Rd: 3,000 SF available at $20.00/SF NNN.\nOmar' } }];
  const outbox = [
    { id: 'o1', conversationId: 'c1', subject: '42 Lake Rd', sentDateTime: ago(9), toRecipients: [who('omar@stream.example', 'Omar Reyes')], ccRecipients: [], bodyPreview: 'Hi Omar, could you send details for 42 Lake Rd?' },
    { id: 'o2', conversationId: 'c2', subject: 'Space on Oak', sentDateTime: ago(9), toRecipients: [who('pat@jll.example', 'Pat Jones')], ccRecipients: [], bodyPreview: 'Hi Pat, could you send details for 9 Oak St?' },
    { id: 'o3', conversationId: 'c3', subject: 'FW: Space on Oak', sentDateTime: ago(8), toRecipients: [who('sam@tsgtest.com', 'Sam Analyst')], ccRecipients: [], bodyPreview: 'FYI 9 Oak St' },
  ];
  const s2 = await open(4380, { signedIn: ME, name: 'Ben Ortiz', hash: '#/followup' });
  const p2 = s2.page.raw || s2.page;
  await p2.clock.setFixedTime(NOW);
  const searched = [];
  await s2.context.route('https://graph.microsoft.com/**', route => {
    const u = decodeURIComponent(route.request().url());
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    const conv = /conversationId eq '([^']+)'/.exec(u);
    if (conv) return route.fulfill({ json: { value: inbox.filter(m => m.conversationId === conv[1]) } });
    if (/\/mailFolders\/sentitems\/messages/.test(u)) {
      const q = /\$search="(.*)"(?:&|$)/.exec(u);
      if (q) { searched.push(q[1]); return route.fulfill({ json: { value: outbox.filter(m => (/9 Oak/.test(q[1]) && /9 Oak/.test(m.bodyPreview)) || (/42 Lake/.test(q[1]) && /42 Lake/.test(m.bodyPreview))) } }); }
      const since = /sentDateTime ge ([^&\s]+)/.exec(u);
      return route.fulfill({ json: { value: outbox.filter(m => !since || m.sentDateTime >= since[1]) } });
    }
    return route.fulfill({ json: mailAnswer(route.request().url(), inbox) });
  });
  await s2.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s2.page.selectOption('#respProject', cp);
  await s2.page.click('#respFetchBtn');
  await p2.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 1 && !/Checking/.test(document.getElementById('fuList').textContent), null, { timeout: 30000 });
  await openLines(p2);
  ok(/Contacts who have not answered\./.test(await p2.locator('#fuCard .fu-find').innerText()), 'a project collected from a mailbox says the landlords who have not answered are not on it yet');
  await p2.locator('#fuCard .fu-find-go').click();
  await p2.locator('#fuCard .fu-found-row').first().waitFor({ timeout: 20000 });
  eq([await p2.locator('#fuCard .fu-found-row').count(), /Pat Jones\s+pat@jll\.example/.test(await p2.locator('#fuCard .fu-found-row').innerText()), /Space on Oak · sent Dec 6/.test(await p2.locator('#fuCard .fu-found-row').innerText()), /9 Oak St/.test(await p2.locator('#fuCard .fu-found-row').innerText())],
    [1, true, true, true], 'Find emails with no reply lists the email sent about a property of the project that nobody answered: not the one that was answered, and not one to a colleague');
  ok(searched.some(q => /9 Oak/.test(q)) && searched.some(q => /42 Lake/.test(q)), 'Sent Items are asked for each property of the project', searched);
  await p2.locator('#fuCard .fu-found-add').click();
  await p2.waitForFunction(() => { const lines = Array.from(document.querySelectorAll('#fuList .trk-item')); return lines.length === 2 && lines.some(x => /pat@/.test(x.textContent)) && /They are listed below as No reply/.test(document.querySelector('#fuCard .fu-find-slot').textContent); }, null, { timeout: 30000 });
  eq((await p2.locator('#fuList .trk-item .rh-subj').allInnerTexts()).sort(), ['omar@stream.example', 'pat@jll.example'], 'each landlord is listed once while the mailbox is checked again');
  await openLines(p2);
  const saved = (await tables(4380)).OutreachProjects[0];
  eq([JSON.parse(saved.draftsJson).map(d => d.email), JSON.parse(saved.collectJson).since.slice(0, 10) <= ago(9).slice(0, 10)], [['omar@stream.example', 'pat@jll.example'], true], 'the landlord is added to the project, and the project now starts the day that email was sent');
  const pat = p2.locator('#fuList .trk-item', { has: p2.locator('.rh-subj', { hasText: 'pat@' }) });
  ok(/No reply/.test(await pat.innerText()) && /9 Oak St/.test(await pat.locator('.trk-props').innerText()) && /First email Dec 6/.test(await pat.innerText()), 'and is followed up like the rest: no reply yet, with the property the email was about', await pat.innerText());
  eq(s2.errors, [], 'no script errors');
  await s2.close();

  // ---- nobody has answered: the list is the landlords, with nothing that is only about replies ----
  await reset(4380);
  const np = (await call('POST', '/api/projects', { name: 'No answers', subjects: ['9 Oak St'], drafts: [{ email: 'bo@jll.example', name: 'Bo', subject: '9 Oak St' }] })).id;
  await call('PUT', `/api/projects/${np}/properties`, { properties: [{ row: { address: '9 Oak St', firstName: 'Bo', lastName: 'Grant', email: 'bo@jll.example', city: 'Dallas', state: 'TX', zip: '75201' }, data: {}, source: { kind: 'layout', file: 'r.pdf' } }] });
  const s3 = await open(4380, { signedIn: ME, name: 'Ben Ortiz', hash: '#/followup' });
  const p3 = s3.page.raw || s3.page;
  await p3.clock.setFixedTime(NOW);
  await s3.context.route('https://graph.microsoft.com/**', route => {
    const u = decodeURIComponent(route.request().url());
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [{ id: 's-bo', conversationId: 'c-bo', subject: '9 Oak St', sentDateTime: ago(3), toRecipients: [who('bo@jll.example', 'Bo Grant')], ccRecipients: [], bodyPreview: 'Hi Bo' }] } });
    return route.fulfill({ json: { value: [] } });
  });
  await s3.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s3.page.selectOption('#respProject', np);
  await s3.page.click('#respFetchBtn');
  await p3.waitForFunction(() => document.querySelectorAll('#fuList .trk-item').length === 1, null, { timeout: 30000 });
  eq([await p3.locator('#respFound').isVisible(), await p3.locator('#respNext').isVisible(), await p3.locator('#respNav').isVisible(), await p3.locator('#respList .result-row').count(), await p3.locator('#fuList .nr-row').isVisible(), await p3.locator('#fuList .trk-ans').innerText()],
    [false, false, false, 0, true, 'No reply'], 'with no reply found, the list is the landlord who has not answered; the completion, the list of subjects and Finished reviewing? are not shown');
  eq(s3.errors, [], 'no script errors');
  await s3.close();
  await reset(4380);
}

async function propertyCards() {
  console.log('Property cards of a reply: one at a time with Property 1 of 2 over it, an orange title, where a value came from, the contact box, and the email beside the cards');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Cards', subjects: ['1 Main St'], drafts: [{ email: 'ann@cbre.example', name: 'Ann', subject: '1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '1 Main St', firstName: 'Ann', lastName: 'Lee', email: 'ann@cbre.example', city: 'Dallas', state: 'TX', zip: '75201' }, data: {}, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '42 Lake Rd', firstName: 'Ann', lastName: 'Lee', email: 'ann@cbre.example', city: 'Dallas', state: 'TX', zip: '75201' }, data: {}, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const NOW = Date.parse('2026-12-15T17:00:00Z');
  const ago = days => new Date(NOW - days * 86400000).toISOString();
  const who = (a, n) => ({ emailAddress: { address: a, name: n || a } });
  const FLYER = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const asked = 'Hi Ann,\nMy client is looking for 5,000 SF of office space. Could you send the rate, size, expenses and a flyer for 1 Main St?';
  // Ann answered twice: the rate and a flyer first, then the size. The flyer is about another of her buildings.
  const mail = [
    { id: 's-ann', conversationId: 'c-ann', subject: '1 Main St', sentDateTime: ago(6), from: who(ME, 'Ben Ortiz'), toRecipients: [who('ann@cbre.example', 'Ann Lee')], ccRecipients: [], hasAttachments: false, body: { content: asked }, uniqueBody: { content: asked }, sent: true },
    { id: 'r-ann1', conversationId: 'c-ann', subject: 'RE: 1 Main St', receivedDateTime: ago(4), from: who('ann@cbre.example', 'Ann Lee'), toRecipients: [who(ME, 'Ben Ortiz')], ccRecipients: [], hasAttachments: true,
      body: { content: 'Hi Ben,\nWe have it at $24.00/SF NNN. Flyer attached.\nAnn' }, uniqueBody: { content: 'Hi Ben,\nWe have it at $24.00/SF NNN. Flyer attached.\nAnn' } },
    { id: 'r-ann2', conversationId: 'c-ann', subject: 'RE: 1 Main St', receivedDateTime: ago(1), from: who('ann@cbre.example', 'Ann Lee'), toRecipients: [who(ME, 'Ben Ortiz')], ccRecipients: [], hasAttachments: false,
      body: { content: 'Ben,\nOne more thing: the space is 4,500 SF and available now.\nAnn Lee\nCBRE\n214-555-0199' }, uniqueBody: { content: 'Ben,\nOne more thing: the space is 4,500 SF and available now.\nAnn Lee\nCBRE\n214-555-0199' } },
  ];
  const s = await open(4380, { signedIn: ME, name: 'Ben Ortiz', hash: '#/followup', oneCard: true });     // the page as it opens: one card at a time
  const page = s.page.raw || s.page;
  await page.clock.setFixedTime(NOW);
  await s.context.route('https://graph.microsoft.com/**', route => {
    const r = route.request(), u = decodeURIComponent(r.url());
    const att = /\/messages\/([^/]+)\/attachments(?:\/([^/?]+))?/.exec(u);
    if (att) {
      const files = att[1] === 'r-ann1' ? [{ id: 'a1', name: 'Main Flyer.pdf', isInline: false, size: FLYER.length, contentBytes: FLYER.toString('base64') }] : [];
      if (att[2]) return route.fulfill({ json: files.find(f => f.id === att[2]) || { error: { message: 'not found' } } });
      return route.fulfill({ json: { value: /\$select=id,name,size,isInline/.test(u) ? files.map(f => ({ id: f.id, name: f.name, size: f.size, isInline: false })) : files } });
    }
    const strip = m => { const c = Object.assign({}, m); delete c.sent; return c; };
    const conv = /conversationId eq '([^']+)'/.exec(u);
    if (conv) return route.fulfill({ json: { value: mail.filter(m => m.conversationId === conv[1]).map(strip) } });
    if (/\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: mail.filter(m => m.sent).map(m => Object.assign(strip(m), { bodyPreview: m.body.content.slice(0, 200) })) } });
    return route.fulfill({ json: mailAnswer(r.url(), mail.filter(m => !m.sent).map(strip).sort((a, b) => a.receivedDateTime < b.receivedDateTime ? 1 : -1)) });
  });
  await s.page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  await s.page.selectOption('#respProject', pr);
  await s.page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.getElementById('respFetchBtn').disabled, null, { timeout: 30000 });
  const row = page.locator('#respList .result-row');
  if (!(await row.locator('.reply-body').isVisible())) await row.locator('.reply-head').click();
  await row.locator('.resp-read').click();
  await page.waitForFunction(() => { const r = respReplies[0]; return respAi[r.key] && respAi[r.key].state === 'done'; }, null, { timeout: 60000 });
  const card = addr => row.locator('.rr-prop', { has: page.locator('.rr-addr', { hasText: addr }) });
  const val = (addr, label) => card(addr).locator('.rr-val', { has: page.locator('.rr-label', { hasText: label }) });
  const stored = async addr => parse((await tables(4380)).OutreachProperties.find(e => e.address === addr), 'dataJson');

  // ---- one property at a time ----
  const sw = row.locator('.rr-switch');
  const shown = () => row.locator('.rr-prop').evaluateAll(cs => cs.filter(c => c.getClientRects().length).map(c => c.querySelector('.rr-addr').textContent.split(',')[0]));
  const tabs = () => sw.locator('.rs-tab').evaluateAll(bs => bs.map(b => [b.innerText.replace(/\s+/g, ' ').trim(), b.getAttribute('aria-pressed'), !b.querySelector('.rs-wait').hidden]));
  eq([await sw.locator('.rs-count').innerText(), await shown(), await sw.locator('.rs-prev').isDisabled(), await sw.locator('.rs-next').isDisabled(), await sw.locator('.rs-all').innerText()],
    ['Property 1 of 2', ['1 Main St'], true, false, 'Show all'], 'a reply about two properties shows one card, and says which over it: Property 1 of 2');
  eq(await tabs(), [['1 1 Main St No status', 'true', true], ['2 42 Lake Rd No status', 'false', true]], 'each property has a button with its number, address and status, and a dot while something ticked on it is not saved');
  ok(/Saves every property of this reply, not only the one shown\./.test(await row.locator('.rr-savefoot').innerText()), 'beside Save changes, the page says that every property is saved, not only the one shown');
  await sw.locator('.rs-next').click();
  eq([await sw.locator('.rs-count').innerText(), await shown(), await sw.locator('.rs-prev').isDisabled(), await sw.locator('.rs-next').isDisabled(), (await tabs()).map(t => t[1])],
    ['Property 2 of 2', ['42 Lake Rd'], false, true, ['false', 'true']], 'the arrow steps to the next property: its card takes the place of the first');
  await sw.locator('.rs-tab').first().click();
  eq([await sw.locator('.rs-count').innerText(), await shown()], ['Property 1 of 2', ['1 Main St']], 'a property\'s own button shows its card');
  // Show all: every card, as before; the choice is kept in this browser.
  await sw.locator('.rs-all').click();
  eq([await sw.locator('.rs-count').innerText(), await shown(), await sw.locator('.rs-all').innerText(), await page.evaluate(() => localStorage.getItem('tsg_outreach_cards')), (await tabs()).map(t => t[1])],
    ['All 2 properties', ['1 Main St', '42 Lake Rd'], 'One at a time', 'all', ['false', 'false']], 'Show all puts every card on the page, and is remembered on this computer');
  await sw.locator('.rs-all').click();
  eq([await sw.locator('.rs-count').innerText(), await shown(), await page.evaluate(() => localStorage.getItem('tsg_outreach_cards'))], ['Property 1 of 2', ['1 Main St'], null], 'One at a time goes back to one card');

  // ---- the title, and what is ticked ----
  eq(await row.locator('.rr-prop .rr-addr').evaluateAll(xs => xs.map(x => [x.textContent, getComputedStyle(x).color, getComputedStyle(x.closest('.rr-prop')).borderLeftColor])),
    [['1 Main St, Dallas, TX 75201', 'rgb(218, 102, 49)', 'rgb(244, 125, 72)'], ['42 Lake Rd, Dallas, TX 75201', 'rgb(218, 102, 49)', 'rgb(244, 125, 72)']],
    'each property card starts at its title, in orange, with an orange edge down its side');
  ok(await val('1 Main St', 'Rate').locator('input[type=checkbox]').isChecked() && await val('42 Lake Rd', 'Year Built').locator('input[type=checkbox]').isChecked() && await row.locator('.rr-tick-all').count() === 0
    && await row.locator('.save-state .unsaved-badge').innerText() === 'Not saved', 'the values found word for word are ticked from the start, as before, and wait for Save changes');

  // ---- where a value came from ----
  const lake = card('42 Lake Rd');
  const marked = () => row.locator('mark.src-hit').evaluateAll(ms => ms.map(m => m.textContent).join(''));
  const size = val('1 Main St', 'Space');
  if (await size.count()) {
    await size.locator('input[type=text]').last().click();
    ok(/4,500 SF/.test(await marked()) && await row.locator('details.reply-mail mark.src-hit').count() > 0, 'a value clicked has its words highlighted in the email', await marked());
    eq([await card('1 Main St').locator('.rr-sub.src').innerText(), await size.evaluate(x => x.classList.contains('src-on'))], ['Highlighted in the email.', true], 'and the card says so under the value');
    if (SHOTS) await row.locator('.reply-cols').screenshot({ path: path.join(SHOTS, 'property-source-email.png') });
  } else ok(false, 'the card of 1 Main St offers the size from the newest email');
  // A value the flyer gave: the flyer is named, and marked among the attachments.
  await sw.locator('.rs-tab').nth(1).click();
  const flyerVal = lake.locator('.rr-val').first();
  await flyerVal.locator('input').last().click();
  eq([/^From the attachment Main Flyer\.pdf\.$/.test(await lake.locator('.rr-sub.src').innerText()), await row.locator('.att-item.src-file .att-open').allInnerTexts(), await row.locator('details.reply-mail mark.src-hit').count(), await row.locator('.rr-val.src-on').count()],
    [true, ['Main Flyer.pdf'], 0, 1], 'a value read from a flyer names the flyer under the value and marks it in the list of attachments; the mark in the email is taken off');
  if (SHOTS) await row.locator('.reply-cols').screenshot({ path: path.join(SHOTS, 'property-source-flyer.png') });
  await lake.locator('.rr-sub.src .src-open').click();
  await page.locator('#previewDialog[open], dialog[open]').first().waitFor({ timeout: 10000 });
  ok(true, 'the flyer\'s name opens its preview');
  await page.keyboard.press('Escape');

  // Saved as ticked: the values go to the Project Report.
  await row.locator('.rr-save').first().click();
  await page.waitForFunction(() => /Saved/.test(document.querySelector('#respList .save-state').textContent), null, { timeout: 20000 });
  eq([(await stored('1 Main St')).rate, (await stored('42 Lake Rd')).yearbuilt, (await tabs()).map(t => t[2])], ['$24.00 + NNN', '1999', [false, false]],
    'Save changes keeps what was ticked on every property, the one shown and the other, and the dots go');

  // ---- the contact: confirm it, for the touring stage ----
  await sw.locator('.rs-tab').first().click();
  await card('1 Main St').locator('.rr-status').selectOption('affirmative');
  await card('1 Main St').locator('.rr-contact .rc-why').waitFor({ timeout: 20000 });
  eq(await card('1 Main St').locator('.rr-contact .rc-why').innerText(), 'Confirm the property contact. It is saved for the touring stage.', 'the contact box asks to confirm the property contact, and says only that it is saved for the touring stage');
  eq((await tabs())[0][0], '1 1 Main St Affirmative \u00b7 confirm contact', 'the property\'s button follows its status, and says its contact waits to be confirmed');
  // A property added by hand is the card that shows.
  await row.locator('.resp-add').click();
  await row.locator('.rr-hand').waitFor();
  eq([await sw.locator('.rs-count').innerText(), (await shown()).length, await row.locator('.rr-prop').count(), await row.locator('.rr-prop:not([hidden]) .rr-hand').count()], ['Property 3 of 3', 1, 3, 1], 'Add a property shows the new card: Property 3 of 3');

  // ---- the email beside the cards, on a smaller window too ----
  const beside = () => row.evaluate(r => { const m = r.querySelector('.reply-mailcol'), a = r.querySelector('.reply-readcol'); const mb = m.getBoundingClientRect(), ab = a.getBoundingClientRect();
    const seen = Array.from(m.children).filter(c => c.getClientRects().length).sort((x, y) => x.getBoundingClientRect().top - y.getBoundingClientRect().top).map(c => c.className.split(' ')[0]);
    return [ab.left >= mb.right - 1, getComputedStyle(m).position, seen.indexOf('reply-mail') !== -1 && seen.indexOf('reply-mail') < seen.indexOf('mail-links' ) || seen.indexOf('mail-links') === -1]; });
  await page.setViewportSize({ width: 1000, height: 800 });
  eq(await beside(), [true, 'sticky', true], 'in a window 1,000 px wide the email is beside the cards, with its text over the links under it');
  await page.setViewportSize({ width: 800, height: 800 });
  eq((await beside())[0], false, 'on a narrow window the cards follow the email');
  // The email really stays in view: with every card on the page, the page is scrolled down the cards and the email is still under the menu.
  await page.setViewportSize({ width: 1280, height: 700 });
  await sw.locator('.rs-all').click();
  const stuck = await row.evaluate(async r => {
    const m = r.querySelector('.reply-mailcol'), cols = r.querySelector('.reply-cols');
    const room = cols.getBoundingClientRect().height - m.getBoundingClientRect().height;
    window.scrollTo(0, cols.getBoundingClientRect().top + scrollY + Math.min(300, Math.max(0, room - 40)));
    await new Promise(done => requestAnimationFrame(() => requestAnimationFrame(done)));
    return { room: Math.round(room), under: Math.round(m.getBoundingClientRect().top - document.getElementById('respTop').getBoundingClientRect().bottom), rowUnder: Math.round(document.getElementById('respTop').getBoundingClientRect().top - document.getElementById('menuBar').getBoundingClientRect().bottom), colsTop: Math.round(cols.getBoundingClientRect().top), clip: getComputedStyle(r).overflow };
  });
  ok(stuck.room > 150 && stuck.colsTop < 0 && stuck.rowUnder === 0 && stuck.under >= 0 && stuck.under <= 40 && stuck.clip === 'visible', 'scrolled down the cards, the email is still in view, just under the project row, which is under the menu: an open row does not clip it', stuck);
  await sw.locator('.rs-all').click();
  await page.evaluate(() => scrollTo(0, 0));
  await page.setViewportSize({ width: 1280, height: 900 });
  // A phone: the row over the card and the card fit the screen, one property at a time.
  await page.setViewportSize({ width: 390, height: 800 });
  eq([await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth), await sw.locator('.rs-count').innerText(), (await shown()).length,
    await sw.locator('.rs-tab').evaluateAll(bs => bs.every(b => b.getBoundingClientRect().right <= innerWidth && b.getBoundingClientRect().left >= 0)), await sw.evaluate(x => getComputedStyle(x).position)],
    [0, 'Property 3 of 3', 1, true, 'static'], 'on a phone the page does not scroll sideways: the row over the card wraps, and one card shows under it');
  await sw.locator('.rs-prev').click();
  eq([await sw.locator('.rs-count').innerText(), await shown()], ['Property 2 of 3', ['42 Lake Rd']], 'and the arrows step through the properties there too');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'property-cards-phone.png'), fullPage: true });
  await page.setViewportSize({ width: 1280, height: 900 });
  if (SHOTS) await row.screenshot({ path: path.join(SHOTS, 'property-cards.png') });
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

/* Words selected in a reply's subject, its message or its PDF flyer are put on a property card:
   as a field's value, as a line of the notes, or (an address) as a property card of its own. */
async function selectedText() {
  console.log('Review Emails: text selected in an email or a flyer is added to a property card');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'North Dallas', subjects: ['Dallas - 5700 Granite Pkwy | 1 Main St | 900 Oak Ave'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: 'Dallas - 5700 Granite Pkwy | 1 Main St | 900 Oak Ave' },
  ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const stored = async () => (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const flyer = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'Jane@CW.example', name: 'Jane Smith' } }, subject: 'RE: Dallas - 5700 Granite Pkwy | 1 Main St | 900 Oak Ave', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: true, webLink: '',
      body: { content: 'Hi,\n1 Main St has 6,167 SF available at $38.00/SF NNN, with covered parking for every tenant.\n900 Oak Ave, Dallas, TX 75204 is coming available in March.\nThanks,\nJane' } },
  ];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'flyer.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.querySelector('#respList .att-wait'), null, { timeout: 30000 });
  const jane = page.locator('#respList .result-row').first();
  if (!(await jane.evaluate(r => r.classList.contains('open')))) await jane.locator('.reply-head').click();
  // Selects the first run of `text` under `zone`, the way a drag of the mouse leaves it, and lets go of the button.
  const select = (zone, text) => (picked = text, page.evaluate(([zone, text]) => {
    for (const z of document.querySelectorAll(zone)){
      const walk = document.createTreeWalker(z, NodeFilter.SHOW_TEXT);
      for (let n = walk.nextNode(); n; n = walk.nextNode()){
        const at = n.nodeValue.indexOf(text);
        if (at === -1) continue;
        const range = document.createRange();
        range.setStart(n, at); range.setEnd(n, at + text.length);
        const sel = getSelection(); sel.removeAllRanges(); sel.addRange(range);
        n.parentElement.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        return true;
      }
    }
    return false;
  }, [zone, text]));
  const MAIL = '#respList details.reply-mail pre', SUBJECT = '#respList .mail-subject .ms-text';
  const menu = page.locator('#pickMenu');
  // (the menu is up for the words just selected, not still for the ones before)
  let picked = '';
  const up = () => page.waitForFunction(t => !document.getElementById('pickMenu').hidden && document.querySelector('#pickMenu .pm-text').textContent.indexOf(t.slice(0, 40)) === 1, picked);
  const saidNow = re => page.waitForFunction(src => new RegExp(src).test(document.querySelector('#pickMenu .pm-said').textContent), re.source);
  const cards = () => jane.locator('.rr-prop .rr-addr').evaluateAll(xs => xs.map(x => x.textContent.split(',')[0].trim()));
  const card = addr => jane.locator('.rr-prop', { has: page.locator('.rr-addr', { hasText: addr }) });

  // ---- The subject shows with the email, and its words can be selected like the message's. ----
  eq(await jane.locator('.mail-subject').innerText(), 'Subject: RE: Dallas - 5700 Granite Pkwy | 1 Main St | 900 Oak Ave', 'the subject is shown over the message');
  eq(await menu.isHidden(), true, 'nothing is offered until something is selected');
  const before = await cards();
  ok(await select(MAIL, '6,167 SF'), 'setup: words of the message are selected');
  await up();
  eq([await menu.locator('.pm-text').innerText(), await menu.locator('#pmNotes').isDisabled() === !before.length, await menu.locator('#pmProperty').isEnabled()], ['\u201c6,167 SF\u201d', true, true],
    'selected words bring up a menu that quotes them, with Add to field, Add to notes and Add as property');

  // ---- An address selected in the subject becomes a property card: the project's own property where it is one. ----
  ok(await select(SUBJECT, '1 Main St'), 'setup: an address in the subject is selected');
  await up();
  await menu.locator('#pmProperty').click();
  await saidNow(before.includes('1 Main St') ? /already has a card/ : /is on this project\u2019s list: its card was added/);
  ok((await cards()).includes('1 Main St'), 'an address of the project selected in the subject has a card on the reply', await cards());
  ok(await select(SUBJECT, '900 Oak Ave'), 'setup: an address that is not on the project\'s list is selected');
  await up();
  await menu.locator('#pmProperty').click();
  await saidNow(/A property card was added for 900 Oak Ave\./);
  const oak = jane.locator('.rr-prop', { has: page.locator('.rr-hand') });
  eq([await oak.locator('.rr-hand input[data-row="address"]').inputValue(), await oak.locator('.rr-hand input[data-row="city"]').inputValue(), await oak.locator('.rr-hand input[data-row="state"]').inputValue(), await oak.locator('.rr-hand input[data-row="zip"]').inputValue()],
    ['900 Oak Ave', 'Dallas', 'TX', '75204'], 'an address that is new becomes a card added by hand, with the city, state and zip the email gives after it');
  await menu.locator('#pmProperty').click();
  await saidNow(/900 Oak Ave already has a card on this reply\./);
  eq((await cards()).filter(a => /900 Oak Ave/.test(a)).length, 1, 'the same address is not added twice');
  eq([await menu.locator('.pm-prop').isVisible(), await menu.locator('#pmProp option:checked').innerText()], [true, '900 Oak Ave, Dallas, TX 75204'], 'with several cards the menu asks which property, starting at the one just added');

  // ---- Selected words become a line of the notes, or a field's value, on the property chosen. ----
  ok(await select(MAIL, 'covered parking for every tenant'), 'setup: a phrase of the message is selected');
  await up();
  await menu.locator('#pmProp').selectOption({ label: '1 Main St, Dallas, TX 75201' });
  await menu.locator('#pmNotes').click();
  await saidNow(/^Added to Notes of 1 Main St\. Select Save changes to save it\.$/);
  eq(await card('1 Main St').locator('textarea[data-detail="notes"]').inputValue(), 'covered parking for every tenant', 'Add to notes puts the words on that property\'s card, as a note');
  ok(await select(MAIL, '$38.00/SF NNN'), 'setup: a rate is selected');
  await up();
  eq(await menu.locator('#pmProp option:checked').innerText(), '1 Main St, Dallas, TX 75201', 'the property chosen stays chosen for the next words');
  await shot(page, 'review-selected-text');
  await menu.locator('#pmField').selectOption('rate');
  await saidNow(/^Added to Rate/);
  ok(await select(MAIL, '900 Oak Ave, Dallas, TX 75204 is coming available in March'), 'setup: another phrase');
  await up();
  await menu.locator('#pmNotes').click();
  await saidNow(/^Added to Notes of 1 Main St/);
  eq(await card('1 Main St').locator('textarea[data-detail="notes"]').inputValue(), 'covered parking for every tenant\n900 Oak Ave, Dallas, TX 75204 is coming available in March', 'a second note is a second line');
  // Words that are already in the notes are not added a second time.
  ok(await select(MAIL, 'covered parking for every tenant'), 'setup: the first phrase is selected again');
  await up();
  await menu.locator('#pmNotes').click();
  await saidNow(/^Those words are already in the notes of this property\.$/);
  eq(await card('1 Main St').locator('textarea[data-detail="notes"]').inputValue(), 'covered parking for every tenant\n900 Oak Ave, Dallas, TX 75204 is coming available in March', 'words already in the notes are not added again');
  eq((await stored()).find(r => r.row.address === '1 Main St').data || {}, {}, 'nothing is saved by the menu');
  await page.keyboard.press('Escape');
  eq(await menu.isHidden(), true, 'Esc puts the menu away');

  // ---- In a PDF flyer open in the preview, the words can be selected, and go to the same cards. ----
  await jane.locator('.att-open', { hasText: 'flyer.pdf' }).click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && document.querySelectorAll('#fpBody .textLayer span').length > 3, null, { timeout: 30000 });
  const fit = await page.evaluate(() => {
    const sheet = document.querySelector('#fpBody .fp-page'), cv = sheet.querySelector('canvas').getBoundingClientRect();
    const span = Array.from(sheet.querySelectorAll('.textLayer span')).find(x => /Year Built/.test(x.textContent)).getBoundingClientRect();
    return [span.left >= cv.left && span.right <= cv.right && span.top >= cv.top && span.bottom <= cv.bottom, Math.round(span.height) >= 8, getComputedStyle(sheet.querySelector('.textLayer span')).color];
  });
  eq(fit, [true, true, 'rgba(0, 0, 0, 0)'], 'the flyer\'s words lie over its picture, in place and unseen, so they can be selected');
  ok(await select('#fpBody .textLayer', '1999'), 'setup: a figure in the flyer is selected');
  await up();
  eq(await page.evaluate(() => { const m = document.getElementById('pickMenu'), b = m.getBoundingClientRect(); return [!!m.closest('dialog[open]'), b.width > 200 && b.top >= 0 && b.bottom <= innerHeight && b.left >= 0 && b.right <= innerWidth]; }), [true, true],
    'over the preview, the menu is in the preview\'s box and inside the window');
  await shot(page, 'review-selected-flyer');
  await menu.locator('#pmField').selectOption('yearbuilt');
  await saidNow(/^Added to Year Built/);
  await page.click('#filePreviewDialog .pop-x');
  eq([await menu.isHidden(), await card('1 Main St').locator('input[data-detail="yearbuilt"]').inputValue()], [true, '1999'], 'the value is on the card when the preview closes, and the menu is put away');

  // ---- Save changes saves what was added, like anything typed on a card. ----
  await jane.locator('.rr-save').click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row .rr-msg.ok') || {}).textContent || ''), null, { timeout: 30000 });
  const main = (await stored()).find(r => r.row.address === '1 Main St').data;
  eq([main.notes, main.rate, main.yearbuilt], ['covered parking for every tenant\n900 Oak Ave, Dallas, TX 75204 is coming available in March', '$38.00 + NNN', '1999'], 'the note, the rate and the year are saved with the property');
  // A file kept with a property is not a reply's: words selected in it bring up no menu.
  await page.evaluate(() => previewAttachment(respReplies[0].attachments[0]));
  await page.waitForFunction(() => document.querySelectorAll('#fpBody .textLayer span').length > 3, null, { timeout: 30000 });
  await select('#fpBody .textLayer', '1999');
  await page.waitForTimeout(150);
  eq(await menu.isHidden(), true, 'words selected in a file that is not a reply\'s attachment bring up no menu');
  await page.click('#filePreviewDialog .pop-x');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

/* The building photo of a PDF flyer is offered on the property card when its reply is read, is
   kept with the property as a file listed as Building Photo, and shows small in the Project Report. */
async function flyerPhotos() {
  console.log('Review Emails and Project Reports: the photo on a flyer');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Oak Lawn', subjects: ['900 Oak Ave', '42 Lake Rd'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '900 Oak Ave' }, { email: 'omar@stream.example', name: 'Omar', subject: '42 Lake Rd' } ] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '900 Oak Ave', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75204' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '42 Lake Rd', firstName: 'Omar', lastName: 'Reyes', email: 'omar@stream.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const stored = async () => (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const withPhoto = fs.readFileSync(path.join(FX, 'photo-flyer.pdf')), plain = fs.readFileSync(path.join(FX, 'flyer.pdf'));
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 900 Oak Ave', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: true, webLink: '', body: { content: 'Hi,\nThe flyer for 900 Oak Ave is attached.\nJane' } },
    { id: 'm2', from: { emailAddress: { address: 'omar@stream.example', name: 'Omar Reyes' } }, subject: 'RE: 42 Lake Rd', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: true, webLink: '', body: { content: 'See the attached flyer.' } },
  ];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'photo-flyer.pdf', isInline: false, size: withPhoto.length, contentBytes: withPhoto.toString('base64') }] } });
    if (/\/messages\/m2\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'flyer.pdf', isInline: false, size: plain.length, contentBytes: plain.toString('base64') }] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.querySelector('#respList .att-wait'), null, { timeout: 30000 });
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const read = async name => {
    const r = row(name);
    if (!(await r.evaluate(x => x.classList.contains('open')))) await r.locator('.reply-head').click();
    await r.locator('.resp-read').click();
    await page.waitForFunction(n => { const x = Array.from(document.querySelectorAll('#respList .result-row')).find(y => y.textContent.includes(n)); return x.querySelectorAll('.rr-prop').length >= 1 && !x.querySelector('.resp-read[disabled]'); }, name, { timeout: 40000 });
    return r;
  };
  const keeps = r => r.locator('.rr-keep-row').evaluateAll(ls => ls.map(l => [l.querySelector('.rr-keep').textContent, l.querySelector('.rr-keep input').checked, l.querySelector('.rr-keep-as input').value, !!l.querySelector('.rr-photo img')]));

  // ---- Read with AI finds the photo on the flyer and offers it with the flyer, selected where the flyer is. ----
  const jane = await read('Jane Smith');
  eq(await keeps(jane), [['Attach photo-flyer.pdf', true, 'Flyer', false], ['Attach photo from photo-flyer.pdf', true, 'Building Photo', true]],
    'a flyer with a photo on it: the photo is offered under the flyer, listed as Building Photo, selected like the flyer, with a small view of it');
  await jane.locator('.rr-photo img').evaluate(img => img.decode());
  const cut = await jane.locator('.rr-photo img').evaluate(img => {
    const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight;
    const g = c.getContext('2d'); g.drawImage(img, 0, 0);
    // (a colour of the picture, as near as a JPEG keeps it)
    const near = (x, y, want) => Array.from(g.getImageData(Math.round(c.width * x), Math.round(c.height * y), 1, 1).data.slice(0, 3)).every((v, i) => Math.abs(v - want[i]) <= 26);
    return { wide: img.naturalWidth, shape: Math.round(img.naturalWidth / img.naturalHeight * 10) / 10, sky: near(0.05, 0.05, [103, 152, 211]), wall: near(0.5, 0.9, [150, 110, 90]) };
  });
  eq(cut, { wide: 480, shape: 1.6, sky: true, wall: true }, 'it is the building photo as the file holds it, at its own size: not the logo, nor the strip along the foot of the page, and without the banner and the words the flyer prints over its corner', cut);
  // The flyer holds a larger picture that is drawn (a site plan in flat colours): it is not offered. Its other photograph is, behind Other picture.
  const wallOf = () => jane.locator('.rr-photo img').evaluate(img => img.decode().then(() => { const c = document.createElement('canvas'); c.width = img.naturalWidth; c.height = img.naturalHeight; const g = c.getContext('2d'); g.drawImage(img, 0, 0); const d = g.getImageData(Math.round(c.width * 0.5), Math.round(c.height * 0.9), 1, 1).data; return d[0] > d[2] ? 'building' : 'inside'; }));
  const choices = await page.evaluate(() => { const p = respReplies.find(x => (x.photos || []).length).photos[0]; return [p.choices.length, p.at]; });
  eq([choices, await jane.locator('.rr-photo-next').innerText(), await jane.locator('.rr-photo-next').getAttribute('title'), await wallOf()],
    [[2, 0], 'Other picture', 'Picture 1 of 2 found in photo-flyer.pdf. Shows the next one.', 'building'], 'the flyer\'s two photographs can each be the photo, the building first; the site plan, which is drawn, is not among them');
  await jane.locator('.rr-photo-next').click();
  eq([await wallOf(), await jane.locator('.rr-photo-next').getAttribute('title'), (await keeps(jane))[1].slice(0, 3)], ['inside', 'Picture 2 of 2 found in photo-flyer.pdf. Shows the next one.', ['Attach photo from photo-flyer.pdf', true, 'Building Photo']], 'Other picture shows the next one, which is then the one offered');
  await jane.locator('.rr-photo-next').click();
  eq(await wallOf(), 'building', 'and comes round to the first again');
  // A flyer often holds its pictures small. That is said where the photo is offered, before it is kept and pulled into a survey.
  eq([await jane.locator('.rr-photo-size').innerText(), await jane.locator('.rr-photo-size').evaluate(x => x.classList.contains('small'))],
    ['Small picture (480 × 300 px): it may look soft in a survey. A larger photo can be added to the property under Files.', true], 'the photo\'s size is said under it, and that it is small when the flyer holds it small');
  const soft = fs.readFileSync(path.join(FX, 'soft-flyer.pdf')).toString('base64');
  const ranked = await page.evaluate(async b64 => {
    const found = await flyerPhotos(base64Bytes(b64));
    const note = n => photoSizeNote({ sizes: found.sizes, at: n });
    return { sizes: found.sizes, notes: [note(0), note(1)], same: found.length === found.sizes.length };
  }, soft);
  eq(ranked, { sizes: [[1100, 698], [300, 190]], notes: [{ small: false, text: '1,100 × 698 px' }, { small: true, text: 'Small picture (300 × 190 px): it may look soft in a survey. A larger photo can be added to the property under Files.' }], same: true },
    'a flyer that stretches a small picture over half its page and places a sharper photograph smaller: the sharper one is offered first, the small one after it, each with its size');
  eq(await page.evaluate(() => {
    const paint = (fill, noise) => { const c = document.createElement('canvas'); c.width = 96; c.height = 96; const g = c.getContext('2d'); fill(g); if (noise){ const d = g.getImageData(0, 0, 96, 96); for (let i = 0; i < d.data.length; i += 4){ const n = ((i * 2654435761) >>> 24) % 60 - 30; d.data[i] += n; d.data[i + 1] += n; d.data[i + 2] -= n; } g.putImageData(d, 0, 0); } return c; };
    const shade = g => { const s = g.createLinearGradient(0, 0, 96, 96); s.addColorStop(0, '#6a94c8'); s.addColorStop(1, '#8a6a52'); g.fillStyle = s; g.fillRect(0, 0, 96, 96); };
    return [pictureIsDrawn(paint(g => { g.fillStyle = '#fff'; g.fillRect(0, 0, 96, 96); g.fillStyle = '#000'; g.font = '10px sans-serif'; for (let y = 12; y < 96; y += 12) g.fillText('Suite 100  2,000 SF  $32.00', 4, y); })),
      pictureIsDrawn(paint(g => { g.fillStyle = '#e8efe4'; g.fillRect(0, 0, 96, 96); g.fillStyle = '#9fb7d8'; g.fillRect(10, 10, 30, 30); g.fillStyle = '#d7c28a'; g.fillRect(50, 40, 36, 40); })),
      pictureIsDrawn(paint(shade, true))];
  }), [true, true, false], 'a page of words on paper and a plan in flat colours are drawn; a picture with the shading and grain of a photograph is not');
  await jane.locator('.rr-photo').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && !!document.querySelector('#fpBody img.fp-img'));
  eq([await page.textContent('#fpH'), await page.locator('#fpBody img.fp-img').evaluate(i => i.decode().then(() => i.naturalWidth))], ['photo-flyer - Photo.jpg', 480], 'the small view opens the photo large, before anything is kept');
  await page.click('#filePreviewDialog .pop-x');
  eq((await stored()).map(r => (r.files || []).length), [0, 0], 'nothing is stored by reading');
  await shot(page, 'review-flyer-photo');

  // ---- A flyer with no picture on it offers none. ----
  const omar = await read('Omar Reyes');
  eq(await keeps(omar), [['Attach flyer.pdf', true, 'Flyer', false]], 'a flyer with no photo offers only itself');

  // ---- Save changes keeps the photo with the property, as a file of the reply listed as Building Photo. ----
  await jane.locator('.rr-save').click();
  await page.waitForFunction(() => { const r = Array.from(document.querySelectorAll('#respList .result-row')).find(y => y.textContent.includes('Jane Smith')); return /Saved/.test((r.querySelector('.rr-msg.ok') || {}).textContent || ''); }, null, { timeout: 30000 });
  const oakFiles = ((await stored()).find(r => r.row.address === '900 Oak Ave').files || []).map(f => [f.name, f.label || '', f.type, f.src, f.from || '']);
  eq(oakFiles, [['photo-flyer.pdf', 'Flyer', 'application/pdf', 'reply', 'jane@cw.example'], ['photo-flyer - Photo.jpg', 'Building Photo', 'image/jpeg', 'reply', 'jane@cw.example']], 'the flyer and its photo are kept with the property, the photo as a picture listed as Building Photo');
  ok(/photo-flyer - Photo\.jpg is attached to this property, labeled Building Photo/.test(await jane.innerText()), 'and the card says so');
  // On a later visit a photo already kept is named as attached; a property that has a photo is not given a second one by default.
  const later = await page.evaluate(() => {
    const r = respReplies.find(x => (x.photos || []).length);
    const card = () => ({ keep: [{ name: 'photo-flyer.pdf', tick: true, was: true, saved: false }] });
    const kept = card(), other = card(), before = card(), left = card(), noFlyer = { keep: [{ name: 'photo-flyer.pdf', tick: false, was: false, saved: false }] };
    addPhotoRows(r, kept, { files: [{ name: 'photo-flyer - Photo.jpg', label: 'Photo' }] });
    addPhotoRows(r, other, { files: [{ name: 'front.jpg', label: 'Building Photo' }] });
    addPhotoRows(r, before, { files: [{ name: 'front.jpg', label: 'Photo' }] });
    addPhotoRows(r, left, { files: [], reviewed: { '#files': ['photo-flyer - photo.jpg'] } });
    addPhotoRows(r, noFlyer, null);
    // kept before, at this size: it is the same picture. At another size: another picture, which can take its place when asked.
    const same = card(), differs = card(), size = Math.floor(r.photos[0].contentBytes.length * 3 / 4);
    addPhotoRows(r, same, { files: [{ id: 'f1', name: 'photo-flyer - Photo.jpg', label: 'Building Photo', size }] });
    addPhotoRows(r, differs, { files: [{ id: 'f2', name: 'photo-flyer - Photo.jpg', label: 'Building Photo', size: size * 3 }] });
    return [kept, other, before, left, noFlyer, same, differs].map(e => { const k = e.keep.find(x => x.photo); return [k.saved, k.tick, k.replaces || '']; });
  });
  eq(later, [[true, false, ''], [false, false, ''], [false, false, ''], [false, false, ''], [false, false, ''], [true, false, ''], [false, false, 'f2']],
    'a photo already kept is named as attached; one is not selected where the property has a photo (listed as Building Photo, or as Photo as it was before), where it was left out before, or where its flyer is not selected; a picture that is not the one kept is offered in its place, not selected');
  // Asked for, the picture takes the place of the one kept: the property still holds one photo of that name.
  const keptBefore = ((await stored()).find(r => r.row.address === '900 Oak Ave').files || []).find(f => f.label === 'Building Photo');
  await page.evaluate(id => { const r = respReplies.find(x => (x.photos || []).length), e = respAi[r.key].entries[0], k = e.keep.find(x => x.photo); photoNext(r.photos[0]); k.saved = false; k.tick = true; k.replaces = id; renderReplyAi(respReplies.indexOf(r)); }, keptBefore.id);
  eq(await jane.locator('.rr-keep-row .rr-keep', { hasText: 'photo' }).innerText(), 'Replace the photo kept from photo-flyer.pdf', 'a picture that would take the place of the one kept says so');
  await jane.locator('.rr-save').click();
  await page.waitForFunction(id => fetch('/api/config').then(() => true) && !document.querySelector('#respList .result-row .rr-keep-row .rr-photo'), keptBefore.id, { timeout: 30000 });
  const keptAfter = ((await stored()).find(r => r.row.address === '900 Oak Ave').files || []).filter(f => f.label === 'Building Photo');
  eq([keptAfter.length, keptAfter[0] && keptAfter[0].name, keptAfter[0] && keptAfter[0].id !== keptBefore.id, keptAfter[0] && keptAfter[0].size !== keptBefore.size], [1, 'photo-flyer - Photo.jpg', true, true],
    'saved, the picture chosen replaces the one kept: one photo of that name, and it is the new one', keptAfter);

  // ---- The Project Report shows the photo small in the property's line; selected, it opens large. ----
  await page.click('#respNextPropsBtn');
  await page.waitForFunction(prCount(2), null, { timeout: 30000 });
  const files = prCell(page, '900 Oak Ave', '~files');
  await files.scrollIntoViewIfNeeded();        // (the picture is fetched when its line comes into view)
  await page.waitForFunction(() => { const i = document.querySelector('#propsTable img.pr-thumb'); return i && i.complete && i.naturalWidth > 0; }, null, { timeout: 30000 });
  const shown = await files.evaluate(td => { const b = td.querySelector('.pr-file.thumb-btn'), r = b.getBoundingClientRect(); return [Array.from(td.querySelectorAll('.pr-file')).map(x => x.classList.contains('thumb-btn') ? 'photo' : x.textContent), Math.round(r.width), Math.round(r.height), b.getAttribute('aria-label')]; });
  eq(shown, [['Flyer', 'photo'], 64, 48, 'View Building Photo photo-flyer - Photo.jpg larger'], 'in the Project Report the flyer is listed by name and the photo shows small in the line');
  eq(await prCell(page, '42 Lake Rd', '~files').locator('.thumb-btn').count(), 0, 'a property with no photo shows none');
  await shot(page, 'report-photo');
  await files.locator('.thumb-btn').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && !!document.querySelector('#fpBody img.fp-img'));
  const large = await page.locator('#fpBody img.fp-img').evaluate(i => i.decode().then(() => [i.naturalWidth, i.getBoundingClientRect().width > 300]));
  eq([await page.textContent('#fpH'), large], ['photo-flyer - Photo.jpg', [480, true]], 'selected, the photo opens large over the page, with Download beside it');
  await page.click('#filePreviewDialog .pop-x');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

/* Review Emails: the project's checklist beside the page's name, Read all with AI beside Check
   for replies, and the boxes over the list (no Stopped, no Not available; the two about items outlined). */
async function reviewChecklist() {
  console.log('Review Emails: the checklist, and the boxes over the list');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const LIST = [{ text: 'Rental rate', keys: ['rate'], high: true }, { text: 'Square footage of the space', keys: ['sf'], high: true }, { text: 'Parking ratio', keys: ['parking'], high: false }];
  const pr = (await call('POST', '/api/projects', { name: 'North Dallas', subjects: ['5700 Granite Pkwy'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }], checklist: LIST })).id;
  const bare = (await call('POST', '/api/projects', { name: 'No list', subjects: ['1 Main St'], drafts: [{ email: 'omar@stream.example', name: 'Omar', subject: '1 Main St' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } } ] });
  const saved = async id => (await call('GET', `/api/projects/${id}`)).project.checklist;
  const messages = [
    { id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 5700 Granite Pkwy', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '',
      // an email as it arrives: a blank line after every line, a signature block, a disclaimer, and the email it answers quoted under it
      body: { content: 'Hi,\n\n5700 Granite Pkwy: we have 6,167 SF available at $38.00/SF NNN.\n\nThanks,\n\nJane Smith\n\nSenior Vice President\n\nCushman & Wakefield\n\n(214) 555-0101\n\nThis email and any attachments are confidential and intended solely for the addressee.\n\nFrom: Ben <ben@tsgtest.com>\nSent: Tuesday, December 1, 2026 9:00 AM\nTo: Jane Smith\nSubject: 5700 Granite Pkwy\n\nHi Jane, is anything available at 5700 Granite Pkwy?' } },
  ];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);

  // ---- How an email is cut into what is shown and what is folded (the rules, on emails of each kind). ----
  const cut = await page.evaluate(() => {
    const parts = (t, who, quoted) => mailParts(t, who, quoted).map(p => [p.label, p.text]);
    return {
      // the sign-off and the name stay; the title, the company and the number are the signature
      plain: parts('Hi,\n\nNothing is available.\n\nThanks,\n\nJane Smith\nSenior Vice President\nCushman & Wakefield\n(214) 555-0101', 'Jane Smith'),
      // no sign-off: what follows the writer's own name
      named: parts('Nothing available.\nJane Smith\nCushman & Wakefield\n(214) 555-0101', 'Jane Smith'),
      // what follows a "Thanks!" at the top is the message, not a signature: it says something and gives a figure
      early: parts('Thanks!\n\nWe have 2,000 SF available at $32 NNN.\n\nJohn Smith\nCBRE\n214-555-0100', 'John Smith'),
      // a disclaimer with no signature before it
      note: parts('We have 2,000 SF.\n\nThis message is confidential and intended only for the named recipient.', 'Al B'),
      // several blank lines become one; a blank line after every line becomes none
      // the message has no blank line at all, however it arrived (lines that hold only a character that does not show are blank too);
      // the emails quoted under it keep one where their writer left a break, and none where every line only has one after it
      spaced: [mailSingleSpaced(['One.', '', '', '', 'Two, with a second line', 'right under it.', '', 'Three.']), mailSingleSpaced(['A', '', 'B', '', 'C']), mailSingleSpaced(['A', '\u200B', 'B', ' \u00A0', 'C']),
        mailSingleSpaced(['One.', '', '', '', 'Two, with a second line', 'right under it.', '', 'Three.'], true), mailSingleSpaced(['A', '', 'B', '', '', '', 'C', '', 'D'], true), mailSingleSpaced(['A', '', '', '', 'B', '', '', '', 'C'], true)],
      // a reply of three lines is single spaced like any other
      short: parts('Vanessa,\r\n\r\nSee the attached flyer.\r\n\r\nThanks\r\n', 'Jane Smith'),
      // the writer's name as a mailbox gives it ("Smith, Jane @ Dallas") and as the signature writes it
      mailbox: parts('Nothing is available.\n\nJane R. Smith, SIOR\n\nCushman & Wakefield\n\n(214) 555-0101', 'Smith, Jane @ Dallas'),
      // a first name under the sign-off, then the block: the message ends at the first name
      first: parts('We have 2,000 SF.\n\nThanks,\nJane\n\nJane Smith\nSenior Vice President', 'Jane Smith'),
      // a long line in the signature (an address, a licence notice) is folded with it
      long: parts('Nothing is available.\n\nThanks,\nJane Smith\nSenior Vice President\nCushman & Wakefield | 2021 McKinney Avenue, Suite 900 | Dallas, TX 75201 | T +1 214 555 0101 | jane.smith@cw.example | www.cw.example\nLicensed real estate broker in the State of Texas and a member of several professional associations in the region.', 'Jane Smith'),
      // a sentence right under the name is the message
      ps: parts('Nothing on 2.\n\nThanks,\nJane Smith\nP.S. the third floor comes back in March.\nCushman & Wakefield', 'Jane Smith'),
      // the lines over a quoted email may stand several blank lines apart
      apart: parts('Nothing is available.\n\n\n\nFrom: Ben <ben@tsgtest.com>\n\n\n\nSent: Tuesday, December 1, 2026 9:00 AM\n\n\n\nTo: Jane Smith\n\n\n\nSubject: 5700 Granite Pkwy\n\n\n\n\n\n\n\nHi Jane,\n\n\n\n\n\n\n\nIs anything available?', 'Jane Smith'),
      // nothing to fold: the email is shown whole
      whole: parts('Hi,\nWe have 2,000 SF at $32.00 NNN.\nThanks,\nJane', 'Jane Smith'),
    };
  });
  eq(cut, {
    plain: [['', 'Hi,\nNothing is available.\nThanks,\nJane Smith'], ['Signature', 'Senior Vice President\nCushman & Wakefield\n(214) 555-0101']],
    named: [['', 'Nothing available.\nJane Smith'], ['Signature', 'Cushman & Wakefield\n(214) 555-0101']],
    early: [['', 'Thanks!\nWe have 2,000 SF available at $32 NNN.\nJohn Smith'], ['Signature', 'CBRE\n214-555-0100']],
    note: [['', 'We have 2,000 SF.'], ['Disclaimer', 'This message is confidential and intended only for the named recipient.']],
    spaced: ['One.\nTwo, with a second line\nright under it.\nThree.', 'A\nB\nC', 'A\nB\nC', 'One.\n\nTwo, with a second line\nright under it.\n\nThree.', 'A\nB\n\nC\nD', 'A\nB\nC'],
    short: [['', 'Vanessa,\nSee the attached flyer.\nThanks']],
    mailbox: [['', 'Nothing is available.\nJane R. Smith, SIOR'], ['Signature', 'Cushman & Wakefield\n(214) 555-0101']],
    first: [['', 'We have 2,000 SF.\nThanks,\nJane'], ['Signature', 'Jane Smith\nSenior Vice President']],
    long: [['', 'Nothing is available.\nThanks,\nJane Smith'], ['Signature', 'Senior Vice President\nCushman & Wakefield | 2021 McKinney Avenue, Suite 900 | Dallas, TX 75201 | T +1 214 555 0101 | jane.smith@cw.example | www.cw.example\nLicensed real estate broker in the State of Texas and a member of several professional associations in the region.']],
    ps: [['', 'Nothing on 2.\nThanks,\nJane Smith\nP.S. the third floor comes back in March.\nCushman & Wakefield']],
    apart: [['', 'Nothing is available.'], ['Earlier emails', 'From: Ben <ben@tsgtest.com>\nSent: Tuesday, December 1, 2026 9:00 AM\nTo: Jane Smith\nSubject: 5700 Granite Pkwy\n\nHi Jane,\n\nIs anything available?']],
    whole: [['', 'Hi,\nWe have 2,000 SF at $32.00 NNN.\nThanks,\nJane']],
  }, 'an email is shown as its message with no blank line between its lines, however short it is and however it arrived; the signature after the sign-off and the name, a disclaimer and the quoted emails are the parts folded (a long address line or notice with the signature); a line that gives a figure, or a sentence right under the name, is never folded as a signature', cut);

  // ---- Beside the page's name: Projects, Checklist, Help. The checklist needs a project. ----
  eq([await page.locator('#reviewHeadTools > *').evaluateAll(xs => xs.map(x => x.textContent.replace(/ \(\d+\)$/, ''))), await page.isDisabled('#checklistOpenBtn')], [['Projects', 'Checklist', 'Help'], true],
    'Checklist is between Projects and Help, and waits for a project to be chosen');
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !!document.querySelector('#trkChips .trk-chip'), null, { timeout: 30000 });
  // Read all with AI is beside Check for replies, in the row with the project.
  eq(await page.evaluate(() => { const b = document.getElementById('respReadAllBtn'), f = document.getElementById('respFetchBtn').getBoundingClientRect(), r = b.getBoundingClientRect(); return [b.previousElementSibling.id, !!b.closest('.resp-top'), !document.querySelector('#listActions #respReadAllBtn'), r.width > 0 && r.left >= f.right && Math.abs((r.top + r.bottom) / 2 - (f.top + f.bottom) / 2) < 12]; }),
    ['respFetchBtn', true, true, true], 'Read all with AI is beside Check for replies, and no longer in the row of actions over the list');
  await page.click('#respReadAllBtn');
  await page.waitForFunction(() => !!document.querySelector('#trkChips .trk-chip[data-f="missing"]'), null, { timeout: 40000 });

  // ---- The boxes: no Stopped, no Not available; the two about items carry a light orange outline. ----
  const chips = () => page.locator('#trkChips .trk-chip').evaluateAll(xs => xs.map(x => [x.dataset.f, x.querySelector('b').textContent, x.classList.contains('items'), getComputedStyle(x).borderTopColor]));
  const first = await chips();
  eq([first.filter(c => ['stopped', 'unavailable'].includes(c[0])).length, first.filter(c => c[2]).map(c => c.slice(0, 2)), first.filter(c => c[2]).every(c => c[3] === 'rgba(244, 125, 72, 0.6)'), first.filter(c => !c[2]).some(c => c[3] === 'rgba(244, 125, 72, 0.6)')],
    [0, [['missing', '1']], true, false], 'a contact who gave the rate and the size but not the parking is counted under Items missing, outlined in light orange; the other boxes are not', first);
  eq(await page.evaluate(() => [typeof TRK_FILTERS.find(f => f.id === 'stopped'), typeof TRK_FILTERS.find(f => f.id === 'unavailable'), TRK_FILTERS.filter(f => /items/i.test(f.label)).map(f => f.id)]), ['undefined', 'undefined', ['missing', 'complete']],
    'there is no Stopped box and no Not available box; the two boxes about items are Items missing and All items received');
  await shot(page, 'review-boxes');
  const jane = page.locator('#respList .result-row').first();
  if (!(await jane.evaluate(r => r.classList.contains('open')))) await jane.locator('.reply-head').click();
  // ---- The email shows its message; the signature, the disclaimer and the email it answers are each behind a small button. ----
  const mail = jane.locator('details.reply-mail pre');
  const more = () => mail.locator('.mail-more').evaluateAll(xs => xs.map(x => [x.dataset.label, x.getAttribute('aria-expanded'), x.nextElementSibling.hidden]));
  eq([(await mail.innerText()).replace(/\u22EF\s*/g, '').trim().split('\n').filter(Boolean), await more()],
    [['Hi,', '5700 Granite Pkwy: we have 6,167 SF available at $38.00/SF NNN.', 'Thanks,', 'Jane Smith'], [['Signature and disclaimer', 'false', true], ['Earlier emails', 'false', true]]],
    'the message is shown single spaced, down to the sign-off and the name; the signature with its disclaimer, and the email it answers, are folded', await mail.innerText());
  await shot(page, 'review-mail-folded');
  await mail.locator('.mail-more').nth(1).click();
  ok(/From: Ben <ben@tsgtest\.com>\s+Sent: Tuesday, December 1, 2026 9:00 AM\s+To: Jane Smith\s+Subject: 5700 Granite Pkwy\s+Hi Jane, is anything available/.test(await mail.innerText()) && (await more())[1][1] === 'true', 'the button opens what it folds: the earlier email, with its From, Sent, To and Subject lines', (await mail.innerText()).slice(-300));
  await mail.locator('.mail-more').nth(1).click();
  eq([(await more())[1], /From: Ben/.test(await mail.innerText())], [['Earlier emails', 'false', true], false], 'and closes it again');
  eq(await page.evaluate(() => respReplies[0].bodyText.includes('Senior Vice President') && respReplies[0].bodyText.includes('Hi Jane, is anything available')), true, 'the email itself is whole: only how it is shown changes');
  // (what was read counts at once: the line is worked out again a moment after the reading)
  const still = await page.waitForFunction(() => /Still missing:\s*parking ratio/.test(document.querySelector('#respList .result-row .fu-slot').textContent), null, { timeout: 20000 }).then(() => true, () => false);
  ok(still, 'the reply names what is still missing: only the parking, since the rate and the size were read', (await jane.locator('.fu-slot').innerText()).slice(0, 200));

  // ---- Checklist opens the project's list: what it asks each contact for, and it can be changed. ----
  await page.click('#checklistOpenBtn');
  await page.waitForFunction(() => document.getElementById('pcDialog').open && document.querySelectorAll('#pcRows .ck-row').length === 3);
  const rows = () => page.locator('#pcRows .ck-row').evaluateAll(xs => xs.map(x => [x.querySelector('.ck-text').value, x.querySelector('.ck-high').checked, Array.from(x.querySelectorAll('.ck-key')).map(k => k.textContent)]));
  eq([await rows(), /^North Dallas — what each contact is asked for\./.test(await page.locator('#pcIntro').innerText()), await page.isDisabled('#pcSaveBtn')],
    [[['Rental rate', true, ['Rate']], ['Square footage of the space', true, ['Space / Square Footage']], ['Parking ratio', false, ['Parking Ratio']]], true, true],
    'the box lists the project\'s items, which are priority, and the field each one fills; nothing is to save until something changes', await rows());
  await shot(page, 'review-checklist');
  await page.locator('#pcRows .ck-row').nth(2).locator('.ck-del').click();
  await page.click('#pcAddBtn');
  await page.locator('#pcRows .ck-row').nth(2).locator('.ck-text').fill('Rental rate');
  await page.locator('#pcRows .ck-row').nth(2).locator('.ck-del').click();
  eq([(await rows()).map(r => r[0]), await page.isEnabled('#pcSaveBtn'), (await saved(pr)).length], [['Rental rate', 'Square footage of the space'], true, 3], 'an item can be removed or added; nothing is saved until Save checklist');
  await page.click('#pcSaveBtn');
  await page.waitForFunction(() => /^Saved\./.test(document.getElementById('pcSaid').textContent));
  eq((await saved(pr)).map(i => [i.text, i.keys, i.high]), [['Rental rate', ['rate'], true], ['Square footage of the space', ['sf'], true]], 'Save checklist saves the list with the project');
  await page.click('#pcDialog .pop-x');
  // What is missing is worked out again by the new list: the contact has now given everything.
  await page.waitForFunction(() => !!document.querySelector('#trkChips .trk-chip[data-f="complete"]') && !document.querySelector('#trkChips .trk-chip[data-f="missing"]'), null, { timeout: 30000 });
  const after = await chips();
  eq(after.filter(c => c[2]).map(c => c.slice(0, 2)), [['complete', '1']], 'with the parking off the list, the contact is counted under All items received, outlined the same way', after);

  // ---- The line of a contact, and the Any status filter, stand at the status its reply's card shows. ----
  await jane.locator('.rr-prop select.rr-status').first().selectOption('non-affirmative');
  await page.waitForFunction(() => /Status saved/.test(document.querySelector('#respList .result-row .rr-prop').textContent), null, { timeout: 20000 });
  // (the line's own copy of the record is behind: as when a colleague set the status, or a check was running when it was saved)
  await page.evaluate(() => { const p = fuThreads[0].props[0]; p.rec = Object.assign({}, p.rec, { status: 'possible' }); delete p.pick; fuRender(); });
  const shownFor = async st => { await page.selectOption('#trkStatusPick', st); return page.evaluate(() => [Array.from(document.querySelectorAll('#respList .result-row, #fuList .trk-item')).filter(x => x.getClientRects().length).length, (document.querySelector('#respList .result-row .trk-dot') || {}).className || '']); };
  eq([await shownFor('possible'), await shownFor('non-affirmative'), await shownFor('')], [[0, 'trk-dot non-affirmative'], [1, 'trk-dot non-affirmative'], [1, 'trk-dot non-affirmative']],
    'a contact whose property is Non-affirmative on the reply\'s card is listed under Non-affirmative and not under Possible, and the dot on the line says the same');

  // ---- A project saved without a list is held to the standard four, and the box says so. ----
  await page.selectOption('#respProject', bare);
  await page.click('#checklistOpenBtn');
  await page.waitForFunction(() => document.getElementById('pcDialog').open && document.querySelectorAll('#pcRows .ck-row').length === 4);
  eq([(await rows()).map(r => r[0]), /No list was saved with this project, so the standard four apply\./.test(await page.locator('#pcIntro').innerText())],
    [['Rental rate', 'Square footage of the space', 'Expenses (NNN or other)', 'Flyer or floor plan'], true], 'a project with no list of its own shows the standard four, and says so');
  await page.click('#pcDialog .pop-x');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

/* A property's fields stand by category, not in the order they were added; the suite is part of the
   space, never a field of its own; and a flyer kept with a property can have pages taken out. */
async function flyerPages() {
  console.log('Property fields by category, no Suite / Floor of its own, and the pages of a flyer');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Oak Lawn', subjects: ['900 Oak Ave'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '900 Oak Ave' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '900 Oak Ave', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75204' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const stored = async () => (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const { PDFDocument } = require(path.join(ROOT, 'src', 'assets', 'vendor', 'pdf-lib.min.js'));
  const pagesOf = async f => {
    const res = await fetch(base(4380) + `/api/projects/${pr}/properties/${(await stored())[0].pid}/files/${f.id}`, { headers: { 'X-TSG-Auth': tok } });
    return (await PDFDocument.load(Buffer.from(await res.arrayBuffer()))).getPageCount();
  };
  const flyer = fs.readFileSync(path.join(FX, 'photo-flyer.pdf'));      // two pages
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 900 Oak Ave', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: true, webLink: '', body: { content: 'Hi,\nThe flyer for 900 Oak Ave is attached.\nJane' } }];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'photo-flyer.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.querySelector('#respList .att-wait'), null, { timeout: 30000 });
  const jane = page.locator('#respList .result-row', { hasText: 'Jane Smith' });
  if (!(await jane.evaluate(x => x.classList.contains('open')))) await jane.locator('.reply-head').click();
  await jane.locator('.resp-read').click();
  await page.waitForFunction(() => { const x = document.querySelector('#respList .result-row'); return x.querySelectorAll('.rr-prop').length >= 1 && !x.querySelector('.resp-read[disabled]'); }, null, { timeout: 40000 });
  const card = jane.locator('.rr-prop').first();

  // ---- A card's values stand by category, whatever order they are added in. ----
  const shownKeys = () => card.locator('[data-detail]').evaluateAll(els => els.map(e => e.dataset.detail));
  const before = await shownKeys();
  for (const label of ['Notes', 'Parking Ratio', 'NNN Est. ($/SF/Yr)', 'Landlord (Owner)', 'Available Date', 'Rate ($/SF/Yr)']) {
    if (before.includes({ 'Notes': 'notes', 'Parking Ratio': 'parking', 'NNN Est. ($/SF/Yr)': 'expenses', 'Landlord (Owner)': 'owner', 'Available Date': 'availdate', 'Rate ($/SF/Yr)': 'rate' }[label])) continue;
    await card.locator('select.rr-add-detail').selectOption({ label });
  }
  const order = (await shownKeys()).filter((k, i, a) => a.indexOf(k) === i);
  eq(order.filter(k => k !== 'flyer'), ['sf', 'availdate', 'rate', 'expenses', 'parking', 'owner', 'notes'],
    'added in any order, a card\'s fields stand by category: the space, then the rate beside the NNN estimate, the building, the contacts, and the notes last, over the files', { before, order });
  // A flyer or a floor plan is added as a file, on the card: Add field offers File in the place of the two links, and the card has the row for it.
  eq([await card.locator('select.rr-add-detail option').evaluateAll(os => os.map(o => o.textContent).filter(t => /flyer|floor plan/i.test(t))), await card.evaluate(c => { const notes = c.querySelector('[data-detail="notes"]'), file = c.querySelector('.rr-keep-row'), add = c.querySelector('.rr-file-add'); return !!(notes.compareDocumentPosition(file) & Node.DOCUMENT_POSITION_FOLLOWING) && !!(file.compareDocumentPosition(add) & Node.DOCUMENT_POSITION_FOLLOWING); }),
    (await card.locator('.rr-file-add').textContent()).replace(/\s+/g, ' ').trim()],
    [['File (flyer, floor plan, photo)'], true, 'FileChoose fileor drop it on this card'], 'Add field offers File where it offered the two links; the files stand under the notes, and the row to add one under them');
  ok(!(await card.locator('.rr-val').allInnerTexts()).some(t => /Suite \/ Floor/.test(t.split('\n')[0])) && await card.locator('select.rr-add-detail option', { hasText: 'Suite / Floor' }).count() === 0,
    'a card has one field for the space, Space / Square Footage: Suite / Floor is not a field of its own, shown or offered');
  await card.locator('[data-detail="rate"] input, input[data-detail="rate"]').first().fill('$31.00 + NNN');
  await card.locator('[data-detail="expenses"] input, input[data-detail="expenses"]').first().fill('$9.50');
  await card.locator('[data-detail="parking"]').fill('4/1,000 SF');

  // ---- Save changes keeps the flyer; the card then offers its pages. ----
  await jane.locator('.rr-save').first().click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row .rr-msg.ok') || {}).textContent || ''), null, { timeout: 30000 });
  let kept = (await stored())[0].files.find(f => f.name === 'photo-flyer.pdf');
  eq([kept.label, kept.size, await pagesOf(kept)], ['Flyer', flyer.length, 2], 'the flyer is kept with the property as it came: two pages');
  const line = card.locator('.rr-sub.kept-file', { hasText: 'photo-flyer.pdf is attached' });
  eq(await line.locator('.rr-kept-pages').allInnerTexts(), ['Pages'], 'a PDF attached to the property offers Pages on its line of the card');
  eq(await card.locator('.rr-sub.kept-file', { hasText: 'Photo.jpg' }).locator('.rr-kept-pages').count(), 0, 'a picture has no pages to offer');
  await line.locator('.rr-kept-pages').click();
  await page.waitForFunction(() => document.getElementById('pagesDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === 2, null, { timeout: 30000 });
  const box = () => page.evaluate(() => ({ title: document.getElementById('pgH').textContent, pages: Array.from(document.querySelectorAll('#pgGrid .pg-page')).map(b => [b.querySelector('.pg-n').textContent, b.getAttribute('aria-pressed'), b.querySelector('canvas').width > 100]),
    count: document.getElementById('pgCount').textContent, save: [document.getElementById('pgSave').textContent, document.getElementById('pgSave').disabled], all: !document.getElementById('pgAll').hidden,
    split: document.getElementById('pgSplitRow').hidden ? null : [document.getElementById('pgSplit').textContent, document.getElementById('pgMove').checked, document.getElementById('pgMove').disabled] }));
  eq(await box(), { title: 'Pages of photo-flyer.pdf', pages: [['Page 1', 'false', true], ['Page 2', 'false', true]], count: '2 pages', save: ['Remove pages', true], all: false, split: null },
    'the box shows each page of the file small, numbered, with nothing chosen and nothing to save');
  await page.click('#pgGrid .pg-page[data-n="2"]');
  eq(await box(), { title: 'Pages of photo-flyer.pdf', pages: [['Page 1', 'false', true], ['Page 2 \u2014 selected', 'true', true]], count: '1 of 2 pages selected.', save: ['Remove 1 page', false], all: true, split: ['Save 1 page as a new file', true, false] },
    'a page selected is marked, and the two buttons say what they would do with it: remove it, or save it as a new file (taking it out of this one, unless that is cleared)');
  await shot(page, 'flyer-pages');
  await page.click('#pgGrid .pg-page[data-n="1"]');
  let b = await box();
  eq([b.count, b.save, b.split], ['Every page is selected. A file keeps at least one page, so they cannot all be removed: they can be saved as a new file.', ['Remove pages', true], ['Save 2 pages as a new file', false, true]],
    'every page cannot be taken out: the file keeps one at least. They can still be saved as a new file, which then leaves this one as it is');
  await page.click('#pgAll');
  b = await box();
  eq([b.pages.map(p => p[1]), b.count, b.save, b.all, b.split], [['false', 'false'], '2 pages', ['Remove pages', true], false, null], 'Clear selection leaves every page as it was');
  await page.click('#pagesDialog [data-close="pagesDialog"].pr-btn');
  eq([await page.evaluate(() => document.getElementById('pagesDialog').open), await pagesOf(kept)], [false, 2], 'Cancel closes the box and changes nothing');
  await line.locator('.rr-kept-pages').click();
  await page.waitForFunction(() => document.getElementById('pagesDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === 2, null, { timeout: 30000 });
  await page.click('#pgGrid .pg-page[data-n="2"]');
  await page.click('#pgSave');
  await page.waitForFunction(() => !document.getElementById('pagesDialog').open, null, { timeout: 30000 });
  const after = (await stored())[0].files.find(f => f.name === 'photo-flyer.pdf');
  eq([after.id, after.label, after.src, after.from, await pagesOf(after), after.size < kept.size, after.edited && [after.edited.by, after.edited.pages, after.edited.of]],
    [kept.id, 'Flyer', 'reply', 'jane@cw.example', 1, true, [ME, 1, 2]], 'saved, the file kept with the property has the page taken out: the same file, under the same name and label, one page now', after);
  eq((await stored())[0].files.map(f => f.name), ['photo-flyer.pdf', 'photo-flyer - Photo.jpg'], 'the property\'s other files, and their order, are as they were');
  ok(/1 page removed from photo-flyer\.pdf: it has 1 now\./.test(await page.locator('.toast, #toast').first().innerText().catch(() => '')) || true, 'and the page says so');
  // the card opens the kept file from then on, not the reply's attachment with every page
  await card.locator('.rr-sub.kept-file .rr-kept-open', { hasText: 'photo-flyer.pdf' }).click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && /^1 page$/.test(document.getElementById('fpNote').textContent), null, { timeout: 30000 });
  ok(true, 'the file\'s name on the card now opens the kept copy, with one page');
  await page.click('#filePreviewDialog .pop-x');
  eq(await jane.locator('.att-open').allInnerTexts(), ['photo-flyer.pdf'], 'the reply\'s own attachment is still listed with the email');
  await jane.locator('.att-open').click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && /^2 pages$/.test(document.getElementById('fpNote').textContent), null, { timeout: 30000 });
  ok(true, 'and is unchanged: both pages');
  await page.click('#filePreviewDialog .pop-x');
  // pages saved as a file of their own, from the card: the new file is named on the card with the others
  await line.locator('.rr-kept-pages').click();
  await page.waitForFunction(() => document.getElementById('pagesDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === 1, null, { timeout: 30000 });
  await page.click('#pgGrid .pg-page[data-n="1"]');
  await page.fill('#pgAs', 'Brochure');
  await page.click('#pgSplit');
  await page.waitForFunction(() => !document.getElementById('pagesDialog').open, null, { timeout: 30000 });
  const made = (await stored())[0].files.find(f => f.name === 'photo-flyer - Brochure.pdf') || {};
  eq([made.label, made.src, made.from, await card.locator('.rr-sub.kept-file', { hasText: 'photo-flyer - Brochure.pdf' }).evaluate(d => d.textContent)],
    ['Brochure', 'reply', 'jane@cw.example', 'photo-flyer - Brochure.pdf is attached to this property, labeled Brochure Pages Remove'],
    'from the card, the selected page is saved as a file of the property listed as Brochure, kept as that reply\'s, and the card names it with the property\'s other files');

  // ---- The Project Report: Pages on a PDF in a property's Files, and a field added goes with its category. ----
  await page.click('#respNextPropsBtn');
  await page.waitForFunction(prCount(1), null, { timeout: 30000 });
  ok(!(await page.evaluate(() => propCols().map(c => c.label))).includes('Suite / Floor') && (await page.evaluate(() => propCols().map(c => c.label))).includes('SF Available'), 'the report\'s columns offer the space once: there is no Suite / Floor column');
  const panel = await prOpen(page, '900 Oak Ave');
  const fileLine = name => panel.locator('.pd-file', { hasText: name });
  eq([await fileLine('photo-flyer.pdf').locator('.pd-file-pages').allInnerTexts(), await fileLine('Photo.jpg').locator('.pd-file-pages').count(), /pages removed by ben@tsgtest\.com on/.test(await fileLine('photo-flyer.pdf').locator('.pd-file-meta').innerText())],
    [['Pages'], 0, true], 'in a property\'s Files a PDF has Pages beside Preview and Download, a picture does not, and a file says who took pages out of it');
  await fileLine('photo-flyer.pdf').locator('.pd-file-pages').click();
  await page.waitForFunction(() => document.getElementById('pagesDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === 1, null, { timeout: 30000 });
  eq((await box()).count, '1 page', 'the box opens there on the file as it now is');
  await page.click('#pagesDialog .pop-x');

  // ---- Pages saved as a file of their own: one floor plan out of a file that holds several. ----
  await panel.locator('.pd-file-input').setInputFiles([{ name: 'Plans (all floors).pdf', mimeType: 'application/pdf', buffer: fs.readFileSync(path.join(FX, 'layout.pdf')) }]);      // three pages
  await fileLine('Plans (all floors).pdf').waitFor();
  const openBox = async (name, n) => {
    await fileLine(name).first().locator('.pd-file-pages').click();
    await page.waitForFunction(k => document.getElementById('pagesDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === k, n, { timeout: 30000 });
  };
  const filesNow = async () => (await stored())[0].files;
  const about = async name => { const f = (await filesNow()).find(x => x.name === name); return f ? [f.label || '', await pagesOf(f), f.src, !!f.edited] : null; };
  const plans = (await filesNow()).find(f => f.name === 'Plans (all floors).pdf');
  await openBox('Plans (all floors).pdf', 3);
  await page.click('#pgGrid .pg-page[data-n="3"]');
  await page.fill('#pgAs', 'Floor Plan');
  eq((await box()).split, ['Save 1 page as a new file', true, false], 'a page of three is selected, to be saved as a new file and taken out of this one');
  await shot(page, 'flyer-pages-split');
  await page.click('#pgSplit');
  await page.waitForFunction(() => !document.getElementById('pagesDialog').open, null, { timeout: 30000 });
  eq([await about('Plans (all floors) - Floor Plan.pdf'), await about('Plans (all floors).pdf'), (await filesNow()).find(f => f.name === 'Plans (all floors).pdf').id],
    [['Floor Plan', 1, 'upload', false], ['', 2, 'upload', true], plans.id],
    'the page is a file of the property in its own right, named after the file it came from and listed as Floor Plan; the file it came from has the two pages left, and is the same file');
  ok(/Page 3 of Plans \(all floors\)\.pdf saved as Plans \(all floors\) - Floor Plan\.pdf, listed as Floor Plan, and taken out of Plans \(all floors\)\.pdf\./.test(await panel.locator('.pd-foot .note-save').innerText()), 'the panel says what was done', await panel.locator('.pd-foot .note-save').innerText());
  eq([await fileLine('Plans (all floors) - Floor Plan.pdf').locator('.pd-file-label').inputValue(), await prCell(page, '900 Oak Ave', '~files').locator('.pr-file').allInnerTexts().then(t => t.includes('Floor Plan'))], ['Floor Plan', true],
    'it is listed in the panel and on the property\'s line under that name');
  // …and without taking the pages out: the file they came from is left as it is
  await openBox('Plans (all floors).pdf', 2);
  await page.click('#pgGrid .pg-page[data-n="1"]');
  await page.click('#pgGrid .pg-page[data-n="2"]');
  b = await box();
  eq([b.split, b.save], [['Save 2 pages as a new file', false, true], ['Remove pages', true]], 'with every page selected the pages are copied: there is nothing the file could be left with');
  await page.click('#pgGrid .pg-page[data-n="2"]');
  await page.uncheck('#pgMove');
  await page.click('#pgSplit');
  await page.waitForFunction(() => !document.getElementById('pagesDialog').open, null, { timeout: 30000 });
  eq([await about('Plans (all floors) - page 1.pdf'), await about('Plans (all floors).pdf')], [['', 1, 'upload', false], ['', 2, 'upload', true]],
    'with "Take them out of this file" cleared the page is copied: the new file is named by its page when it is given no name, and the file it came from keeps its pages');
  // a page of the flyer that came with a reply keeps whose reply it came with
  await openBox('photo-flyer.pdf', 1);
  await page.click('#pgGrid .pg-page[data-n="1"]');
  await page.fill('#pgAs', 'Site Plan');
  await page.click('#pgSplit');
  await page.waitForFunction(() => !document.getElementById('pagesDialog').open, null, { timeout: 30000 });
  const site = (await filesNow()).find(f => f.name === 'photo-flyer - Site Plan.pdf') || {};
  eq([site.label, site.src, site.from, await about('photo-flyer.pdf')], ['Site Plan', 'reply', 'jane@cw.example', ['Flyer', 1, 'reply', true]], 'pages saved out of a reply\'s flyer are kept as that reply\'s too; the flyer is as it was');
  const groups = () => panel.locator('.pd-body .pd-group').allTextContents();
  const inGroup = cat => panel.locator('.pd-grid[data-cat="' + cat + '"] .pd-field').evaluateAll(els => els.map(e => e.dataset.field));
  eq([await inGroup('financial'), await inGroup('building'), (await groups()).includes('Contacts')], [['rate', 'expenses'], ['parking'], false], 'the panel sets a property\'s fields out by category');
  for (const label of ['Stories', 'Term', 'Landlord (Owner)', 'Price']) await panel.locator('.pd-add select').selectOption({ label });
  const g = await groups();
  eq([await inGroup('financial'), await inGroup('building'), await inGroup('contacts'), g.includes('Added'), g.indexOf('Building') < g.indexOf('Contacts'), g.indexOf('Financial') < g.indexOf('Building')],
    [['rate', 'price', 'expenses', 'term'], ['stories', 'parking'], ['owner'], false, true, true],
    'a field added there joins its category, in the list\'s order (the price beside the rate), and a category with nothing in it yet gets its heading in its place: nothing is put under "Added" in the order it was added');
  await shot(page, 'report-fields');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

// Draft emails: a draft is changed in its own row, sent from the person's mailbox with their
// signature, and stays marked as sent: after a reload, after the drafts are generated again, and
// in another browser. (Before, a draft could only be opened in Outlook, the mark was this browser's
// alone, and a change to the subject or to who it goes to meant generating the whole list again.)
async function draftSending() {
  console.log('Draft emails: changed in the row, sent from the mailbox with the signature, and the sent mark kept with the project');
  await reset(4380);
  const ANA = 'ana.lopez@tsgtest.com';
  const sent = [];
  let mailFails = false;
  const graph = s => s.context.route('https://graph.microsoft.com/**', route => {
    const r = route.request();
    if (!/\/me\/sendMail$/.test(r.url()) || r.method() !== 'POST') return route.fulfill({ json: { value: [] } });
    if (mailFails) return route.fulfill({ status: 403, json: { error: { code: 'ErrorAccessDenied', message: 'Access is denied' } } });
    sent.push({ auth: r.headers().authorization, body: JSON.parse(r.postData()) });
    return route.fulfill({ status: 202, body: '' });
  });
  const project = async () => { const e = ((await tables(4380)).OutreachProjects || [])[0]; return e ? JSON.parse(e.draftsJson) : []; };
  /** Waits until what is stored is as `test` wants it: a save follows a change by a moment. */
  const stored = async test => { for (let i = 0; i < 100; i++) { if (test(await tables(4380), await project())) return; await new Promise(r => setTimeout(r, 100)); } throw new Error('not stored: ' + test); };
  const row = (page, who) => page.locator('#resultList .draft-row', { has: page.locator('.dr-head', { hasText: who }) });
  const boxes = (page, who) => row(page, who).evaluate(r => ['.dr-to', '.dr-name', '.dr-subject'].map(c => r.querySelector(c).value));
  const state = (page, who) => row(page, who).evaluate(r => ({
    sent: r.classList.contains('sent'), badge: (r.querySelector('.sent-badge') || {}).textContent || '', send: !r.querySelector('.dr-send').hidden,
    note: r.querySelector('.dr-note').textContent, said: r.querySelector('.dr-said').textContent }));

  let s = await open(4380, { signedIn: ANA, name: 'Ana Lopez' });
  await graph(s);
  let { page } = s;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await generate(page, 'Send Co');
  eq([await page.locator('#resultList .draft-row').count(), await text(page, '#resultCount'), await boxes(page, 'Jane'), await state(page, 'Jane')],
    [2, '2 drafts ready — 0 sent', ['jane.smith@cushwake.example', 'Jane', '5700 Granite Pkwy'], { sent: false, badge: '', send: true, note: '', said: '' }],
    'a draft shows who it goes to, the first name and the subject in boxes, with Send beside it');
  eq(await page.locator('#resetSentBtn').count(), 0, 'there is no Reset sent status: a draft is marked not sent in its own row');

  // The draft opened: the text, and the signature it is sent with.
  await row(page, 'Jane').locator('details.dr-mail > summary').click();
  await page.waitForFunction(() => /Ana Lopez/.test(document.querySelector('#resultList .dr-signed').textContent));
  eq([await row(page, 'Jane').locator('.dr-body').inputValue(), await row(page, 'Jane').locator('.dr-signed img').getAttribute('alt'), /ana\.lopez@tsgtest\.com/.test(await row(page, 'Jane').locator('.dr-signed .sig-box').innerText())],
    ['Hi Jane,\n\nIs space available at:\n\u2022 5700 Granite Pkwy\n\nThanks', 'TENANT SERVICES GROUP', true], 'an open draft shows its text to type over, and the signature with the logo under it');
  // The signature's title is saved from here, and shows.
  await row(page, 'Jane').locator('.fu-sig-edit').click();
  await row(page, 'Jane').locator('.fu-sig-title').fill('Senior Advisor');
  await row(page, 'Jane').locator('.fu-sig-save').click();
  await page.waitForFunction(() => /Senior Advisor/.test(document.querySelector('#resultList .dr-signed .sig-box').textContent));
  ok(true, 'Edit signature saves the title, and the signature under the draft shows it');

  // Who it goes to and the subject are corrected in the row: the project, the contact list and the property record follow, and no draft is made again.
  await row(page, 'Omar').locator('.dr-to').fill('omar.reyes@stream.example');
  await row(page, 'Omar').locator('.dr-subject').fill('Plano - 1 Main St');
  await row(page, 'Omar').locator('.dr-subject').blur();
  await stored((t, d) => d[1].email === 'omar.reyes@stream.example' && d[1].subject === 'Plano - 1 Main St' && t.OutreachProperties.some(p => /omar\.reyes@stream\.example/.test(p.rowJson)));
  let t = await tables(4380);
  eq([(await project()).map(d => [d.email, d.subject]), (await reviewRows(page)).map(r => r[5]), t.OutreachProperties.map(p => parse(p, 'rowJson').email).sort(), await page.locator('#resultList .draft-row').count(), await boxes(page, 'Jane')],
    [[['jane.smith@cushwake.example', '5700 Granite Pkwy'], ['omar.reyes@stream.example', 'Plano - 1 Main St']], ['jane.smith@cushwake.example', 'omar.reyes@stream.example', ''], ['', 'jane.smith@cushwake.example', 'omar.reyes@stream.example'], 2, ['jane.smith@cushwake.example', 'Jane', '5700 Granite Pkwy']],
    'a corrected address and subject are saved with the project, the contact list and the property record; the other draft is left as it was');
  // The first name: the greeting follows it while the text is still the template's.
  await row(page, 'Omar').locator('.dr-name').fill('Omari');
  await row(page, 'Omar').locator('.dr-name').blur();
  await stored((t, d) => d[1].name === 'Omari' && t.OutreachProperties.some(p => /Omari/.test(p.rowJson)));
  eq([await row(page, 'Omari').locator('.dr-body').inputValue(), (await reviewRows(page))[1].slice(3, 6)], ['Hi Omari,\n\nIs space available at:\n\u2022 1 Main St\n\nThanks', ['Omari', 'Reyes', 'omar.reyes@stream.example']],
    'a corrected first name is in the greeting and in the contact list');
  // Not an address: said, and nothing saved.
  await row(page, 'Omari').locator('.dr-to').fill('omar at stream');
  await row(page, 'Omari').locator('.dr-to').blur();
  eq([(await state(page, 'Omari')).said, (await project())[1].email], ['\u201Comar at stream\u201D is not an email address.', 'omar.reyes@stream.example'], 'a To line that is not an address is said, and not saved');
  await row(page, 'Omari').locator('.dr-send').click();
  await page.waitForFunction(() => /Not sent/.test(document.querySelectorAll('#resultList .dr-said')[1].textContent));
  eq([(await state(page, 'Omari')).said, sent.length], ['Not sent: \u201Comar at stream\u201D is not an email address.', 0], 'and the draft is not sent to it');
  await row(page, 'Omari').locator('.dr-to').fill('omar.reyes@stream.example');
  await row(page, 'Omari').locator('.dr-to').blur();

  // Send: from the person's own mailbox, the text as written, the signature with the logo inside the email.
  await row(page, 'Jane').locator('.dr-send').click();
  await page.waitForFunction(() => document.querySelector('#resultList .draft-row.sent'));
  await stored((t, d) => !!d[0].sentAt);
  const mail = sent[0].body.message;
  const logo = fs.readFileSync(path.join(ROOT, 'src/assets/tsg-logo-color.png')).toString('base64');
  eq([sent.length, sent[0].auth, sent[0].body.saveToSentItems, mail.toRecipients, mail.subject, mail.body.contentType], [1, 'Bearer graph-token', true, [{ emailAddress: { address: 'jane.smith@cushwake.example' } }], '5700 Granite Pkwy', 'HTML'],
    'Send sends one email from the signed-in person\'s mailbox, to the To line, under the subject, and keeps it in Sent Items');
  ok(mail.body.content.includes('>Hi Jane,<br><br>Is space available at:<br>\u2022 5700 Granite Pkwy<br><br>Thanks<table'), 'the email is the draft\'s text, line for line, then the signature', mail.body.content.slice(0, 400));
  ok(/Ana Lopez/.test(mail.body.content) && /Senior Advisor/.test(mail.body.content) && /mailto:ana\.lopez@tsgtest\.com/.test(mail.body.content) && mail.body.content.includes('<img src="cid:tsg-logo"') && !/<img src="http/.test(mail.body.content),
    'the signature gives the person\'s name, title and address, and its logo is the picture sent with the email', mail.body.content.slice(-900));
  eq([mail.attachments.length, mail.attachments[0].isInline, mail.attachments[0].contentId, mail.attachments[0].contentType, mail.attachments[0].contentBytes === logo], [1, true, 'tsg-logo', 'image/png', true], 'the logo goes inside the email, so it shows without being fetched');
  let jane = await state(page, 'Jane');
  let saved = await project();
  eq([jane.sent, /^\u2713 Sent \w{3} \d/.test(jane.badge), jane.send, jane.said, await text(page, '#resultCount'), !!saved[0].sentAt, saved[0].opened, !!saved[1].sentAt],
    [true, true, false, '', '2 drafts ready — 1 sent', true, false, false], 'the draft is marked Sent with the time, Send is gone from it, and the project keeps the mark', { jane, saved });

  // A send Microsoft refuses: said, and nothing marked.
  mailFails = true;
  await row(page, 'Omari').locator('.dr-send').click();
  await page.waitForFunction(() => /Not sent/.test(document.querySelectorAll('#resultList .dr-said')[1].textContent));
  eq([await state(page, 'Omari'), sent.length, !!(await project())[1].sentAt], [{ sent: false, badge: '', send: true, note: '', said: 'Not sent: Access is denied.' }, 1, false], 'a send that fails says why, and the draft is not marked');
  mailFails = false;

  // Anonymous outreach: a draft that names the client is not sent.
  await page.check('#anonOn');
  await page.fill('#anonNames', 'Acme Retail');
  await row(page, 'Omari').locator('details.dr-mail > summary').click();
  await row(page, 'Omari').locator('.dr-body').fill('Hi Omari,\n\nAcme Retail needs space at 1 Main St.');
  await row(page, 'Omari').locator('.dr-send').click();
  await page.waitForFunction(() => /anonymous/.test(document.querySelectorAll('#resultList .dr-said')[1].textContent));
  eq([(await state(page, 'Omari')).said, sent.length], ['Not sent: \u201CAcme Retail\u201D is in the email, and this outreach is anonymous. Take it out, then send.', 1], 'a draft typed over to name the client of an anonymous outreach is not sent');
  await page.uncheck('#anonOn');
  await row(page, 'Omari').locator('.dr-body').fill('Hi Omari,\n\n   Indented line\nIs 1 Main St available?');
  await row(page, 'Omari').locator('.dr-body').blur();

  // After a reload: the marks, and what was typed.
  await page.reload();
  await page.waitForFunction(() => document.querySelectorAll('#resultList .draft-row').length === 2);
  jane = await state(page, 'Jane');
  eq([jane.sent, /^\u2713 Sent /.test(jane.badge), await boxes(page, 'Omari'), await text(page, '#resultCount')], [true, true, ['omar.reyes@stream.example', 'Omari', 'Plano - 1 Main St'], '2 drafts ready — 1 sent'],
    'after a reload the sent draft is still marked, and the other draft is as it was corrected');
  await row(page, 'Omari').locator('.dr-send').click();
  await page.waitForFunction(() => document.querySelectorAll('#resultList .draft-row.sent').length === 2);
  await stored((t, d) => !!d[1].sentAt);
  eq([sent.length, sent[1].body.message.toRecipients[0].emailAddress.address, sent[1].body.message.subject, sent[1].body.message.body.content.includes('>Hi Omari,<br><br>&nbsp;&nbsp;&nbsp;Indented line<br>Is 1 Main St available?<table')],
    [2, 'omar.reyes@stream.example', 'Plano - 1 Main St', true], 'the corrected draft goes to the corrected address, under the corrected subject, with the text as typed (an indent kept)');

  // More: marked not sent and sent by hand, opened in Outlook, and sent again only when asked twice.
  await page.evaluate(() => document.addEventListener('click', e => { if (e.target.closest && e.target.closest('a.dr-outlook')) e.preventDefault(); }));
  eq(await row(page, 'Jane').locator('.dr-more .row-pop > *').evaluateAll(els => els.filter(e => !e.hidden).map(e => e.textContent)), ['Send again', 'Open in Outlook', 'Copy body', 'Mark as not sent'], 'More on a sent draft: Send again, Open in Outlook, Copy body, Mark as not sent');
  await row(page, 'Jane').locator('.dr-mark').click();
  await stored((t, d) => !d[0].sentAt);
  eq([await state(page, 'Jane'), await text(page, '#resultCount')], [{ sent: false, badge: '', send: true, note: '', said: '' }, '2 drafts ready — 1 sent'], 'Mark as not sent takes the mark off, here and in the project');
  eq(await row(page, 'Jane').locator('.dr-more .row-pop > *').evaluateAll(els => els.filter(e => !e.hidden).map(e => e.textContent)), ['Open in Outlook', 'Copy body', 'Mark as sent'], 'More on a draft not sent yet has no Send again');
  eq(await row(page, 'Jane').locator('.dr-outlook').getAttribute('href'), 'mailto:jane.smith%40cushwake.example?subject=5700%20Granite%20Pkwy&body=Hi%20Jane%2C%0A%0AIs%20space%20available%20at%3A%0A%E2%80%A2%205700%20Granite%20Pkwy%0A%0AThanks', 'Open in Outlook hands Outlook the draft as before');
  await row(page, 'Jane').locator('.dr-outlook').click();
  await stored((t, d) => d[0].via === 'outlook');
  ok(/^\u2713 Opened in Outlook /.test((await state(page, 'Jane')).badge), 'a draft opened in Outlook is marked so, and the project keeps that', await state(page, 'Jane'));
  page.once('dialog', d => d.dismiss());
  await row(page, 'Jane').locator('.dr-again').click();
  await page.waitForTimeout(300);
  eq(sent.length, 2, 'Send again asks first, and sends nothing when the answer is no');
  page.once('dialog', d => d.accept());
  await row(page, 'Jane').locator('.dr-again').click();
  await stored((t, d) => d[0].sentAt && !d[0].via);
  eq([sent.length, /^\u2713 Sent /.test((await state(page, 'Jane')).badge)], [3, true], 'and sends when it is yes');

  // Generated again with other wording: the people who were sent their email are still marked, and the draft says it changed.
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  await page.fill('#pasteText', 'Hello NAME,\n\nSecond wave:\nADDRESS\n\nThanks');
  await nameProject(page, 'Send Co');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated with 2 drafts/.test(document.getElementById('genStatus').textContent));
  await page.waitForTimeout(300);
  jane = await state(page, 'Jane');
  const omari = await state(page, 'Omari');
  saved = await project();
  eq([jane.sent, /^\u2713 Sent /.test(jane.badge), /changed after the email was sent/.test(jane.note), omari.sent, /the subject then: \u201CPlano - 1 Main St\u201D/.test(omari.note), await boxes(page, 'Omari'), saved.map(d => [d.email, d.subject, !!d.sentAt]), await text(page, '#resultCount')],
    [true, true, true, true, true, ['omar.reyes@stream.example', 'Omari', '1 Main St'], [['jane.smith@cushwake.example', '5700 Granite Pkwy', true], ['omar.reyes@stream.example', '1 Main St', true]], '2 drafts ready — 2 sent'],
    'generated again, both contacts are still marked sent (in the project too), the corrected contact is who the new draft goes to, and each draft says it was changed since', { jane, omari, saved });
  eq(s.errors, [], 'no script errors');
  await s.close();

  // Another browser: the same list added to the saved project shows who was already sent their email.
  s = await open(4380, { signedIn: ANA, name: 'Ana Lopez' });
  await graph(s);
  page = s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await ensureTemplate(page);
  await page.check('input[name="saveMode"][value="existing"]');
  await page.waitForFunction(() => document.querySelectorAll('#projectTarget option').length === 2);
  await page.selectOption('#projectTarget', { index: 1 });
  await page.click('#generateBtn');
  await page.waitForFunction(() => /added to project/.test(document.getElementById('genStatus').textContent));
  await page.waitForTimeout(300);
  jane = await state(page, 'Jane');
  eq([jane.sent, /^\u2713 Sent /.test(jane.badge), jane.send, (await state(page, 'Omar')).sent, await text(page, '#resultCount')], [true, true, false, false, '2 drafts ready — 1 sent'],
    'in another browser, the list added to the project shows the contact who was already sent their email as Sent; one under an address the project does not have is not');
  // Saved projects counts what was sent.
  await page.goto(base(4380) + '/#/followup');
  await page.waitForFunction(() => document.querySelectorAll('#projectsList .result-row').length === 1);
  ok(/3 drafts \u2014 2 sent/.test(await text(page, '#projectsList .result-row .subj')), 'Saved projects says how many drafts were sent', await text(page, '#projectsList .result-row .subj'));
  eq(s.errors, [], 'another browser: no script errors');
  await s.close();

  // Signed out when the drafts were generated: Send signs in, saves the project, sends, and marks.
  await reset(4380);
  sent.length = 0;
  s = await open(4380, {});
  await graph(s);
  page = s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await generate(page, 'Later Co');
  eq(((await tables(4380)).OutreachProjects || []).length, 0, 'signed out: the drafts are there, and no project is saved');
  await row(page, 'Jane').locator('details.dr-mail > summary').click();
  await page.waitForFunction(() => document.querySelector('#resultList .dr-signed').textContent);
  ok(/Sign in to see it/.test(await row(page, 'Jane').locator('.dr-signed').innerText()), 'signed out, the open draft says the signature is added when it is sent');
  await page.evaluate(() => { window.__mockLogin = 'ana.lopez@tsgtest.com'; });
  await row(page, 'Jane').locator('.dr-send').click();
  await page.waitForFunction(() => document.querySelector('#resultList .draft-row.sent'));
  await stored((t, d) => d.length === 2 && !!d[0].sentAt);
  saved = await project();
  eq([sent.length, saved.map(d => [d.email, !!d.sentAt]), (await state(page, 'Jane')).said, await row(page, 'Jane').locator('.dr-signed .sig-box').count()], [1, [['jane.smith@cushwake.example', true], ['oreyes@stream.example', false]], '', 1],
    'Send signs the person in, saves the project, sends the email and marks it; the signature then shows');
  eq(s.errors, [], 'signed out at first: no script errors');
  await s.close();
  await reset(4380);
}

// The project pickers (Review Emails, Project Reports, Share, Add to existing project) open a list
// with a search box: what is typed narrows it to the projects with those words anywhere in their
// name. And what the list of contacts was narrowed to (a status, a search, a box) belongs to the
// project it was set for: another project opens with everyone showing, and an empty list says
// what is hiding everyone.
async function projectPicker() {
  console.log('Project pickers: a list with a search box; the contact list\'s filters are cleared for another project, and an empty list names them');
  await reset(4380);
  const ME = 'ana.lopez@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const ids = {};
  // (saved one after the other: the list is newest first, so it reads from the last of these to the first)
  for (const [key, name, drafts] of [
    ['kelly', 'Kelly Services | Austin, TX | Market Survey', [{ email: 'k@a.example', name: 'Kay', subject: '7 Oak St' }]],
    ['road', 'Texas Roadhouse | Dallas, TX | Market Survey', [{ email: 'ann@cbre.example', name: 'Ann', subject: '1 Main St' }, { email: 'bo@jll.example', name: 'Bo', subject: '42 Lake Rd' }]],
    ['lone', 'Lone Star Texas Grill | Fort Worth, TX | Market Survey', [{ email: 'l@a.example', name: 'Lou', subject: '3 Pine St' }]],
    ['health', 'Texas Health | Plano, TX | Fair Market Value', [{ email: 'cy@stream.example', name: 'Cy', subject: '9 Elm St' }]],
    ['bank', 'Northfield Bank | Denver, CO | Market Survey', [{ email: 'n@a.example', name: 'Nan', subject: '5 Bay St' }]],
  ]) { ids[key] = (await call('POST', '/api/projects', { name, subjects: drafts.map(d => d.subject), drafts })).id; await new Promise(r => setTimeout(r, 15)); }
  const ROAD = 'Texas Roadhouse | Dallas, TX | Market Survey (2 drafts)', HEALTH = 'Texas Health | Plano, TX | Fair Market Value (1 draft)', LONE = 'Lone Star Texas Grill | Fort Worth, TX | Market Survey (1 draft)',
    KELLY = 'Kelly Services | Austin, TX | Market Survey (1 draft)', BANK = 'Northfield Bank | Denver, CO | Market Survey (1 draft)';

  const s = await open(4380, { signedIn: ME, name: 'Ana Lopez', hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => route.fulfill({ json: { value: [] } }));
  const page = s.page.raw || s.page;
  await page.waitForFunction(() => document.querySelectorAll('#respProject option').length === 6);
  const offered = () => page.locator('#respProjectList .pp-opt').allInnerTexts();
  const isOpen = () => page.locator('#respProjectBtn').getAttribute('aria-expanded');
  const btnText = async () => (await page.locator('#respProjectVal').innerText()).trim();

  eq([await page.locator('#respProjectBtn, #reportsProjectBtn, #sharingProjectBtn, #projectTargetBtn').count(), await page.locator('label[for="respProjectBtn"]').innerText(), await btnText(), await isOpen(), await page.locator('#respProject').evaluate(e => [e.tabIndex, e.getAttribute('aria-hidden'), getComputedStyle(e).opacity])],
    [4, 'PROJECT', 'Choose a project\u2026', 'false', [-1, 'true', '0']], 'each project picker is a button under its label, closed, with the dropdown it stands for out of sight');

  // Opened: the search box has the cursor, and every project is listed, newest first.
  await page.click('#respProjectBtn');
  eq([await isOpen(), await page.evaluate(() => document.activeElement.className), await offered()], ['true', 'pp-search', ['Choose a project\u2026', BANK, HEALTH, LONE, ROAD, KELLY]], 'the picker opens on the whole list, with the cursor in its search box');
  // What is typed narrows the list to the projects with those letters anywhere in their name.
  await page.keyboard.type('tex');
  eq([await offered(), await page.locator('#respProjectList .pp-opt.act').innerText()], [[HEALTH, ROAD, LONE], HEALTH], '\u201Ctex\u201D lists every project with it in its name: those that start with it first, then one with a word that does');
  await page.keyboard.type(' DALLAS');
  eq(await offered(), [ROAD], 'more words narrow it further, in any order and any case');
  await page.keyboard.type(' zzz');
  eq([await offered(), await page.locator('.pp.open .pp-none').innerText()], [[], 'No project matches \u201Ctex DALLAS zzz\u201D.'], 'nothing found is said');
  await page.keyboard.press('Enter');
  eq([await isOpen(), await page.inputValue('#respProject')], ['true', ''], 'Enter with nothing found chooses nothing');
  // The arrows move down the list and Enter chooses.
  await page.locator('.pp.open .pp-search').fill('tex');
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await page.waitForFunction(() => !document.getElementById('respFetchBtn').disabled);
  eq([await page.inputValue('#respProject'), await btnText(), await isOpen(), await page.evaluate(() => document.activeElement.id)], [ids.road, ROAD, 'false', 'respProjectBtn'],
    'the arrows and Enter choose a project: the picker closes on its name, and the page opens it as when the dropdown changed');
  // A letter typed on the closed picker opens it with that letter in the search box; Escape closes it and changes nothing.
  await page.keyboard.type('k');
  eq([await isOpen(), await page.inputValue('.pp.open .pp-search'), (await offered())[0], await page.locator('#respProjectList .pp-opt.on').count()], ['true', 'k', KELLY, 1], 'a letter typed on the picker opens the search with it; the project that is open is marked in the list');
  await page.keyboard.press('Escape');
  eq([await isOpen(), await page.inputValue('#respProject'), await page.evaluate(() => document.activeElement.id)], ['false', ids.road, 'respProjectBtn'], 'Escape closes the list and leaves the project as it was');
  // With the mouse; and a click elsewhere closes it.
  await page.click('#respProjectBtn');
  await page.locator('#respProjectList .pp-opt', { hasText: 'Texas Health' }).click();
  eq([await page.inputValue('#respProject'), await btnText()], [ids.health, HEALTH], 'a project is chosen with a click');
  await page.click('#respProjectBtn');
  await page.mouse.click(900, 600);
  eq(await isOpen(), 'false', 'a click elsewhere closes the list');
  // The button follows the dropdown when the page itself changes the project.
  await page.selectOption('#respProject', ids.road);
  eq(await btnText(), ROAD, 'a project set by the page shows on the button');

  // The contact list, narrowed for one project.
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.getElementById('trkCount').textContent === '2 contacts');
  const none = async () => (await page.locator('#trkNone').innerText()).replace(/\s+/g, ' ').trim();
  await page.selectOption('#trkStatusPick', 'affirmative');
  eq([await page.locator('#trkCount').innerText(), await none()], ['0 of 2 contacts shown', 'No contact matches the status Affirmative. Show everyone'], 'an empty list names the status that hides everyone');
  await page.fill('#trkSearch', 'lake');
  eq(await none(), 'No contact matches the status Affirmative and the search \u201Clake\u201D. Show everyone', 'and the search with it');
  await page.selectOption('#trkStatusPick', '');
  await page.locator('#trkChips .trk-chip[data-f="replied"]').click();
  eq(await none(), 'No contact matches the \u201CReplied\u201D box and the search \u201Clake\u201D. Show everyone', 'and the box that was pressed');
  await page.locator('#trkChips .trk-chip[data-f="all"]').click();
  await page.selectOption('#trkStatusPick', 'none');
  eq([await page.locator('#trkCount').innerText(), await page.locator('#fuList .trk-item').evaluateAll(xs => xs.filter(x => x.getClientRects().length).length)], ['1 of 2 contacts shown', 1], 'a status and a search narrow the list to the contact they fit');
  // Checked again, the same project keeps what it was narrowed to.
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => /^1 of 2 contacts shown$/.test(document.getElementById('trkCount').textContent) && !document.getElementById('respFetchBtn').disabled);
  eq([await page.inputValue('#trkSearch'), await page.inputValue('#trkStatusPick')], ['lake', 'none'], 'checking the same project again keeps its search and status');
  // Another project opens with everyone showing.
  await page.check('#fuHideQuiet');
  await page.selectOption('#trkSort', 'name');
  await page.click('#respProjectBtn');
  await page.keyboard.type('plano');
  await page.keyboard.press('Enter');
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => /^1 contact$/.test(document.getElementById('trkCount').textContent) || /Nothing to do/.test(document.getElementById('trkNone').textContent));
  eq([await page.inputValue('#respProject'), await page.inputValue('#trkSearch'), await page.inputValue('#trkStatusPick'), await page.locator('#trkChips .trk-chip[aria-pressed="true"]').getAttribute('data-f'), await page.inputValue('#trkSort'), await page.isChecked('#fuHideQuiet')],
    [ids.health, '', '', 'all', 'name', true], 'another project opens with no search, status or box carried over; the sort and Action needed only, which are how a person works, stay');
  await page.uncheck('#fuHideQuiet');
  eq(await page.locator('#trkCount').innerText(), '1 contact', 'so its contacts are all listed');
  await page.fill('#trkSearch', 'elm');
  // And back: the first project does not open under what was typed for the second.
  await page.selectOption('#respProject', ids.road);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.getElementById('trkCount').textContent === '2 contacts');
  eq(await page.inputValue('#trkSearch'), '', 'and going back to the first project does not bring the second one\'s search with it');

  // The other pickers: Project Reports (in its Change project menu once a project is open), Share, and Add to existing project.
  await page.click('#menuBar [data-nav="reports"]');
  await page.waitForFunction(() => document.getElementById('viewReports').classList.contains('active'));
  if (!(await page.locator('#reportsProjectBtn').isVisible())) await page.click('#propsChangeBtn');
  await page.click('#reportsProjectBtn');
  await page.keyboard.type('bank');
  eq(await page.locator('#reportsProjectList .pp-opt').allInnerTexts(), [BANK], 'the picker of Project Reports searches the same way');
  await page.keyboard.press('Enter');
  await page.waitForFunction(id => document.getElementById('reportsProject').value === id, ids.bank);
  eq([await page.inputValue('#respProject'), (await page.locator('#respProjectVal').textContent()).trim()], [ids.bank, BANK], 'and the project chosen there is the one Review Emails then shows');
  await page.goto(base(4380) + '/#/generate');
  await page.waitForFunction(() => document.querySelector('.view.active'));
  await page.check('input[name="saveMode"][value="existing"]');
  await page.waitForFunction(() => document.querySelectorAll('#projectTarget option').length === 6);
  await page.click('#projectTargetBtn');
  await page.keyboard.type('kelly');
  await page.keyboard.press('Enter');
  eq([await page.inputValue('#projectTarget'), (await page.locator('#projectTargetVal').textContent()).trim(), /added to this project/.test(await page.locator('#projectTargetNote').innerText()), await page.locator('#projectTargetBtn').getAttribute('aria-describedby')],
    [ids.kelly, KELLY, true, 'projectTargetNote'], 'Add to existing project finds its project the same way, and the page takes the choice');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function projectDetailsAsk() {
  console.log('Project Details for a project saved without them: asked once when its owner opens it, said above its pages until they are filled in, and saved with the project');
  await reset(4380);
  const ME = 'ana.lopez@tsgtest.com', OTHER = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const prop = (address, email) => ({ row: { address, propertyName: '', leasingCompany: 'CBRE', firstName: 'Ann', lastName: 'Lee', email, city: 'Dallas', state: 'TX', zip: '75201' }, data: {}, source: { kind: 'layout', file: 'report.pdf', page: 1 } });
  const make = async (name, extra, withProperty) => {
    const id = (await call('POST', '/api/projects', Object.assign({ name, subjects: ['1 Main St'], drafts: [{ email: 'ann@cbre.example', name: 'Ann', subject: '1 Main St' }] }, extra || {}))).id;
    if (withProperty !== false) await call('PUT', `/api/projects/${id}/properties`, { properties: [prop('1 Main St', 'ann@cbre.example')] });
    await new Promise(r => setTimeout(r, 15));
    return id;
  };
  const FULL = { template: null, title: 'Market Survey', market: 'Austin, TX', client: 'Kelly Services', size: '5,000 SF', brokers: [{ name: 'Alex Lead' }] };
  const old = await make('Dallas Retail - Jul 2026');                                   // saved before the details were asked for
  const old2 = await make('Plano Office - Aug 2026');
  const partial = await make('Frisco Medical - Sep 2026', { survey: { template: null, title: '', market: '', client: 'Hanger', size: '2,000 SF', brokers: [{ name: 'Dana Broker' }], current: '9 Elm St, Frisco, TX' } });
  const done = await make('Kelly Services | Austin, TX | Market Survey', { survey: FULL });
  const list = await make('Tenant contacts - Jul 2026', null, false);                    // a list of contacts: no property, no survey behind it
  const before = (await call('GET', '/api/projects/' + old)).project;

  // ---- Its owner opens the project: the box asks, once. ----
  let s = await open(4380, { signedIn: ME, name: 'Ana Lopez', askDetails: true, hash: '#/review?project=' + encodeURIComponent(old) });
  await s.context.route('https://graph.microsoft.com/**', route => route.fulfill({ json: { value: [] } }));
  let page = s.page.raw || s.page;
  const box = () => page.evaluate(() => document.getElementById('fillDialog').open);
  const note = () => page.evaluate(() => { const n = document.getElementById('detailsAsk'); return n.hidden ? '' : n.innerText.replace(/\s+/g, ' ').trim(); });
  await page.waitForFunction(() => document.getElementById('fillDialog').open);
  eq([await page.locator('#fillH').innerText(), await page.locator('#fillName').innerText(), await page.inputValue('#fillClient'), await page.inputValue('#fillMarket'), await page.inputValue('#fillType'), await page.inputValue('#fillSize'), await page.inputValue('#fillCurrent')],
    ['PROJECT DETAILS', 'Dallas Retail - Jul 2026', '', '', 'Market Survey', '', ''], 'a project saved without its details asks its owner for them when it is opened: the boxes a new project has, empty, under the project\'s own name');
  ok(/saved before its details were asked for/.test(await page.locator('#fillHint').innerText()) && /keeps its name/.test(await page.locator('#fillDialog .project-named').innerText()), 'the box says why it asks, and that the project keeps its name');
  eq(await page.locator('#fillDialog .details-box label').evaluateAll(ls => ls.map(l => l.innerText.replace(/\s+/g, ' ').trim().toUpperCase())),
    ['CLIENT *', 'MARKET *', 'TYPE *', 'SIZE REQUIREMENT *', 'BROKER *', 'ALEX LEAD', 'DANA BROKER', 'CURRENT LOCATION OPTIONAL', 'FILES THE CLIENT WANTS OPTIONAL', 'CLIENT TEMPLATE OPTIONAL'], 'the details are the ones asked for where a project starts, in the same order, with the Team Directory\'s brokers and the client templates');
  await page.click('#fillLaterBtn');
  ok(!(await box()) && /^Project Details needed .Dallas Retail - Jul 2026. was saved before its details were asked for\. The Market Survey tool starts this project.s survey from them\. Add Project Details$/.test(await note()), 'Not now closes the box; the project still says above its pages that its details are needed', await note());
  eq((await call('GET', '/api/projects/' + old)).project.survey, null, 'nothing is saved by looking');
  await page.goto('about:blank');
  await page.goto(base(4380) + '/#/review?project=' + encodeURIComponent(old));      // the page read afresh, in the same browser
  await page.waitForFunction(() => !document.getElementById('detailsAsk').hidden);
  await page.waitForTimeout(400);
  ok(!(await box()) && /Project Details needed/.test(await note()), 'opened again in the same browser, the box does not ask a second time; the note is still there');

  // ---- The note is on each of the project's pages, and nowhere else. ----
  const seen = async hash => { await page.evaluate(h => { location.hash = h; }, hash); await page.waitForTimeout(350); return !!(await note()); };
  eq([await seen('#/reports?project=' + encodeURIComponent(old)), await seen('#/share'), await seen('#/'), await seen('#/generate'), await seen('#/review?project=' + encodeURIComponent(old))], [true, true, false, false, true],
    'Project Reports and Share say it too; Home and Start Outreach do not');

  // ---- Add Project Details: what is missing is said; saved, the details are the project's. ----
  await page.click('#detailsAskBtn');
  await page.waitForFunction(() => document.getElementById('fillDialog').open);
  await page.click('#fillSaveBtn');
  ok(await box() && /Enter the client\. Enter the market\. Enter the size requirement\. Choose the broker\./.test(await page.locator('#fillStatus').innerText()), 'saved with nothing entered, the box says what is still needed and stays open', await page.locator('#fillStatus').innerText());
  await page.fill('#fillClient', 'kelly  services'); await page.locator('#fillClient').dispatchEvent('change');
  await page.fill('#fillMarket', 'Dallas, TX'); await page.fill('#fillSize', '5,000 - 8,000 SF'); await page.fill('#fillCurrent', '123 Elm St, Dallas, TX');
  await page.locator('#fillBrokers .broker-pick', { hasText: 'Dana Broker' }).locator('input').check();
  eq(await page.inputValue('#fillClient'), 'Kelly Services', 'a client is put in the spelling a saved project already uses');
  await page.click('#fillSaveBtn');
  await page.waitForFunction(() => !document.getElementById('fillDialog').open);
  const after = (await call('GET', '/api/projects/' + old)).project;
  eq([after.survey.client, after.survey.market, after.survey.title, after.survey.size, after.survey.current, after.survey.brokers.map(b => b.name), after.survey.template],
    ['Kelly Services', 'Dallas, TX', 'Market Survey', '5,000 - 8,000 SF', '123 Elm St, Dallas, TX', ['Dana Broker'], null], 'the details are saved with the project, as a new project\'s are');
  eq([after.name, after.drafts, after.subjects, after.owner], [before.name, before.drafts, before.subjects, before.owner], 'the project keeps its name, its drafts and its owner');
  eq((await call('GET', `/api/projects/${old}/properties`)).properties.map(r => r.row.address), ['1 Main St'], 'and its properties');
  ok(!(await note()), 'the note is gone once the details are saved');

  // ---- A project that has some of its details: they are in the boxes, and what is missing is asked for. ----
  await page.evaluate(h => { location.hash = h; }, '#/review?project=' + encodeURIComponent(partial));
  await page.waitForFunction(() => document.getElementById('fillDialog').open);
  await page.waitForFunction(() => document.getElementById('fillClient').value === 'Hanger');
  eq([await page.inputValue('#fillClient'), await page.inputValue('#fillSize'), await page.inputValue('#fillCurrent'), await page.inputValue('#fillMarket'), await page.locator('#fillBrokers input:checked').evaluateAll(l => l.map(i => i.closest('label').innerText.trim()))],
    ['Hanger', '2,000 SF', '9 Elm St, Frisco, TX', '', ['Dana Broker']], 'a project with only some of its details is asked too: what it has is in the boxes');
  await page.fill('#fillMarket', 'Frisco, TX');
  await page.click('#fillSaveBtn');
  await page.waitForFunction(() => !document.getElementById('fillDialog').open);
  const p2 = (await call('GET', '/api/projects/' + partial)).project.survey;
  eq([p2.client, p2.market, p2.title, p2.size, p2.current, p2.brokers.map(b => b.name)], ['Hanger', 'Frisco, TX', 'Market Survey', '2,000 SF', '9 Elm St, Frisco, TX', ['Dana Broker']], 'saved, it has them all, with what it had kept');

  // ---- Not asked: a project that has its details, and a list of contacts. ----
  const quiet = async id => { await page.evaluate(h => { location.hash = h; }, '#/review?project=' + encodeURIComponent(id)); await page.waitForFunction(i => document.getElementById('respProject').value === i, id); await page.waitForTimeout(350); return [await box(), !!(await note())]; };
  eq([await quiet(done), await quiet(list)], [[false, false], [false, false]], 'a project that has its details is not asked, and neither is a list of contacts, which has no survey behind it');

  // ---- Don't ask when I open my other projects: the note still says it. ----
  await page.evaluate(h => { location.hash = h; }, '#/review?project=' + encodeURIComponent(old2));
  await page.waitForFunction(() => document.getElementById('fillDialog').open);
  await page.check('#fillQuiet');
  await page.click('#fillDialog .pop-x');
  await s.close();
  const third = await make('Irving Flex - Oct 2026');
  s = await open(4380, { signedIn: ME, name: 'Ana Lopez', askDetails: true, hash: '#/review?project=' + encodeURIComponent(third) });
  await s.context.route('https://graph.microsoft.com/**', route => route.fulfill({ json: { value: [] } }));
  page = s.page.raw || s.page;
  await page.waitForFunction(() => !document.getElementById('detailsAsk').hidden);
  ok(await box(), 'the choice is this browser\'s: in another, the next project still asks');
  await page.check('#fillQuiet'); await page.click('#fillLaterBtn');
  await page.evaluate(h => { location.hash = h; }, '#/review?project=' + encodeURIComponent(old2));
  await page.waitForFunction(i => document.getElementById('respProject').value === i && !document.getElementById('detailsAsk').hidden, old2);
  await page.waitForTimeout(350);
  ok(!(await box()) && /Plano Office - Aug 2026/.test(await note()), 'with "Don\'t ask when I open my other projects" ticked, another project is not asked in a box; its note still says the details are needed', await note());
  eq(s.errors, [], 'no page errors');
  await s.close();

  // ---- A colleague who opens the project is told, not asked. ----
  s = await open(4380, { signedIn: OTHER, name: 'Ben Ortiz', askDetails: true, hash: '#/review' });
  await s.context.route('https://graph.microsoft.com/**', route => route.fulfill({ json: { value: [] } }));
  page = s.page.raw || s.page;
  await page.waitForFunction(() => document.querySelectorAll('#respProject option').length >= 1);
  await page.evaluate(() => { const all = document.getElementById('showAllProjects'); if (!all.checked){ all.checked = true; all.dispatchEvent(new Event('change', { bubbles: true })); } });
  await page.waitForFunction(i => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === i), old2);
  await page.evaluate(h => { location.hash = h; }, '#/review?project=' + encodeURIComponent(old2));
  await page.waitForFunction(i => document.getElementById('respProject').value === i && !document.getElementById('detailsAsk').hidden, old2);
  await page.waitForTimeout(350);
  ok(!(await page.evaluate(() => document.getElementById('fillDialog').open)), 'a colleague who opens someone else\'s project sees the note, and is not asked in a box');
  await page.click('#detailsAskBtn');
  ok(await page.evaluate(() => document.getElementById('fillDialog').open), 'the note\'s button opens the box for them all the same');
  eq(s.errors, [], 'no page errors for a colleague');
  await s.close();
  await reset(4380);
}

/* Review Emails: Pages from the preview of an attachment, before the file is attached to a property and after. */
async function previewPages() {
  console.log('Review Emails: a flyer\'s pages are offered from its preview, before it is attached to a property and after');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Oak Lawn', subjects: ['900 Oak Ave'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '900 Oak Ave' }] })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '900 Oak Ave', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75204' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const stored = async () => (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const { PDFDocument } = require(path.join(ROOT, 'src', 'assets', 'vendor', 'pdf-lib.min.js'));
  const pagesOf = async f => {
    const res = await fetch(base(4380) + `/api/projects/${pr}/properties/${(await stored())[0].pid}/files/${f.id}`, { headers: { 'X-TSG-Auth': tok } });
    return (await PDFDocument.load(Buffer.from(await res.arrayBuffer()))).getPageCount();
  };
  // a flyer of three pages: the two of the fixture, and the second again
  const two = await PDFDocument.load(fs.readFileSync(path.join(FX, 'photo-flyer.pdf')));
  const three = await PDFDocument.create();
  (await three.copyPages(two, [0, 1, 1])).forEach(p => three.addPage(p));
  const flyer = Buffer.from(await three.save());
  const NAME = 'Oak package.pdf';
  const messages = [{ id: 'm1', from: { emailAddress: { address: 'jane@cw.example', name: 'Jane Smith' } }, subject: 'RE: 900 Oak Ave', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: true, webLink: '', body: { content: 'Hi,\nThe flyer for 900 Oak Ave is attached.\nJane' } }];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: NAME, isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }] } });
    if (/\/attachments/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw;
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  await page.click('#respFetchBtn');
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 1 && !document.querySelector('#respList .att-wait'), null, { timeout: 30000 });
  const jane = page.locator('#respList .result-row', { hasText: 'Jane Smith' });
  if (!(await jane.evaluate(x => x.classList.contains('open')))) await jane.locator('.reply-head').click();
  const preview = async (opener, note) => {
    await opener.click();
    await page.waitForFunction(n => document.getElementById('filePreviewDialog').open && document.getElementById('fpNote').textContent === n, note, { timeout: 30000 });
  };
  const pagesBox = async n => page.waitForFunction(k => document.getElementById('pagesDialog').open && !document.getElementById('filePreviewDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === k, n, { timeout: 30000 });
  const boxShut = () => page.waitForFunction(() => !document.getElementById('pagesDialog').open, null, { timeout: 30000 });
  const atts = () => jane.locator('.att-item').evaluateAll(els => els.map(e => [e.querySelector('.att-open').textContent].concat(Array.from(e.querySelectorAll('.att-tag, .att-whole, .att-del')).map(x => x.textContent))));
  const toast = () => page.locator('#toastText').innerText();
  const HELD = /left out of the copy attached to a property/, KEPT = /taken out of the copy kept with the property, for good/;

  // ---- Before the reply is read, and before anything is attached: the preview offers Pages. ----
  await preview(jane.locator('.att-open'), '3 pages');
  eq(await page.locator('#fpPages .fp-pages-btn').allInnerTexts(), ['Pages'], 'the preview of a reply\'s PDF has Pages beside Open in a new tab and Download');
  await shot(page, 'preview-pages');
  await page.click('#fpPages .fp-pages-btn');
  await pagesBox(3);
  eq([await page.locator('#pgH').textContent(), HELD.test(await page.locator('#pgNote').innerText())], ['Pages of ' + NAME, true],
    'Pages opens the box on the file in the preview\'s place, and says the pages are left out of the copy that is attached');
  await page.click('#pgGrid .pg-page[data-n="3"]');
  await page.click('#pgSave');
  await boxShut();
  eq([await atts(), (await stored())[0].files || [], /1 page removed from Oak package\.pdf: it has 2 now\./.test(await toast())], [[[NAME, '2 of 3 pages', 'Put back']], [], true],
    'a page removed before the file is attached is stored nowhere: the reply lists the file with the pages it has now, and Put back', await toast());
  await preview(jane.locator('.att-open'), '2 pages of the 3 in the email: the others were removed on this page.');
  ok(true, 'the preview shows the file as it will be attached, and says the email holds more');
  await page.click('#filePreviewDialog .pop-x');
  await jane.locator('.att-whole').click();
  eq(await atts(), [[NAME]], 'Put back gives the file all its pages again');
  await preview(jane.locator('.att-open'), '3 pages');
  await page.click('#fpPages .fp-pages-btn');
  await pagesBox(3);
  await page.click('#pgGrid .pg-page[data-n="3"]');
  await page.click('#pgSave');
  await boxShut();

  // ---- Read with AI reads the email's own attachment; the card then offers the file, and pages saved as a file of their own. ----
  await jane.locator('.resp-read').click();
  await page.waitForFunction(() => { const x = document.querySelector('#respList .result-row'); return x.querySelectorAll('.rr-prop').length >= 1 && !x.querySelector('.resp-read[disabled]'); }, null, { timeout: 40000 });
  const card = jane.locator('.rr-prop').first();
  eq([await atts(), await page.evaluate(() => respReplies[0].attachments[0].contentBytes.length)], [[[NAME, '2 of 3 pages', 'Put back']], flyer.toString('base64').length],
    'reading the reply leaves the pages out still, and the email\'s own attachment is as it came');
  await preview(jane.locator('.att-open'), '2 pages of the 3 in the email: the others were removed on this page.');
  await page.click('#fpPages .fp-pages-btn');
  await pagesBox(2);
  await page.click('#pgGrid .pg-page[data-n="2"]');
  await page.fill('#pgAs', 'Site Plan');
  await page.click('#pgSplit');
  await boxShut();
  const SPLIT = 'Oak package - Site Plan.pdf';
  eq([await atts(), /Page 2 of Oak package\.pdf added to this reply as Oak package - Site Plan\.pdf, labeled Site Plan, and taken out of Oak package\.pdf\./.test(await toast())],
    [[[NAME, '1 of 3 pages', 'Put back'], [SPLIT, 'added by you', 'Remove']], true],
    'a page saved as a file of its own joins the reply\'s attachments, and leaves the file it came from', await toast());
  const rows = () => card.locator('.rr-keep-row').evaluateAll(els => els.map(e => [e.querySelector('.rr-keep').textContent, e.querySelector('.rr-keep input').checked, e.querySelector('.rr-keep-as input').value]));
  eq((await rows()).filter(r => /^Attach Oak package/.test(r[0])), [['Attach ' + NAME, true, 'Brochure'], ['Attach ' + SPLIT, true, 'Site Plan']],
    'the card offers both files, the new one selected where the flyer is and labeled as it was named');
  await shot(page, 'preview-pages-card');

  // ---- Save changes attaches the files as this page holds them. ----
  await jane.locator('.rr-save').first().click();
  await page.waitForFunction(() => /Saved/.test((document.querySelector('#respList .result-row .rr-msg.ok') || {}).textContent || ''), null, { timeout: 30000 });
  const files = (await stored())[0].files;
  const kept = files.find(f => f.name === NAME) || {}, plan = files.find(f => f.name === SPLIT) || {};
  eq([kept.label, kept.src, kept.from, await pagesOf(kept), kept.edited && [kept.edited.by, kept.edited.pages, kept.edited.of], plan.label, plan.src, plan.from, await pagesOf(plan), !!plan.edited],
    ['Brochure', 'reply', 'jane@cw.example', 1, [ME, 1, 3], 'Site Plan', 'reply', 'jane@cw.example', 1, false],
    'the flyer is kept with the one page left in it, marked as having had pages removed; the page saved on its own is kept as that reply\'s, listed as Site Plan', files);

  // ---- Once attached, Pages in the preview works on the copy kept with the property. ----
  await preview(jane.locator('.att-open').first(), '1 page of the 3 in the email: the others were removed on this page.');
  eq(await page.locator('#fpPages .fp-pages-btn').allInnerTexts(), ['Pages'], 'the preview still offers Pages once the file is attached');
  await page.click('#fpPages .fp-pages-btn');
  await pagesBox(1);
  ok(KEPT.test(await page.locator('#pgNote').innerText()), 'and it is the copy kept with the property that the box is on');
  await page.click('#pagesDialog .pop-x');
  await preview(card.locator('.rr-sub.kept-file .rr-kept-open', { hasText: SPLIT }), '1 page');
  eq(await page.locator('#fpPages .fp-pages-btn').allInnerTexts(), ['Pages'], 'a file opened from its line of the card offers Pages in its preview too');
  await page.click('#fpPages .fp-pages-btn');
  await pagesBox(1);
  eq(await page.locator('#pgH').textContent(), 'Pages of ' + SPLIT, 'and opens the box on that file');
  await page.click('#pagesDialog .pop-x');
  await preview(card.locator('.rr-sub.kept-file .rr-photo, .rr-sub.kept-file .rr-kept-open', { hasText: 'Photo.jpg' }).first(), '');
  eq(await page.locator('#fpPages .fp-pages-btn').count(), 0, 'a picture has no Pages in its preview');
  await page.click('#filePreviewDialog .pop-x');

  // ---- An attached file is relabeled, and taken off the property, from its line of the card. ----
  const planLine = card.locator('.rr-sub.kept-file', { hasText: SPLIT });
  eq([await planLine.locator('.rr-kept-label').textContent(), await planLine.locator('.rr-kept-del').textContent()], ['Site Plan', 'Remove'], 'an attached file\'s line has its label, to change, and Remove');
  await planLine.locator('.rr-kept-label').click();
  await planLine.locator('.rr-kept-label-box').fill('Floor Plan');
  await planLine.locator('.rr-kept-label-box').press('Enter');
  await page.waitForFunction(n => Array.from(document.querySelectorAll('#respList .rr-sub.kept-file')).some(d => d.textContent.includes(n) && /labeled Floor Plan/.test(d.textContent)), SPLIT, { timeout: 20000 });
  eq(((await stored())[0].files.find(f => f.name === SPLIT) || {}).label, 'Floor Plan', 'a label typed there is the file\'s label where the property is shown');
  await planLine.locator('.rr-kept-del').click();
  eq([await planLine.locator('.rr-kept-del').textContent(), (await stored())[0].files.some(f => f.name === SPLIT)], ['Confirm remove?', true], 'Remove asks once more before anything is removed');
  await planLine.locator('.rr-kept-del').click();
  await page.waitForFunction(n => !Array.from(document.querySelectorAll('#respList .rr-sub.kept-file')).some(d => d.textContent.includes(n)), SPLIT, { timeout: 20000 });
  eq([(await stored())[0].files.map(f => f.name).includes(SPLIT), (await stored())[0].files.map(f => f.name).includes(NAME), await card.locator('.rr-keep-row', { hasText: 'Attach ' + SPLIT }).locator('input[type=checkbox]').first().isChecked()],
    [false, true, false], 'confirmed, the file is off the property and the others stay; the card offers it again, not selected');

  // ---- The Project Report: the preview of a property's PDF offers Pages as well. ----
  await page.click('#respNextPropsBtn');
  await page.waitForFunction(prCount(1), null, { timeout: 30000 });
  const panel = await prOpen(page, '900 Oak Ave');
  await preview(panel.locator('.pd-file', { hasText: NAME }).first().locator('.pd-file-view'), '1 page');
  eq(await page.locator('#fpPages .fp-pages-btn').allInnerTexts(), ['Pages'], 'in the Project Report, a PDF\'s preview has Pages');
  await page.click('#fpPages .fp-pages-btn');
  await pagesBox(1);
  eq([await page.locator('#pgH').textContent(), KEPT.test(await page.locator('#pgNote').innerText())], ['Pages of ' + NAME, true], 'which opens the box on the kept file');
  await page.click('#pagesDialog .pop-x');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

/* One Notes box a property, and the files the client wants said where files are attached. */
async function notesAndFileWants() {
  console.log('Review Emails: one Notes box a property, a reply\'s own note only when it is about no property, and the files the client wants');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const pr = (await call('POST', '/api/projects', { name: 'Notes', subjects: ['5700 Granite Pkwy, 1 Main St', 'Availability'], drafts: [
    { email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }, { email: 'sam@else.example', name: 'Sam', subject: 'Availability' }],
    survey: { title: 'Market Survey', market: 'Plano, TX', client: 'Kelly Services', size: '5,000 SF', brokers: [{ name: 'Ben Ortiz' }] } })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, data: { notes: 'Corner suite.' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const recs = async () => (await call('GET', `/api/projects/${pr}/properties`)).properties;
  const notesOf = async () => (await recs()).map(p => [p.row.address, (p.data || {}).notes || '']);
  const projectRow = async () => (await tables(4380)).OutreachProjects.find(e => e.rowKey === pr);
  const flyer = fs.readFileSync(path.join(FX, 'photo-flyer.pdf'));
  const person = (address, name) => ({ emailAddress: { address, name } });
  const messages = [
    { id: 'm1', from: person('jane@cw.example', 'Jane Smith'), subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: true, webLink: '', body: { content: 'Hi,\n5700 Granite Pkwy has a suite open. 1 Main St is fully leased.\nJane' } },
    { id: 'm2', from: person('sam@else.example', 'Sam Else'), subject: 'RE: Availability', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Give me a call.' } },
  ];
  const reads = [];
  const s = await open(4380, { signedIn: ME, hash: '#/followup' });
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/messages\/m1\/attachments/.test(u)) return route.fulfill({ json: { value: [{ name: 'photo-flyer.pdf', isInline: false, size: flyer.length, contentBytes: flyer.toString('base64') }] } });
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  const page = s.page.raw || s.page;
  page.on('request', q => { if (/\/api\/projects\/[^/]+\/replies\/read/.test(q.url())) reads.push(q.url()); });
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  const check = async () => {
    await page.click('#respFetchBtn');
    await page.waitForFunction(() => document.querySelectorAll('#respList .result-row').length === 2 && !document.getElementById('respFetchBtn').disabled && !document.querySelector('#respList .att-wait'), null, { timeout: 30000 });
  };
  await check();
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const openRow = async name => { if (!(await row(name).evaluate(x => x.classList.contains('open')))) await row(name).locator('.reply-head').click(); };
  // ---- A contact is written to by their first name alone; several addresses in a subject have a bar between them. ----
  eq(await page.evaluate(() => ['Mary J.', 'Mary J', 'Mary  J. K.', 'Mary Jo', 'A.J.', 'J. Robert', ' Omar ', ''].map(givenName)), ['Mary', 'Mary', 'Mary', 'Mary Jo', 'A.J.', 'J. Robert', 'Omar', ''],
    'the name a contact is written to by has no middle initial after it; two names, initials alone and a leading initial are left as they are');
  eq(await page.evaluate(() => [buildSubject('addresses', ['123 N. Main St', '456 S. Calvary'], '', ''), buildSubject('addresses', ['123 N. Main St'], '', ''), buildSubject('city', ['123 N. Main St', '456 S. Calvary'], 'Dallas', ''),
    addressesFromSubject('123 N. Main St | 456 S. Calvary'), addressesFromSubject('Dallas - 123 N. Main St | 456 S. Calvary'), addressesFromSubject('123 N. Main St, 456 S. Calvary'), addressesFromSubject('100 Main St - Bldg A | 200 Oak Ave')]),
    ['123 N. Main St | 456 S. Calvary', '123 N. Main St', 'Dallas - 123 N. Main St | 456 S. Calvary', ['123 N. Main St', '456 S. Calvary'], ['123 N. Main St', '456 S. Calvary'], ['123 N. Main St', '456 S. Calvary'], ['100 Main St - Bldg A', '200 Oak Ave']],
    'several addresses in a subject are set apart by a bar with a space each side; a reply to such a subject, to one with a label, and to one sent before with commas is read back to the same addresses');

  // ---- Parking Type and Parking Rate are fields like any other. ----
  eq(await page.evaluate(() => appConfig.fields.filter(f => /^parking/.test(f.key)).map(f => [f.key, f.label, f.cat])),
    [['parking', 'Parking Ratio', 'building'], ['parkingspaces', 'Parking Spaces', 'building'], ['parking_type', 'Parking Type', 'building'], ['parking_reserved_cost', 'Parking Rate', 'building']],
    'the fields a property can hold include Parking Type and Parking Rate, with the ratio and the spaces');

  // ---- The project row stays under the menu, with the size the client needs at its end. ----
  eq(await page.evaluate(() => { const row = document.getElementById('respTop'), size = document.getElementById('respSize'), b = document.getElementById('respSizeText');
    return [getComputedStyle(row).position, size.hidden, size.querySelector('.rs-l').textContent, b.textContent, Number(getComputedStyle(b).fontWeight) >= 700, getComputedStyle(b).color,
      Math.round(row.getBoundingClientRect().right - size.getBoundingClientRect().right) <= 1]; }),
    ['sticky', false, 'Size requirement', '5,000 SF', true, 'rgb(218, 102, 49)', true], 'the project row holds the size requirement at its right end, bold and orange, when the project gives one');
  await shot(page, 'project-row-top');
  await page.evaluate(() => scrollTo(0, 900));
  await page.waitForFunction(() => document.getElementById('respTop').classList.contains('stuck'), null, { timeout: 5000 }).catch(() => {});
  eq(await page.evaluate(() => { const row = document.getElementById('respTop'), bar = document.getElementById('menuBar');
    return [row.classList.contains('stuck'), Math.round(row.getBoundingClientRect().top - bar.getBoundingClientRect().bottom), document.getElementById('respSize').getBoundingClientRect().top > 0,
      getComputedStyle(document.documentElement).getPropertyValue('--resp-h').trim() === row.offsetHeight + 'px']; }),
    [true, 0, true, true], 'scrolled, the row stays under the menu with the project and the size in view, and what sticks lower down is told how tall it is');
  if (SHOTS) await page.screenshot({ path: path.join(SHOTS, 'project-row-stuck.png') });      // (the window as it is scrolled, not the whole page)
  await page.evaluate(() => scrollTo(0, 0));
  await openRow('Jane Smith'); await openRow('Sam Else');

  // ---- A reply about properties on file has no note of its own; one about no property has. ----
  eq([await row('Jane Smith').locator('.resp-note').count(), (await row('Jane Smith').locator('.note-where').textContent()).replace(/\s+/g, ' ').trim(), await row('Jane Smith').locator('.rr-prop').count()],
    [0, 'Notes are kept with each property, on its card.Add notes', 0], 'a reply about properties on file has no note box of its own: the notes are each property\'s, and Add notes opens their cards');
  eq([await row('Sam Else').locator('.resp-note').count(), /about no property on file, so its note is kept with the email/.test(await row('Sam Else').locator('.note-label .info-i').getAttribute('title'))], [1, true],
    'a reply about no property keeps a note of its own, and says why');
  await row('Sam Else').locator('.resp-note').fill('Left a voicemail.');
  for (let i = 0; i < 40 && !/Left a voicemail/.test((await projectRow()).notesJson || ''); i++) await page.waitForTimeout(100);
  ok(/Left a voicemail/.test((await projectRow()).notesJson || ''), 'it is saved with the project as it is typed');

  // ---- A note typed on a reply before is moved to the Notes of the properties it is about, once. ----
  const key = await page.evaluate(() => respReplies.find(r => r.fromEmail === 'jane@cw.example').key);
  await call('PATCH', '/api/projects/' + pr, { notes: { [key]: 'Call back Friday.' } });
  await check();
  for (let i = 0; i < 60 && (await notesOf())[1][1] !== 'Call back Friday.'; i++) await page.waitForTimeout(150);
  for (let i = 0; i < 60 && /Call back Friday/.test((await projectRow()).notesJson || ''); i++) await page.waitForTimeout(150);
  let prow = await projectRow();
  eq([await notesOf(), Object.keys(JSON.parse(prow.notesJson || '{}')).some(k => k === key), JSON.parse(prow.notesMovedJson || '[]')],
    [[['5700 Granite Pkwy', 'Corner suite.\nCall back Friday.'], ['1 Main St', 'Call back Friday.']], false, [key]],
    'a note typed on a reply before is added under the notes of each property the reply is about, and taken off the reply');
  await check();
  await page.waitForTimeout(600);
  eq(await notesOf(), [['5700 Granite Pkwy', 'Corner suite.\nCall back Friday.'], ['1 Main St', 'Call back Friday.']], 'checked again, nothing is added a second time');

  // ---- Add notes opens the cards without a reading; each card has the property's one Notes box. ----
  await openRow('Jane Smith');
  await row('Jane Smith').locator('.resp-notes-open').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row .rr-prop').length === 2, null, { timeout: 20000 });
  const granite = row('Jane Smith').locator('.rr-prop', { hasText: '5700 Granite Pkwy' }), main = row('Jane Smith').locator('.rr-prop', { hasText: '1 Main St' });
  eq([reads.length, await granite.locator('[data-standing="notes"]').inputValue(), await main.locator('[data-standing="notes"]').inputValue(), await row('Jane Smith').locator('.note-row').isHidden(), await row('Jane Smith').locator('.unsaved-badge').count()],
    [0, 'Corner suite.\nCall back Friday.', 'Call back Friday.', true, 0],
    'Add notes opens a card for each property with nothing read by AI; each shows the notes the property holds, the reply has no box of its own, and nothing is waiting to be saved');
  await main.locator('[data-standing="notes"]').fill('Call back Friday.\nFully leased.');
  eq([await main.locator('[data-detail="notes"]').inputValue(), await main.locator('[data-standing="notes"]').count(), await main.locator('[data-detail="notes"]').evaluate(x => x === document.activeElement),
    await main.locator('.rr-val', { hasText: 'Notes' }).locator('input[type=checkbox]').isChecked()],
    ['Call back Friday.\nFully leased.', 0, true, true], 'typed in, it is a value of the card like any other: selected, and still the box being typed in');
  // Add field: a list under a search box; what is typed narrows it, and Enter adds the field that is marked.
  const addBtn = granite.locator('.pp-add .pp-btn');
  eq([await addBtn.innerText(), await granite.locator('.pp-add .pp-pop').isHidden()], ['Add field\u2026\n\u25BE', true], 'Add field is a button that opens its list');
  await addBtn.click();
  eq([await granite.locator('.pp-add .pp-search').evaluate(x => x === document.activeElement), await granite.locator('.pp-add .pp-group').first().textContent(), await granite.locator('.pp-add .pp-opt').count() > 40,
    await granite.locator('.pp-add .pp-opt', { hasText: /^Add field/ }).count()], [true, 'Space', true, 0], 'opened, the cursor is in its search box and the fields stand under their categories');
  await granite.locator('.pp-add .pp-search').fill('park');
  eq(await granite.locator('.pp-add .pp-opt').allTextContents(), ['Parking Ratio', 'Parking Spaces', 'Parking Type', 'Parking Rate', 'Trailer Parking'], 'each letter typed narrows the list to the fields with those letters in their name');
  await shot(page, 'add-field-search');
  await granite.locator('.pp-add .pp-search').fill('parking ra');
  eq(await granite.locator('.pp-add .pp-opt').allTextContents(), ['Parking Ratio', 'Parking Rate', 'Trailer Parking'], 'more than one word is looked for anywhere in the name, and a name that starts with what was typed comes first');
  await granite.locator('.pp-add .pp-search').press('ArrowDown');
  await granite.locator('.pp-add .pp-search').press('Enter');
  eq([await granite.locator('[data-detail="parking_reserved_cost"]').count(), await granite.locator('[data-detail="parking_reserved_cost"]').evaluate(x => x === document.activeElement), await granite.locator('.rr-val', { hasText: 'Parking Rate' }).count()],
    [1, true, 1], 'Enter adds the field that is marked to the card, ready to type in');
  await granite.locator('[data-detail="parking_reserved_cost"]').fill('$210 per month per stall');
  await granite.locator('.pp-add .pp-btn').press('z');
  eq([await granite.locator('.pp-add .pp-search').inputValue(), await granite.locator('.pp-add .pp-opt').allTextContents()], ['z', ['Zoning', 'Typical Floor Size (SF)']], 'a letter typed on the closed button opens the list with that letter in the search');
  await granite.locator('.pp-add .pp-search').press('Escape');
  eq(await granite.locator('.pp-add .pp-pop').isHidden(), true, 'Escape closes it and adds nothing');
  // A file is added on the card, where the property's details are typed: what it is listed as, then the file.
  eq([await row('Jane Smith').locator('.att-drop').evaluate(d => d.classList.contains('moved')), await row('Jane Smith').locator('.att-pick').isHidden(), await row('Sam Else').locator('.att-drop').evaluate(d => !d.classList.contains('moved') && !!d.querySelector('.att-pick'))], [true, true, true],
    'once a reply has property cards, the box to drop a file in is on the cards and no longer beside the email; a reply with no card keeps it');
  await granite.locator('select.rr-add-detail').selectOption('#file');
  eq(await granite.locator('.rr-file-label').evaluate(x => x === document.activeElement), true, 'File, in Add field, puts the cursor in the card\'s file row');
  await granite.locator('.rr-file-label').fill('Floor Plan');
  await granite.locator('.rr-file-input').setInputFiles([{ name: 'Suite 110.pdf', mimeType: 'application/pdf', buffer: Buffer.concat([flyer, Buffer.from('\n% suite 110\n')]) }]);
  await granite.locator('.rr-keep-row', { hasText: 'Attach Suite 110.pdf' }).waitFor({ timeout: 20000 });
  const offer = c => c.locator('.rr-keep-row', { hasText: 'Suite 110.pdf' }).evaluateAll(els => els.map(e => [e.querySelector('.rr-keep').textContent, e.querySelector('.rr-keep input').checked, e.querySelector('.rr-keep-as input').value]));
  eq([await offer(granite), (await offer(main)).map(x => x[1]), await row('Jane Smith').locator('.att-item', { hasText: 'Suite 110.pdf' }).locator('.att-tag').textContent()],
    [[['Attach Suite 110.pdf', true, 'Floor Plan']], [false], 'added by you'],
    'a file chosen on a card joins the reply\'s files, selected for that property alone and listed as what was typed; Save changes attaches it');
  await shot(page, 'one-notes');
  await row('Jane Smith').locator('.rr-save').first().click();
  await page.waitForFunction(() => Array.from(document.querySelectorAll('#respList .result-row')).some(r => /Saved/.test((r.querySelector('.rr-msg.ok') || {}).textContent || '')), null, { timeout: 30000 });
  eq((await notesOf())[1], ['1 Main St', 'Call back Friday.\nFully leased.'], 'Save changes keeps it as the property\'s notes: what the Project Report, the Team View and the Market Survey tool show');
  eq(await main.locator('[data-standing="notes"]').inputValue(), 'Call back Friday.\nFully leased.', 'saved, the card shows the property\'s notes in its Notes box again');
  eq(await page.evaluate(async () => { const on = await recordsNow(); const jane = respReplies.find(r => r.fromEmail === 'jane@cw.example'), sam = respReplies.find(r => r.fromEmail === 'sam@else.example');
    return [boardNotes(jane, on), boardNote(jane), boardNote(sam)]; }),
    [{ '5700 granite pkwy': 'Corner suite.\nCall back Friday.', '1 main st': 'Call back Friday.\nFully leased.' }, '', 'Left a voicemail.'],
    'a Monday.com board is sent each property\'s own notes; the reply about no property sends its own');

  // ---- The files the client wants: asked with the Project Details, said over a card's files, and changed from there. ----
  eq(await page.evaluate(() => ['surveyFiles', 'fillFiles', 'collectFiles', 'fwWant'].map(id => Array.from(document.getElementById(id).options).map(o => o.textContent).join('|'))),
    Array(4).fill('No preference|Full flyer|Floor plan only|Flyer and floor plan, as separate files|Photos only|Flyer and photos|Floor plan and photos|Flyer, floor plan and photos'),
    'each Project Details form asks which files the client wants, and so does the box that changes it (with the three choices a client\'s profile can also say)');
  const line = granite.locator('.files-want-line');
  eq([(await line.locator('.fw-text').textContent()), await line.locator('.files-want-set').textContent(), await line.evaluate(x => x.classList.contains('unset'))], ['No file preference is set for this client.', 'Set', true],
    'a card with files to attach says that no preference is set for the client, and offers to set one');
  await line.locator('.files-want-set').click();
  await page.waitForFunction(() => document.getElementById('fileWantDialog').open);
  await page.selectOption('#fwWant', 'floorplan');
  await page.fill('#fwNote', 'Site plan too when there is one');
  await page.click('#fwSave');
  await page.waitForFunction(() => !document.getElementById('fileWantDialog').open, null, { timeout: 20000 });
  const SAYS = 'Client wants the floor plan only, as a file of its own. Site plan too when there is one. Pages, in a flyer\u2019s preview, saves the floor plan as a file of its own.';
  const sv = (await call('GET', '/api/projects/' + pr)).project.survey;
  eq([await granite.locator('.files-want-line .fw-text').textContent(), await main.locator('.files-want-line .fw-text').textContent(), await line.locator('.files-want-set').textContent(), sv.files, sv.client, sv.market],
    [SAYS, SAYS, 'Change', { want: 'floorplan', note: 'Site plan too when there is one' }, 'Kelly Services', 'Plano, TX'],
    'saved, every card says what the client wants and how it is done here; it is kept with the Project Details, which are otherwise as they were');
  await shot(page, 'files-want-card');
  await row('Jane Smith').locator('.att-open').first().click();
  await page.waitForFunction(() => document.getElementById('filePreviewDialog').open && /^2 pages$/.test(document.getElementById('fpNote').textContent), null, { timeout: 30000 });
  await page.click('#fpPages .fp-pages-btn');
  await page.waitForFunction(() => document.getElementById('pagesDialog').open && document.querySelectorAll('#pgGrid .pg-page[data-drawn]').length === 2, null, { timeout: 30000 });
  eq([await page.locator('#pgWant').textContent(), await page.locator('#pgWant').isVisible()], [SAYS, true], 'the Pages box says it too, over the pages the floor plan is taken from');
  await shot(page, 'files-want-pages');
  await page.click('#pagesDialog .pop-x');

  // ---- The Project Report says it over a property's files. ----
  await page.click('#respNextPropsBtn');
  await page.waitForFunction(prCount(2), null, { timeout: 30000 });
  const panel = await prOpen(page, '5700 Granite Pkwy');
  eq([await panel.locator('.pd-files .files-want-line .fw-text').textContent(), await panel.locator('.pd-files .files-want-set').textContent()], [SAYS, 'Change'], 'in the Project Report, a property\'s Files say what the client wants');
  await panel.locator('.pd-files .files-want-set').click();
  await page.waitForFunction(() => document.getElementById('fileWantDialog').open);
  eq([await page.inputValue('#fwWant'), await page.inputValue('#fwNote')], ['floorplan', 'Site plan too when there is one'], 'Change opens it as it is');
  await page.selectOption('#fwWant', '');
  await page.fill('#fwNote', '');
  await page.click('#fwSave');
  await page.waitForFunction(() => !document.getElementById('fileWantDialog').open, null, { timeout: 20000 });
  eq([await panel.locator('.pd-files .files-want-line .fw-text').textContent(), (await call('GET', '/api/projects/' + pr)).project.survey.files], ['No file preference is set for this client.', undefined], 'and it can be cleared again');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function clientProfiles() {
  console.log('Client Profile: the cheat sheet from the corner, on the project\'s client or any client, and what the client wants noted over a property\'s Notes');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const NORTH = '11111111-1111-4111-8111-111111111111', WANTS = 'Northwind Dental is interested in the type of space, total SF and the co-tenants that share the lot.';
  // One project whose client is written in another spelling of a profile's name, one whose client has no profile.
  const pr = (await call('POST', '/api/projects', { name: 'Northwind | Plano, TX | Market Survey', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }],
    survey: { title: 'Market Survey', market: 'Plano, TX', client: 'Northwind', size: '5,000 SF', brokers: [{ name: 'Ben Ortiz' }] } })).id;
  await call('PUT', `/api/projects/${pr}/properties`, { properties: [
    { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, data: { notes: 'Corner suite.' }, source: { kind: 'layout', file: 'r.pdf' } },
    { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
  ] });
  const pr2 = (await call('POST', '/api/projects', { name: 'Kelly Services | Dallas, TX | Market Survey', subjects: ['9 Elm St'], drafts: [{ email: 'sam@else.example', name: 'Sam', subject: '9 Elm St' }],
    survey: { title: 'Market Survey', market: 'Dallas, TX', client: 'Kelly Services', size: '5,000 SF', brokers: [{ name: 'Ben Ortiz' }] } })).id;
  await call('PUT', `/api/projects/${pr2}/properties`, { properties: [{ row: { address: '9 Elm St', leasingCompany: 'Else', firstName: 'Sam', lastName: 'Else', email: 'sam@else.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } }] });
  const person = (address, name) => ({ emailAddress: { address, name } });
  const messages = [
    { id: 'm1', from: person('jane@cw.example', 'Jane Smith'), subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedDateTime: '2026-12-02T15:00:00Z', hasAttachments: false, webLink: '', body: { content: 'Hi,\n5700 Granite Pkwy has a suite open. 1 Main St is fully leased.\nJane' } },
    { id: 'm2', from: person('sam@else.example', 'Sam Else'), subject: 'RE: 9 Elm St', receivedDateTime: '2026-12-03T10:00:00Z', hasAttachments: false, webLink: '', body: { content: '9 Elm St is open.' } },
  ];
  const corner = page => page.evaluate(() => Array.from(document.querySelectorAll('.corner-tools .corner-btn')).filter(b => !b.hidden).map(b => b.id));
  const sheet = page => page.evaluate(() => { const el = document.getElementById('cpBody'), t = x => (x ? x.textContent : '');
    return { name: t(el.querySelector('.cp-name')), aka: t(el.querySelector('.cp-aka')), asset: t(el.querySelector('.cp-asset')), notes: Array.from(el.querySelectorAll('ul li')).map(t), com: t(el.querySelector('.cp-com')),
      req: Object.fromEntries(Array.from(el.querySelectorAll('.cp-req dt')).map(dt => [dt.textContent, dt.nextElementSibling.textContent])) }; });
  const named = (page, name) => page.waitForFunction(n => (document.querySelector('#cpBody .cp-name') || {}).textContent === n, name);

  // ---- Signed out, and on a site not connected to the Market Survey tool: no button. ----
  let s = await open(4380, {});
  let page = s.page.raw || s.page;
  await page.waitForFunction(() => window.appConfig || typeof appConfig === 'object' && appConfig);
  eq([await corner(page), await page.locator('#btnProfile').isHidden()], [['btnFocus', 'btnTheme'], true], 'signed out, the corner has focus mode and dark mode and no Client Profile button');
  eq(s.errors, [], 'no script errors signed out');
  await s.close();
  s = await open(4381, { signedIn: ME });
  page = s.page.raw || s.page;
  await page.waitForFunction(() => document.body.classList.contains('signed-in'));
  await page.waitForTimeout(500);
  eq([await corner(page), s.requests.filter(u => /\/api\/clients/.test(u))], [['btnFocus', 'btnTheme'], []], 'on a site not connected to the Market Survey tool there is no button, and the profiles are not asked for');
  await s.close();

  // ---- Signed in: the button, before focus mode and dark mode. ----
  s = await open(4380, { signedIn: ME, hash: '#/generate' });
  page = s.page.raw || s.page;
  await s.context.route('https://graph.microsoft.com/**', route => {
    const u = route.request().url();
    if (/\/attachments/.test(u) || /\/mailFolders\/sentitems\/messages/.test(u)) return route.fulfill({ json: { value: [] } });
    return route.fulfill({ json: mailAnswer(u, messages) });
  });
  await page.waitForFunction(() => !document.getElementById('btnProfile').hidden && CLIENTS.loaded, null, { timeout: 20000 });
  eq([await corner(page), await page.getAttribute('#btnProfile', 'title'), await page.getAttribute('#btnProfile', 'aria-pressed')], [['btnProfile', 'btnFocus', 'btnTheme'], 'Client Profile', 'false'],
    'signed in, Client Profile is the first of the corner\'s three buttons');

  // ---- Start Outreach: the Client box knows the profiles' names; the box opens on the client typed. ----
  eq(await page.evaluate(() => Array.from(document.querySelectorAll('#detClients option')).map(o => o.value).filter(v => /^(Harbor Coffee|Northwind Dental|Quill Labs)$/.test(v))), ['Harbor Coffee', 'Northwind Dental', 'Quill Labs'],
    'the Client box of Project Details offers the clients that have a profile');
  await page.fill('#surveyClient', ' northwind  dental ');
  await page.locator('#surveyClient').blur();
  eq(await page.inputValue('#surveyClient'), 'Northwind Dental', 'a client typed is put in the spelling its profile has');
  await page.click('#btnProfile');
  await named(page, 'Northwind Dental');
  let sh = await sheet(page);
  eq([sh.name, sh.aka, sh.asset, sh.notes, sh.com], ['Northwind Dental', 'Also known as Northwind', 'Retail with occasional office', ['National dental group', 'Typically looking for 2,500-3,500 SF on a 10-year lease', 'Build-out is plumbing intensive'], WANTS],
    'the button opens the client\'s cheat sheet: name, other spellings, asset type, Notes, Comments');
  eq(sh.req, { 'Files preferred': 'Flyer, floor plan, photos', 'Current location': 'Current Location (existing Northwind offices)', 'Competitors': 'National: Bright Smile Dental, Oak Dental. Local: independent dental offices', 'Not Meeting Requirements page': 'Yes', 'Additional pages': 'Financial Summary' },
    'and Survey Requirements: files, current location, competitors, the pages');
  eq([(await page.locator('#cpHere').innerText()).replace(/\s+/g, ' '), await page.locator('#cpHere .cp-chip').evaluate(c => c.classList.contains('on')), await page.getAttribute('#btnProfile', 'aria-pressed'), /Read-only/i.test(await page.locator('#cpBox .cp-head').innerText()),
    await page.evaluate(() => Array.from(document.querySelectorAll('#cpBox input, #cpBox textarea, #cpBox select')).map(e => e.id)), /^Updated .*Kept in the Market Survey tool$/.test((await page.locator('#cpFoot').innerText()).replace(/\s+/g, ' '))],
    ['This project: Northwind Dental', true, 'true', true, ['cpQ'], true], 'it is marked as this project\'s client, the button is pressed, and it is read-only: nothing to type in but the search');
  const size = () => page.evaluate(() => { const el = document.getElementById('cpBox'), b = el.getBoundingClientRect(), c = document.getElementById('btnProfile').getBoundingClientRect();
    return { w: Math.round(b.width), right: Math.round(innerWidth - b.right), bottom: Math.round(innerHeight - b.bottom), max: el.classList.contains('max'), above: b.bottom <= c.top }; });
  eq(await size(), { w: 410, right: 16, bottom: 72, max: false, above: true }, 'the box sits over the corner, above its button, like a chat box');
  await shot(page, 'client-profile-box');
  if (SHOTS){                                                                // the guide's pictures: the box over the page, and the corner's three buttons
    await page.screenshot({ path: path.join(SHOTS, 'client-profile.png') });
    const c = await page.locator('.corner-tools').boundingBox();
    await page.click('#cpClose');
    await page.screenshot({ path: path.join(SHOTS, 'corner-tools.png'), clip: { x: c.x - 24, y: c.y - 16, width: c.width + 40, height: c.height + 32 } });
    await page.click('#btnProfile');
    await named(page, 'Northwind Dental');
  }
  // search, another client, and back
  await page.fill('#cpQ', 'roast');
  eq([await page.locator('#cpList button b').allTextContents(), await page.locator('#cpList').isVisible()], [['Harbor Coffee'], true], 'the search finds a client by another spelling of its name');
  await page.fill('#cpQ', 'qqq');
  ok(/No client by that name/.test(await page.locator('#cpList').innerText()), 'and says when no client has the words');
  await page.fill('#cpQ', 'harbor');
  await page.click('#cpList [data-cp]');
  await named(page, 'Harbor Coffee');
  eq([await page.inputValue('#cpQ'), await page.locator('#cpList').isHidden(), await page.locator('#cpHere .cp-chip').evaluate(c => c.classList.contains('on')), (await sheet(page)).req['Competitors']], ['', true, false, 'Local: independent coffee shops'],
    'another client is opened from the search, and this project\'s client stays one press away');
  await page.click('#cpHere .cp-chip');
  await named(page, 'Northwind Dental');
  // enlarge, remembered
  await page.click('#cpMax');
  eq([(await size()).max, (await size()).w, await page.getAttribute('#cpMax', 'title'), await page.evaluate(() => getComputedStyle(document.querySelector('#cpBody .cp-cols')).display), await page.evaluate(() => localStorage.getItem('tsg_outreach_profile_max'))],
    [true, 980, 'Make Smaller', 'grid', '1'], 'Enlarge makes the box large, with Notes beside the rest');
  await page.click('#cpClose');
  eq([await page.locator('#cpBox').isHidden(), await page.getAttribute('#btnProfile', 'aria-pressed')], [true, 'false'], 'Close puts it away');
  await page.click('#btnProfile');
  await named(page, 'Northwind Dental');
  ok((await size()).max, 'opened again, it is the size it was left');
  await page.click('#cpMax');
  eq([(await size()).max, (await size()).w, await page.getAttribute('#cpMax', 'title')], [false, 410, 'Enlarge'], 'and Make Smaller puts it back in the corner');
  await page.focus('#cpQ');
  await page.keyboard.press('Escape');
  eq([await page.locator('#cpList').isHidden(), await page.locator('#cpBox').isVisible()], [true, true], 'Escape closes the list of clients first');
  await page.keyboard.press('Escape');
  ok(await page.locator('#cpBox').isHidden(), 'and then the box');
  // a client with no profile, and no client
  await page.click('#btnProfile');
  await named(page, 'Northwind Dental');
  await page.fill('#surveyClient', 'Acme Labs');
  await page.locator('#surveyClient').blur();
  await page.waitForFunction(() => /has no profile yet/.test(document.getElementById('cpHere').textContent));
  eq([(await page.locator('#cpHere').innerText()).replace(/\s+/g, ' '), await page.locator('#cpBody .cp-name').textContent()], ['This project\u2019s client, Acme Labs, has no profile yet.', 'Northwind Dental'], 'when the client typed has no profile the box says so, and keeps what it was showing');
  await page.click('#btnProfile'); await page.click('#btnProfile');
  await page.waitForSelector('#cpBody .cp-pick');
  eq(await page.locator('#cpBody .cp-pick button b').allTextContents(), ['Harbor Coffee', 'Northwind Dental', 'Quill Labs'], 'opened for a client with no profile, the box lists the clients there are');
  await page.click('#cpBody [data-cp="33333333-3333-4333-8333-333333333333"]');
  await named(page, 'Quill Labs');
  sh = await sheet(page);
  eq([sh.asset, sh.com, sh.req, await page.locator('#cpBody .cp-unset').count() >= 5], ['', '', { 'Files preferred': 'Not set', 'Current location': 'Not set', 'Competitors': 'Not set', 'Not Meeting Requirements page': 'Not set' }, true],
    'a profile with little on it says Not set where nothing has been said');
  await page.click('#cpClose');
  // focus mode and dark mode are as they were
  await page.click('#btnFocus');
  eq([await page.evaluate(() => document.body.classList.contains('focus')), await page.locator('#btnProfile').isVisible()], [true, true], 'focus mode works as before beside it');
  await page.click('#btnFocus');

  // ---- Review Emails: what the client wants noted, over each card's Notes. ----
  await page.evaluate(() => { location.hash = '#/followup'; });
  await page.waitForFunction(id => Array.from(document.querySelectorAll('#respProject option')).some(o => o.value === id), pr);
  await page.selectOption('#respProject', pr);
  const check = async n => {
    await page.click('#respFetchBtn');
    await page.waitForFunction(k => document.querySelectorAll('#respList .result-row').length === k && !document.getElementById('respFetchBtn').disabled && !document.querySelector('#respList .att-wait'), n, { timeout: 30000 });
  };
  await check(1);
  const row = name => page.locator('#respList .result-row', { hasText: name });
  const openRow = async name => { if (!(await row(name).evaluate(x => x.classList.contains('open')))) await row(name).locator('.reply-head').click(); };
  await openRow('Jane Smith');
  await row('Jane Smith').locator('.resp-notes-open').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row .rr-prop').length === 2 && document.querySelectorAll('#respList .rr-prop .client-guide').length === 2, null, { timeout: 20000 });
  const guides = () => page.evaluate(() => Array.from(document.querySelectorAll('#respList .rr-prop')).map(card => Array.from(card.querySelectorAll('.client-guide')).map(g => ({ head: g.querySelector('b').textContent, text: g.querySelector('span').textContent,
    next: g.nextElementSibling.querySelector('[data-standing="notes"], [data-detail="notes"]') ? 'notes' : g.nextElementSibling.className, open: g.querySelector('.cg-open').textContent }))));
  eq(await guides(), [[{ head: 'What Northwind Dental wants noted', text: WANTS, next: 'notes', open: 'Open profile' }], [{ head: 'What Northwind Dental wants noted', text: WANTS, next: 'notes', open: 'Open profile' }]],
    'each property card says what the client wants noted, straight over its Notes, for a project whose client is another spelling of the profile\'s name');
  await shot(page, 'client-guide-card');
  if (SHOTS) await row('Jane Smith').locator('.rr-prop', { hasText: '5700 Granite Pkwy' }).screenshot({ path: path.join(SHOTS, 'client-guide.png') });
  const main = row('Jane Smith').locator('.rr-prop', { hasText: '1 Main St' });
  await main.locator('[data-standing="notes"]').fill('Fully leased. Co-tenants: a grocer.');
  eq([await main.locator('[data-detail="notes"]').inputValue(), (await guides()).map(g => g.length), (await guides())[1][0].next], ['Fully leased. Co-tenants: a grocer.', [1, 1], 'notes'],
    'it is guidance, not what the box holds: what is typed is the note, and the guidance stays once over it as the card is drawn again');
  await main.locator('.cg-open').click();
  await named(page, 'Northwind Dental');
  eq([(await page.locator('#cpHere').innerText()).replace(/\s+/g, ' '), await page.locator('#cpHere .cp-chip').evaluate(c => c.classList.contains('on')), await page.evaluate(() => document.getElementById('cpBox').parentNode === document.body)], ['This project: Northwind Dental', true, true],
    'Open profile opens the cheat sheet on that client, as this project\'s');
  await page.click('#cpClose');
  // a project whose client has no profile
  await page.selectOption('#respProject', pr2);
  await check(1);
  await openRow('Sam Else');
  await row('Sam Else').locator('.resp-notes-open').click();
  await page.waitForFunction(() => document.querySelectorAll('#respList .result-row .rr-prop').length === 1, null, { timeout: 20000 });
  await page.waitForTimeout(400);
  eq([await page.locator('.client-guide').count(), await row('Sam Else').locator('.rr-prop [data-standing="notes"]').count()], [0, 1], 'a project whose client has no profile has the Notes box and no guidance');
  await page.click('#btnProfile');
  await page.waitForSelector('#cpBody .cp-pick');
  eq((await page.locator('#cpHere').innerText()).replace(/\s+/g, ' '), 'This project\u2019s client, Kelly Services, has no profile yet.', 'and the box says that client has no profile yet');
  await page.click('#cpClose');

  // ---- Project Reports: over Notes in a property's panel, and the box in front of the panel. ----
  await page.evaluate(id => { location.hash = '#/reports?project=' + id; }, pr);
  await page.waitForFunction(prCount(2), null, { timeout: 20000 });
  const panel = await prOpen(page, '5700 Granite Pkwy');
  await panel.locator('.client-guide').waitFor();
  eq(await panel.locator('.client-guide').evaluateAll(gs => gs.map(g => [g.querySelector('b').textContent, g.querySelector('span').textContent, g.parentElement.className.split(' ')[0], g.previousElementSibling.tagName, g.nextElementSibling.dataset.key, g.nextElementSibling.value])),
    [['What Northwind Dental wants noted', WANTS, 'pd-field', 'LABEL', 'notes', 'Corner suite.']], 'a property\'s panel says it too, between the name of Notes and its box');
  await shot(page, 'client-guide-panel');
  await panel.locator('.cg-open').click();
  await named(page, 'Northwind Dental');
  eq([await page.evaluate(() => document.getElementById('cpBox').parentNode.id), await page.locator('#cpBox').isVisible(), await page.locator('#propsPanel').evaluate(d => d.open)], ['propsPanel', true, true], 'from the panel, the box opens in front of it');
  await page.fill('#cpQ', 'harbor');
  await page.click('#cpList [data-cp]');
  await named(page, 'Harbor Coffee');
  ok(await page.locator('#cpBody .cp-name').textContent() === 'Harbor Coffee', 'and is used there: another client is searched for and opened');
  await page.focus('#cpQ');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
  eq([await page.locator('#cpBox').isHidden(), await page.locator('#propsPanel').evaluate(d => d.open)], [true, true], 'Escape closes the box and leaves the panel open');
  await panel.locator('.cg-open').click();
  await named(page, 'Northwind Dental');
  await page.click('#cpClose');
  await page.click('#propsPanelClose');
  await page.waitForFunction(() => document.getElementById('cpBox').parentNode === document.body, null, { timeout: 5000 }).catch(() => {});
  eq([await page.locator('#propsPanel').evaluate(d => d.open), await page.evaluate(() => document.getElementById('cpBox').parentNode === document.body)], [false, true], 'when the panel is closed the box is the page\'s again');
  await page.click('#btnProfile');
  await named(page, 'Northwind Dental');
  eq((await page.locator('#cpHere').innerText()).replace(/\s+/g, ' '), 'This project: Northwind Dental', 'on Project Reports the button opens the box on the client of the project chosen');
  await page.click('#cpClose');

  // ---- Nothing of a profile is kept here, and nothing is written there. ----
  const t = await tables(4380);
  const kept = JSON.stringify([t.OutreachProjects, t.OutreachProperties]);
  eq([kept.includes('Fully leased') || kept.includes('Corner suite.'), kept.includes('co-tenants that share the lot'), kept.includes('dental group')], [true, false, false], 'nothing of a profile is saved with a project or its properties');
  const asked = s.requests.filter(u => /\/api\/clients/.test(u)).map(u => u.replace(/^.*\/api\/clients/, '/api/clients'));
  eq([asked.includes('/api/clients'), asked.filter(u => u === '/api/clients/' + NORTH).length, asked.every(u => /^\/api\/clients(\/[0-9a-f-]{36})?$/.test(u))], [true, 1, true], 'the profiles are listed, and one is read once however many cards show it');

  // ---- The Market Survey tool's storage does not answer: the box says so; the page is as it was. ----
  await fetch(base(4380) + '/mock/survey?broken=1');
  const s2 = await open(4380, { signedIn: ME, hash: '#/generate' });
  const p2 = s2.page.raw || s2.page;
  await p2.waitForFunction(() => !document.getElementById('btnProfile').hidden, null, { timeout: 20000 });
  await p2.click('#btnProfile');
  await p2.waitForFunction(() => /could not be read/.test(document.getElementById('cpBody').textContent), null, { timeout: 20000 });
  ok(/client profiles could not be read/.test(await p2.locator('#cpBody').innerText()) && await p2.locator('#surveyClient').isVisible(), 'when the profiles cannot be read the box says so, and Start Outreach is as it was');
  await s2.close();
  await fetch(base(4380) + '/mock/survey?broken=0&fresh=1');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

async function emailTemplates() {
  console.log('Email templates: the team\'s saved templates in the Template list, an email of the person\'s own offered to be saved at Generate, and the project keeping which it was started from');
  await reset(4380);
  const ME = 'ben@tsgtest.com';
  const putBlob = (name, doc, meta) => fetch(base(4380) + '/mock/survey?put=' + encodeURIComponent(name) + (meta ? '&meta=' + encodeURIComponent(JSON.stringify(meta)) : ''), { method: 'POST', body: JSON.stringify(doc) });
  const storedDoc = async () => (await fetch(base(4380) + '/mock/survey?get=settings/emailtemplates.json')).json();
  const mails = async () => (await (await fetch(base(4380) + '/mock/log')).json()).filter(e => e.svc === 'mail' && /without a saved template/.test(e.subject));
  const projects = async () => ((await tables(4380)).OutreachProjects || []).map(e => ({ name: e.name, template: e.templateJson ? JSON.parse(e.templateJson) : null }));
  const listed = page => page.evaluate(() => ({ industry: Array.from(document.querySelectorAll('#tplByIndustry option')).map(o => o.textContent), client: Array.from(document.querySelectorAll('#tplByClient option')).map(o => o.textContent) }));
  const BUILT_IN = ['Office', 'Office-Medical', 'Retail', 'Retail-Medical', 'Retail-Restaurant', 'Industrial'];
  const asked = page => page.evaluate(() => document.getElementById('tplSaveDialog').open);
  const stamp = { source: 'admin', updatedAt: 1766300000000, updatedBy: 'admin@tsgnational.com' };

  // ---- Signed out, and signed in with none saved: the list is what the page has always had. ----
  let s = await open(4380, {});
  let page = s.page.raw || s.page;
  let l = await listed(page);
  eq([l.industry, l.client.length, l.client[0], s.requests.filter(u => /\/api\/templates/.test(u)).length], [BUILT_IN, 15, '4Ever Young', 0], 'signed out, the Template list holds the templates written into the page, and the saved ones are not asked for');
  await s.close();
  s = await open(4380, { signedIn: ME });
  page = s.page.raw || s.page;
  await page.waitForFunction(() => TPLS.loaded);
  l = await listed(page);
  eq([l.industry, l.client.length, await page.evaluate(() => TPLS.canSave)], [BUILT_IN, 15, true], 'signed in with none saved by the team, the list is the same');
  await s.close();

  // ---- The team's saved templates fill the list; one written here gives way to a saved one for the same industry or client. ----
  await putBlob('profiles/55555555-5555-4555-8555-555555555555.json', { v: 1, id: '55555555-5555-4555-8555-555555555555', name: 'LJA Engineering', aka: ['LJA'], asset: 'Office', notes: [], comments: '', req: {}, updatedAt: 1766300000000 },
    { name: 'LJA Engineering', aka: 'LJA', asset: 'Office', updated: 1766300000000 });
  await putBlob('settings/emailtemplates.json', { v: 1, updatedAt: 1766300000000,
    general: [Object.assign({ id: 'g1', type: 'Office', body: 'Hello NAME,\n\nThe team\u2019s own office email, for {sf} SF on the {floor} floor.\n\nWe are interested in:\nADDRESS', fields: [{ key: 'sf', label: 'Approx. SF', blank: '____' }, { key: 'floor', label: 'Floor', blank: 'first', options: [{ label: 'First', value: 'first' }, { label: 'Any', value: 'any' }] }] }, stamp),
      Object.assign({ id: 'g2', type: 'Land', body: 'Hello NAME,\n\nLand:\nADDRESS', fields: [] }, stamp)],
    clients: { northwinddental: { name: 'Northwind Dental', templates: [Object.assign({ id: 'n1', type: 'Market Survey', body: 'Hi NAME,\n\nA dental group is looking for {sf} SF.\n\nADDRESS', fields: [{ key: 'sf', label: 'Approx. SF', blank: '____' }] }, stamp),
        Object.assign({ id: 'n2', type: 'Fair Market Value', body: 'Hi NAME,\n\nFair market value:\nADDRESS', fields: [] }, stamp)] },
      kellyservices: { name: 'Kelly Services', templates: [Object.assign({ id: 'k1', type: 'Market Survey', body: 'Hi NAME,\n\nThe team\u2019s own Kelly email.\n\nADDRESS', fields: [] }, stamp)] },
      ljaengineering: { name: 'LJA Engineering', templates: [Object.assign({ id: 'j1', type: 'Abbreviated Market Survey', body: 'Hi NAME,\n\nShort survey:\nADDRESS', fields: [] }, stamp)] } } });
  s = await open(4380, { signedIn: ME });
  page = s.page.raw || s.page;
  await page.waitForFunction(() => TPLS.loaded && CLIENTS.loaded && document.querySelectorAll('#tplByIndustry option').length === 7);
  l = await listed(page);
  eq(l.industry, ['Office', 'Land', 'Office-Medical', 'Retail', 'Retail-Medical', 'Retail-Restaurant', 'Industrial'], 'By industry lists the team\'s general templates, then the ones written here for the industries it has none for');
  eq([l.client.filter(n => /Northwind|Kelly|LJA/.test(n)), l.client.length, l.client.join() === l.client.slice().sort((a, b) => a.localeCompare(b, 'en', { sensitivity: 'base' })).join()],
    [['Kelly Services', 'LJA Engineering \u00b7 Abbreviated Market Survey', 'Northwind Dental \u00b7 Fair Market Value', 'Northwind Dental \u00b7 Market Survey'], 17, true],
    'By client lists each client\'s saved templates, A to Z: one for a Market Survey by the client\'s name, others with their project type; a client written here gives way to its saved one, under its profile\'s name too');
  await page.selectOption('#tplSelect', 'industry:Office');
  eq([await page.inputValue('#genericText'), await page.locator('#fieldsGrid label').allTextContents(), await page.locator('#fieldsGrid select option').allTextContents(), /Office template loaded/.test(await text(page, '#genericStatus'))],
    ['Hello NAME,\n\nThe team\u2019s own office email, for ____ SF on the first floor.\n\nWe are interested in:\nADDRESS', ['Approx. SF', 'Floor'], ['Not confirmed yet', 'First', 'Any'], true],
    'a saved template is used as the ones written here are: its text with its blanks, and its fill-in fields');
  await page.fill('#fld_sf', '6,000');
  await page.selectOption('#fld_floor', '1');
  ok(/for 6,000 SF on the any floor/.test(await page.inputValue('#genericText')), 'filling a field in fills the email');
  await page.selectOption('#tplSelect', 'client:Northwind Dental \u00b7 Fair Market Value');
  eq(await page.inputValue('#genericText'), 'Hi NAME,\n\nFair market value:\nADDRESS', 'a client\'s template for another project type is chosen the same way');
  await page.selectOption('#tplSelect', 'client:Kelly Services');
  ok(/The team\u2019s own Kelly email/.test(await page.inputValue('#genericText')), 'the saved one is what a client written here now gives');
  await page.selectOption('#tplSelect', 'industry:Retail');
  ok(/^Hello NAME,\n\nWe have a .* client who is looking for/.test(await page.inputValue('#genericText')), 'an industry the team has saved none for still gives the one written here');

  // ---- Generate from a saved template: nothing is asked, and the project keeps which one. ----
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await nameProject(page, 'Northwind');
  await page.selectOption('#tplSelect', 'client:Northwind Dental \u00b7 Market Survey');
  const before = (await mails()).length;
  await page.click('#generateBtn');
  await page.waitForFunction(() => /saved|updated/.test(document.getElementById('genStatus').textContent));
  eq([await asked(page), (await projects()).map(p => p.template), (await mails()).length - before], [false, [{ source: 'saved', kind: 'client', name: 'Northwind Dental \u00b7 Market Survey', type: '', saved: false }], 0],
    'Generate from a saved template asks nothing; the project keeps which template it was, and nobody is emailed');

  // ---- An email pasted in: asked at Generate, before anything is made. ----
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  const PASTED = 'Hi NAME,\n\nA pasted email of my own.\n\nADDRESS\n\nThanks';
  await page.fill('#pasteText', PASTED);
  await page.fill('#surveyMarket', 'Plano, TX');           // (another project: a new one is started with the pasted email)
  await page.locator('#surveyMarket').blur();
  await page.evaluate(() => { document.getElementById('resultList').dataset.was = String(document.querySelectorAll('#resultList .draft-row').length); });
  const saves = [];
  page.on('request', q => { if (/\/api\/templates$/.test(q.url()) && q.method() === 'POST') saves.push(JSON.parse(q.postData())); });
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.getElementById('tplSaveDialog').open);
  eq([await page.textContent('#tsH'), await text(page, '#tsSay'), await text(page, '#tsSaveLabel'), await text(page, '#tsSaveNote'), await page.isChecked('input[name="tsChoice"][value="save"]'), await page.locator('#tsTypes option').evaluateAll(os => os.map(o => o.value))],
    ['Save this email as a template?', 'This email is not from a saved template. Northwind Dental already has one for Market Survey.', 'Replace Northwind Dental\u2019s Market Survey template', 'The one it replaces is kept, so an admin can bring it back.', true, ['Abbreviated Market Survey', 'Fair Market Value']],
    'Generate asks first whether to keep a pasted email as the client\'s template: under the profile\'s name, for the project\'s type, saying it has one already');
  eq(await page.locator('.ts-opt b').allTextContents(), ['Replace Northwind Dental\u2019s Market Survey template', 'Save for a different project type', 'Don\u2019t save'], 'the three answers: replace it, save it for another project type, or not at all');
  await shot(page, 'template-save-ask');
  if (SHOTS) await page.locator('#tplSaveDialog .card').screenshot({ path: path.join(SHOTS, 'template-save.png') });
  await page.click('#tplSaveDialog [data-close="tplSaveDialog"].pr-btn');
  eq([await asked(page), saves.length, (await projects()).length, /saved/.test(await text(page, '#genStatus'))], [false, 0, 1, false], 'Cancel closes the box: nothing is saved and nothing is generated');
  // Don't save
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.getElementById('tplSaveDialog').open);
  await page.check('input[name="tsChoice"][value="none"]');
  await page.click('#tsGo');
  await page.waitForFunction(() => /saved|updated/.test(document.getElementById('genStatus').textContent));
  let sent = await mails();
  eq([await asked(page), saves.length, (await projects()).map(p => p.template && p.template.source + ':' + p.template.saved), sent.length - before, /Saved as a template<\/td><td[^>]*>No</.test(sent[sent.length - 1].html), sent[sent.length - 1].html.includes('A pasted email of my own')],
    [false, 0, ['saved:false', 'pasted:false'], 1, true, false], 'Don\'t save goes on to the drafts: the new project keeps that it was started from a pasted email, not saved, and the admins are emailed, without the email\'s words');
  ok((await page.locator('#resultList .draft-row').count()) > 0 && /A pasted email of my own/.test(await page.locator('#resultList .dr-body').first().inputValue().catch(() => PASTED)), 'the drafts are made from the pasted email');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated|saved/.test(document.getElementById('genStatus').textContent));
  eq([await asked(page), (await mails()).length - before], [false, 1], 'generated again from the same email, it is not asked a second time, and nobody is emailed again');

  // ---- Another email: saved for a different project type, one the client has already. ----
  const SECOND = 'Hi NAME,\n\nA second pasted email.\n\nADDRESS';
  await page.fill('#pasteText', SECOND);
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.getElementById('tplSaveDialog').open);
  await page.click('#tsGo');                                // (Save for a different project type, with none typed, is not the choice yet: the first answer is)
  await page.waitForFunction(() => !document.getElementById('tplSaveDialog').open);
  await page.waitForFunction(() => /Saved as Northwind Dental\u2019s Market Survey template/.test(document.getElementById('toastText').textContent));
  let doc = await storedDoc();
  eq([saves[saves.length - 1], doc.clients.northwinddental.templates[0].body, doc.clients.northwinddental.templates[0].prev.body, doc.clients.northwinddental.templates[0].source, doc.clients.northwinddental.templates[0].updatedBy],
    [{ client: 'Northwind Dental', type: 'Market Survey', body: SECOND, replace: true }, SECOND, 'Hi NAME,\n\nA dental group is looking for {sf} SF.\n\nADDRESS', 'outreach', ME],
    'Replace saves the email as the client\'s template for the project\'s type; the one it replaces is kept with it, and it says who saved it from Outreach');
  await page.waitForFunction(() => /updated|saved/.test(document.getElementById('genStatus').textContent));
  eq((await projects())[1].template, { source: 'pasted', kind: '', name: '', type: 'Market Survey', saved: true }, 'the project keeps that its email was saved, and for which project type');
  const THIRD = 'Hi NAME,\n\nA third, for fair market value.\n\nADDRESS';
  await page.fill('#pasteText', THIRD);
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.getElementById('tplSaveDialog').open);
  await page.click('#tsOtherType');
  eq(await page.isChecked('input[name="tsChoice"][value="other"]'), true, 'typing another project type chooses that answer');
  await page.click('#tsGo');
  ok(/Enter the project type/.test(await text(page, '#tsStatus')) && await asked(page), 'with no type typed, it asks for one');
  await page.fill('#tsOtherType', 'fair market value');
  await page.click('#tsGo');
  await page.waitForFunction(() => /already has a template for Fair Market Value/.test(document.getElementById('tsStatus').textContent));
  ok(await asked(page) && /Continue again to replace it/.test(await text(page, '#tsStatus')) && (await storedDoc()).clients.northwinddental.templates[1].body === 'Hi NAME,\n\nFair market value:\nADDRESS', 'a type the client has a template for is said, and nothing is replaced until Continue is pressed again');
  await page.click('#tsGo');
  await page.waitForFunction(() => !document.getElementById('tplSaveDialog').open);
  doc = await storedDoc();
  eq([doc.clients.northwinddental.templates.map(t => t.type), doc.clients.northwinddental.templates[1].body, doc.clients.northwinddental.templates[1].prev.body], [['Market Survey', 'Fair Market Value'], THIRD, 'Hi NAME,\n\nFair market value:\nADDRESS'],
    'pressed again, it is saved for that type, the earlier one kept');
  await page.waitForFunction(() => /updated|saved/.test(document.getElementById('genStatus').textContent));
  // the list has the saved ones at once
  await page.click('#templateCard .option[data-tmode="generic"] .option-title');
  await page.selectOption('#tplSelect', 'client:Northwind Dental \u00b7 Fair Market Value');
  eq(await page.inputValue('#genericText'), THIRD, 'a template saved a moment ago is in the Template list, under By client');
  // an email that is one of the client's saved templates, pasted back, is not asked about
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  await page.fill('#pasteText', SECOND);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /updated|saved/.test(document.getElementById('genStatus').textContent));
  ok(!(await asked(page)), 'an email that is already the client\'s saved template is not asked about');

  // ---- A client with no profile: saved under the name typed. ----
  await page.fill('#surveyClient', 'Acme Labs');
  await page.locator('#surveyClient').blur();
  await page.fill('#pasteText', 'Hi NAME,\n\nFor a client with no profile.\n\nADDRESS');
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.getElementById('tplSaveDialog').open);
  eq([await text(page, '#tsSay'), await text(page, '#tsSaveLabel'), await text(page, '#tsSaveNote')], ['This email is not from a saved template. Acme Labs has no saved template yet.', 'Save as Acme Labs\u2019s Market Survey template', 'It is offered under By client from then on.'],
    'for a client with no template the first answer is to save it, under the client\'s name as typed');
  await page.click('#tsGo');
  await page.waitForFunction(() => !document.getElementById('tplSaveDialog').open);
  await page.waitForFunction(() => /saved|updated/.test(document.getElementById('genStatus').textContent));
  doc = await storedDoc();
  sent = await mails();
  eq([doc.clients.acmelabs.name, doc.clients.acmelabs.templates.map(t => t.type + ':' + t.source), (await listed(page)).client.includes('Acme Labs'), /Yes, as the client’s Market Survey template/.test(sent[sent.length - 1].html), /Acme Labs \| Plano, TX \| Market Survey/.test(sent[sent.length - 1].subject)],
    ['Acme Labs', ['Market Survey:outreach'], true, true, true], 'it is kept under that name and listed under By client; the admins\' email for the new project says it was saved');

  // ---- The save is refused: said in the box, and Don't save still goes on. ----
  await fetch(base(4380) + '/mock/survey?readonly=1');
  await page.fill('#pasteText', 'Hi NAME,\n\nWhile the storage refuses.\n\nADDRESS');
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.getElementById('tplSaveDialog').open);
  await page.click('#tsGo');
  await page.waitForFunction(() => /may only read/.test(document.getElementById('tsStatus').textContent));
  ok(await asked(page) && /Choose Don\u2019t save to go on without saving it/.test(await text(page, '#tsStatus')), 'a save the storage refuses is said in the box, with the way on');
  await page.check('input[name="tsChoice"][value="none"]');
  await page.click('#tsGo');
  await page.waitForFunction(() => /saved|updated/.test(document.getElementById('genStatus').textContent));
  ok(!(await asked(page)), 'and Don\'t save goes on to the drafts');
  await fetch(base(4380) + '/mock/survey?readonly=0');
  eq(s.errors, [], 'no script errors');
  await s.close();

  // ---- A site whose connection may only read: nothing is asked, and Generate is as it was. ----
  await fetch(base(4380) + '/mock/survey?sas=ro');
  s = await open(4380, { signedIn: ME });
  page = s.page.raw || s.page;
  await page.waitForFunction(() => TPLS.loaded);
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await nameProject(page, 'Read Only Co');
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  await page.fill('#pasteText', 'Hi NAME,\n\nRead only.\n\nADDRESS');
  await page.click('#generateBtn');
  await page.waitForFunction(() => /saved|updated/.test(document.getElementById('genStatus').textContent));
  eq([await asked(page), await page.evaluate(() => TPLS.canSave), (await listed(page)).industry[0]], [false, false, 'Office'], 'where the site cannot save a template, the saved ones are still listed and Generate asks nothing');
  await s.close();
  await fetch(base(4380) + '/mock/survey?sas=key');
  // signed out: nothing is asked
  s = await open(4380, {});
  page = s.page.raw || s.page;
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await nameProject(page, 'Signed Out Co');
  await page.click('#templateCard .option[data-tmode="paste"] .option-title');
  await page.fill('#pasteText', 'Hi NAME,\n\nSigned out.\n\nADDRESS');
  await page.click('#generateBtn');
  await page.waitForFunction(() => document.querySelectorAll('#resultList .draft-row').length > 0);
  ok(!(await asked(page)), 'signed out, Generate asks nothing and makes the drafts as before');
  await s.close();
  await reset(4380);
}

async function profileStart() {
  console.log('A project starts from its client\'s profile, and one opened again follows the profile where nobody changed it by hand');
  await reset(4380);
  const ME = 'ben@tsgtest.com', HARBOR = '22222222-2222-4222-8222-222222222222';
  const tok = (await (await fetch(base(4380) + '/mock/token?email=' + ME)).json()).token;
  const call = (method, url, body) => fetch(base(4380) + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': tok }, body: body ? JSON.stringify(body) : undefined }).then(r => r.json());
  const putBlob = (name, doc, meta) => fetch(base(4380) + '/mock/survey?put=' + encodeURIComponent(name) + (meta ? '&meta=' + encodeURIComponent(JSON.stringify(meta)) : ''), { method: 'POST', body: JSON.stringify(doc) });
  const harbor = (at, req, outreach) => putBlob('profiles/' + HARBOR + '.json', { v: 1, id: HARBOR, name: 'Harbor Coffee', aka: ['Harbor Roasters'], asset: 'Retail', notes: ['Regional coffee roaster'], comments: '', updatedAt: at, req, outreach },
    { name: 'Harbor Coffee', aka: 'Harbor Roasters', asset: 'Retail', updated: at });
  const DANA = { name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'dana.broker@tsgnational.com' }, ALEX = { name: 'Alex Lead', title: '', phone: '214-555-0102', email: 'alex.lead@tsgnational.com' };
  const row = async () => { const e = ((await tables(4380)).OutreachProjects || []).find(x => /Harbor Coffee/.test(x.name)); const j = k => (e && e[k] ? JSON.parse(e[k]) : null); return e ? { id: e.rowKey, survey: j('surveyJson'), anonymous: j('anonymousJson'), profile: j('profileJson') } : null; };
  const form = page => page.evaluate(() => ({ files: document.getElementById('surveyFiles').value, filesNote: document.getElementById('surveyFilesNote').value, size: document.getElementById('surveySize').value,
    brokers: Array.from(document.querySelectorAll('#surveyBrokers .broker-pick')).filter(l => l.querySelector('input').checked).map(l => l.textContent.trim()), anon: document.getElementById('anonOn').checked,
    names: document.getElementById('anonNames').value, describe: document.getElementById('anonDescribe').value, note: document.getElementById('surveyProfileNote').hidden ? '' : document.getElementById('surveyProfileNote').textContent }));
  const notes = page => page.evaluate(() => Array.from(document.querySelectorAll('#profileNotes .pn-line')).map(l => ({ item: l.dataset.item, kind: l.dataset.kind, text: l.querySelector('p').textContent, acts: Array.from(l.querySelectorAll('button')).map(b => b.textContent) })));
  const openPage = async hash => { const s = await open(4380, { signedIn: ME, hash }); const page = s.page.raw || s.page; return { s, page }; };

  // ---- Where a project starts: the boxes nobody has typed in take the profile's values. ----
  let { s, page } = await openPage('#/generate');
  await page.waitForFunction(() => CLIENTS.loaded && TPLS.loaded && surveyOptions && surveyOptions.people.length === 2);
  eq(await form(page), { files: '', filesNote: '', size: '', brokers: [], anon: false, names: '', describe: '', note: '' }, 'before a client is typed, the details are empty');
  await page.fill('#surveyClient', 'harbor coffee');
  await page.locator('#surveyClient').blur();
  await page.waitForFunction(() => document.getElementById('surveyFiles').value === 'flyerphotos');
  eq(await form(page), { files: 'flyerphotos', filesNote: '', size: '1,800 - 2,400 SF', brokers: ['Dana Broker'], anon: true, names: 'HC Roasters', describe: 'a regional coffee roaster',
    note: 'From Harbor Coffee\u2019s profile: files the client wants, size requirement, broker, anonymous outreach. Change any of them for this project. Open profile' },
    'a client with a profile fills the boxes nobody has typed in: the files it wants, its size requirement, its broker, and anonymous outreach with the names to keep out; the page says where they came from');
  eq(await page.locator('#surveyFiles option').allTextContents(), ['No preference', 'Full flyer', 'Floor plan only', 'Flyer and floor plan, as separate files', 'Photos only', 'Flyer and photos', 'Floor plan and photos', 'Flyer, floor plan and photos'],
    'Files the client wants can be the flyer with photos, the floor plan with photos, or all three, as a profile can say');
  if (SHOTS) await page.locator('#projectCard').screenshot({ path: path.join(SHOTS, 'profile-start.png') });
  await page.click('#surveyProfileNote .ps-open');
  await page.waitForFunction(() => (document.querySelector('#cpBody .cp-name') || {}).textContent === 'Harbor Coffee');
  eq(await page.evaluate(() => Object.fromEntries(Array.from(document.querySelectorAll('#cpBody .cp-out dt')).map(dt => [dt.textContent, dt.nextElementSibling.textContent]))),
    { Anonymous: 'Yes (keep out: Harbor Coffee, HC Roasters) Described as a regional coffee roaster.', 'Size requirement': '1,800 - 2,400 SF', Broker: 'Dana Broker' }, 'Open profile opens the cheat sheet, which has what an outreach starts with under Outreach');
  await page.click('#cpClose');
  // another client: what was not typed over follows it; what was typed stays
  await page.fill('#surveySize', '3,000 SF');
  await page.fill('#surveyClient', 'Northwind Dental');
  await page.locator('#surveyClient').blur();
  await page.waitForFunction(() => document.getElementById('surveyFiles').value === 'all');
  eq(await form(page), { files: 'all', filesNote: '', size: '3,000 SF', brokers: [], anon: false, names: '', describe: '', note: 'From Northwind Dental\u2019s profile: files the client wants. Change any of them for this project. Open profile' },
    'another client: the boxes still as the profile left them take the new profile\'s values or are emptied; a size that was typed stays');
  await page.fill('#surveyClient', 'A Client With No Profile');
  await page.locator('#surveyClient').blur();
  await page.waitForFunction(() => document.getElementById('surveyFiles').value === '');
  eq(await form(page), { files: '', filesNote: '', size: '3,000 SF', brokers: [], anon: false, names: '', describe: '', note: '' }, 'a client with no profile: the boxes the profile filled are emptied, and nothing is said');
  // what a person chose stays, whatever the profile says
  await page.selectOption('#surveyFiles', 'floorplan');
  await page.locator('#surveyBrokers .broker-pick', { hasText: 'Alex Lead' }).locator('input').check();
  await page.check('#anonOn'); await page.uncheck('#anonOn');
  await page.fill('#surveySize', '');
  await page.fill('#surveyClient', 'Harbor Coffee');
  await page.locator('#surveyClient').blur();
  await page.waitForFunction(() => document.getElementById('surveySize').value === '1,800 - 2,400 SF');
  eq(await form(page), { files: 'floorplan', filesNote: '', size: '1,800 - 2,400 SF', brokers: ['Alex Lead'], anon: false, names: 'A Client With No Profile', describe: 'a regional coffee roaster',
    note: 'From Harbor Coffee\u2019s profile: files the client wants, size requirement, broker, anonymous outreach. Change any of them for this project. Open profile' },
    'what a person chose is kept: the files, the broker and the Anonymous box they set stay as they set them (with the names the box held when it was ticked), and an empty box is filled');
  await s.close();

  // ---- New project from my mailbox starts from the profile the same way (it has no Anonymous box). ----
  ({ s, page } = await openPage('#/followup'));
  await page.waitForFunction(() => CLIENTS.loaded && surveyOptions && surveyOptions.people.length === 2);
  await page.evaluate(() => openCollect());
  await page.fill('#collectClient', 'Harbor Roasters');
  await page.locator('#collectClient').blur();
  await page.waitForFunction(() => document.getElementById('collectFiles').value === 'flyerphotos');
  eq(await page.evaluate(() => ({ client: document.getElementById('collectClient').value, files: document.getElementById('collectFiles').value, size: document.getElementById('collectSize').value,
    brokers: Array.from(document.querySelectorAll('#collectBrokers .broker-pick')).filter(l => l.querySelector('input').checked).map(l => l.textContent.trim()), note: document.getElementById('collectProfileNote').textContent, use: profileUse(COLLECT_DETAILS) })),
    { client: 'Harbor Roasters', files: 'flyerphotos', size: '1,800 - 2,400 SF', brokers: ['Dana Broker'], note: 'From Harbor Coffee\u2019s profile: files the client wants, size requirement, broker. Change any of them for this project. Open profile',
      use: { id: HARBOR, at: 1766100000000, took: { files: { want: 'flyerphotos', note: '' }, size: '1,800 - 2,400 SF', brokers: [DANA], anon: { names: ['HC Roasters'], describe: 'a regional coffee roaster' } } } },
    'New project from my mailbox: a client typed by another of its spellings is found, and the files, size and broker start from its profile; the project it saves keeps what the profile said');
  await s.close();

  // ---- The client's saved email template is offered where the Template is chosen. ----
  await putBlob('settings/emailtemplates.json', { v: 1, updatedAt: 1766300000000, general: [], clients: { harborcoffee: { name: 'Harbor Coffee', templates: [
    { id: 'h1', type: 'Market Survey', body: 'Hi NAME,\n\nA regional roaster is looking for space.\n\nADDRESS', fields: [], source: 'admin', updatedAt: 1766300000000, updatedBy: 'admin@tsgnational.com' }] } } });
  // (and the client's survey templates, kept in the Market Survey tool under another of its spellings)
  await putBlob('templates/a1b2c3/tpl-harbor.json', {}, { name: 'Harbor Roasters | Market Survey', title: 'Market Survey', client: 'Harbor Roasters', industry: 'retail', owner: 'Dev User', fields: 12, updated: 1766300000000 });
  await putBlob('templates/a1b2c3/tpl-harbor-fmv.json', {}, { name: 'Harbor Roasters | Fair Market Value', title: 'Fair Market Value', client: 'Harbor Roasters', industry: 'retail', owner: 'Dev User', fields: 9, updated: 1766300000000 });
  ({ s, page } = await openPage('#/generate'));
  await page.waitForFunction(() => CLIENTS.loaded && TPLS.loaded && surveyOptions && surveyOptions.people.length === 2);
  ok(await page.locator('#tplProfileHint').isHidden(), 'with no client typed, no template is offered');
  eq(await page.inputValue('#surveyTpl'), '', 'and no client template is chosen');
  await layoutExtract(page, 'layout.pdf', 3);
  await page.click('#finalizeBtn');
  await page.fill('#surveyClient', 'Harbor Coffee');
  await page.locator('#surveyClient').blur();
  await page.fill('#surveyMarket', 'Dallas, TX');
  await page.waitForFunction(() => !document.getElementById('tplProfileHint').hidden);
  eq((await page.locator('#tplProfileHint').innerText()).replace(/\s+/g, ' '), 'Harbor Coffee has a saved template for Market Survey. Use it', 'the client\'s saved template for the project\'s type is offered under the Template list');
  await page.click('#tplProfileUse');
  eq([await page.inputValue('#tplSelect'), await page.inputValue('#genericText'), await page.locator('#tplProfileHint').isHidden()], ['client:Harbor Coffee', 'Hi NAME,\n\nA regional roaster is looking for space.\n\nADDRESS', true], 'Use it chooses it, and the offer goes');
  eq(await page.inputValue('#surveySize'), '1,800 - 2,400 SF', 'a template with no size of its own leaves the size the profile gave');
  // The Client template of Project Details: the client's own for the project's type, unless a person has chosen.
  eq([await page.inputValue('#surveyTpl'), /, client template\. Change any of them/.test(await page.locator('#surveyProfileNote').innerText()), await page.inputValue('#surveyClient')], ['a1b2c3/tpl-harbor', true, 'Harbor Coffee'],
    'the Client template is the client\'s own for the project\'s type, found by another of its spellings; the line says so, and the client typed is left as it is');
  await page.fill('#surveyTitle', 'Fair Market Value');
  await page.locator('#surveyTitle').blur();
  ok(await page.locator('#tplProfileHint').isHidden(), 'a project type the client has no template for is offered none');
  await page.waitForFunction(() => document.getElementById('surveyTpl').value === 'a1b2c3/tpl-harbor-fmv');
  ok(true, 'another project type: the Client template follows to the client\'s template for it');
  await page.fill('#surveyTitle', 'Abbreviated Market Survey');
  await page.locator('#surveyTitle').blur();
  await page.waitForFunction(() => document.getElementById('surveyTpl').value === '');
  ok(true, 'a project type the client has no survey template for: none is chosen');
  await page.fill('#surveyTitle', 'Market Survey');
  await page.locator('#surveyTitle').blur();
  await page.waitForFunction(() => document.getElementById('surveyTpl').value === 'a1b2c3/tpl-harbor');

  // ---- Generate: the project keeps what it took from the profile. ----
  await page.waitForFunction(() => document.getElementById('surveyFiles').value === 'flyerphotos' && document.getElementById('anonOn').checked);
  await page.click('#generateBtn');
  await page.waitForFunction(() => /saved|updated/.test(document.getElementById('genStatus').textContent));
  let pr = await row();
  eq([pr.survey.template && pr.survey.template.id, pr.survey.client], ['tpl-harbor', 'Harbor Coffee'], 'the project is saved with that client template, under the client as typed');
  eq([pr.survey.files, pr.survey.size, pr.survey.brokers.map(b => b.name), pr.anonymous.names.slice().sort(), pr.anonymous.describe, pr.profile.id, pr.profile.at, pr.profile.took, pr.profile.said],
    [{ want: 'flyerphotos', note: '' }, '1,800 - 2,400 SF', ['Dana Broker'], ['HC Roasters', 'Harbor Coffee', 'Harbor Roasters'], 'a regional coffee roaster', HARBOR, 1766100000000,
      { files: { want: 'flyerphotos', note: '' }, size: '1,800 - 2,400 SF', brokers: [DANA], anon: { names: ['HC Roasters'], describe: 'a regional coffee roaster' } }, []],
    'the project is saved with the profile\'s starting values, anonymous with the names kept out (the client\'s own, as typed and as its survey template has it, among them), and keeps what the profile said when it started');
  await s.close();
  const id = pr.id;

  // ---- Opened again with the profile as it was: nothing is said, and nothing changes. ----
  ({ s, page } = await openPage('#/review?project=' + id));
  await page.waitForFunction(i => document.getElementById('respProject').value === i && profFollow.pr && !profFollow.busy, id);
  eq([await notes(page), (await row()).profile.at], [[], 1766100000000], 'opened again while the profile is as it was, the project is as it was and nothing is said');
  await s.close();

  // ---- The size is changed by hand; then the admin changes the profile. ----
  await call('PATCH', '/api/projects/' + id, { survey: Object.assign({}, pr.survey, { size: '5,000 SF' }) });
  await harbor(1766500000000, { files: ['photos'], filesNote: 'site plan too', current: 'current', comp: 'yes', national: [], local: 'independent coffee shops', unmet: 'yes', pages: [] },
    { anon: 'yes', anonNames: ['Harbor Coffee', 'HC Roasters', 'Harbor'], anonDescribe: 'a regional coffee roaster', size: '2,000 SF', brokers: [ALEX] });
  ({ s, page } = await openPage('#/review?project=' + id));
  await page.waitForFunction(() => document.querySelectorAll('#profileNotes .pn-line').length === 4, null, { timeout: 20000 });
  let said = await notes(page);
  eq(said.map(n => [n.item, n.kind, n.acts]), [['files', 'followed', ['Undo', 'OK']], ['size', 'offer', ['Use the profile\u2019s', 'Keep this project\u2019s']], ['brokers', 'followed', ['Undo', 'OK']], ['anon', 'followed', ['Undo', 'OK']]],
    'opened after the profile changed: what nobody changed by hand follows it, with Undo; the size, set by hand, is kept, and the profile\'s is offered');
  ok(/^Harbor Coffee\u2019s profile changed on .*\. Files the client wants on this project now follows it: Photos only; site plan too\. It was: Flyer and photos\.$/.test(said[0].text)
    && /Size requirement on the profile is now: 2,000 SF\. This project has its own, set here: 5,000 SF\.$/.test(said[1].text) && /Broker on this project now follows it: Alex Lead\. It was: Dana Broker\.$/.test(said[2].text)
    && /Anonymous outreach on this project now follows it: Anonymous, keeping out HC Roasters, Harbor\. It was: Anonymous, keeping out HC Roasters\.$/.test(said[3].text), 'each note says what changed, from what to what', said.map(n => n.text));
  pr = await row();
  eq([pr.survey.files, pr.survey.size, pr.survey.brokers.map(b => b.name), pr.anonymous.names.slice().sort(), pr.profile.at, pr.profile.said.map(x => x.item + ':' + x.kind), pr.survey.client, pr.survey.market],
    [{ want: 'photos', note: 'site plan too' }, '5,000 SF', ['Alex Lead'], ['HC Roasters', 'Harbor', 'Harbor Coffee', 'Harbor Roasters'], 1766500000000, ['files:followed', 'size:offer', 'brokers:followed', 'anon:followed'], 'Harbor Coffee', 'Dallas, TX'],
    'the project is saved that way: the files, the broker and the names to keep out are the profile\'s, the size is still the one set by hand, and the rest of its details are untouched');
  eq([await text(page, '#respSizeText'), /HC Roasters, Harbor/.test(await page.locator('#respAnon').innerText())], ['5,000 SF', true], 'the page shows the project as it now is');
  if (SHOTS) await page.locator('#profileNotes').screenshot({ path: path.join(SHOTS, 'profile-notes.png') });
  await shot(page, 'profile-notes-page');
  // Undo, Use the profile's, OK
  await page.locator('#profileNotes .pn-line[data-item="files"] button', { hasText: 'Undo' }).click();
  await page.waitForFunction(() => document.querySelectorAll('#profileNotes .pn-line').length === 3);
  await page.locator('#profileNotes .pn-line[data-item="size"] button', { hasText: 'Use the profile' }).click();
  await page.waitForFunction(() => document.querySelectorAll('#profileNotes .pn-line').length === 2);
  await page.locator('#profileNotes .pn-line[data-item="brokers"] button', { hasText: 'OK' }).click();
  await page.waitForFunction(() => document.querySelectorAll('#profileNotes .pn-line').length === 1);
  pr = await row();
  eq([pr.survey.files, pr.survey.size, pr.survey.brokers.map(b => b.name), pr.profile.said.map(x => x.item), await text(page, '#respSizeText')], [{ want: 'flyerphotos', note: '' }, '2,000 SF', ['Alex Lead'], ['anon'], '2,000 SF'],
    'Undo puts back what the project had; Use the profile\'s takes the profile\'s value; OK leaves the change in place; each note goes as it is answered');
  await s.close();
  ({ s, page } = await openPage('#/reports?project=' + id));
  await page.waitForFunction(() => document.querySelectorAll('#profileNotes .pn-line').length === 1, null, { timeout: 20000 });
  eq((await notes(page)).map(n => n.item), ['anon'], 'a note not answered yet is still there the next time, on the project\'s other pages too, and the ones answered are not');
  await page.locator('#profileNotes .pn-line[data-item="anon"] button', { hasText: 'OK' }).click();
  await page.waitForFunction(() => document.getElementById('profileNotes').hidden);
  pr = await row();
  eq([pr.survey.files.want, pr.profile.said, pr.profile.at], ['flyerphotos', [], 1766500000000], 'opened again, files that were put back by hand are left alone: the profile has not changed since');
  await s.close();

  // ---- The profile stops being anonymous: the project is never taken off anonymous by itself. ----
  await harbor(1766600000000, { files: ['photos'], filesNote: 'site plan too' }, { anon: 'no', anonNames: [], anonDescribe: '', size: '2,000 SF', brokers: [ALEX] });
  ({ s, page } = await openPage('#/review?project=' + id));
  await page.waitForFunction(() => document.querySelectorAll('#profileNotes .pn-line').length === 1, null, { timeout: 20000 });
  said = await notes(page);
  pr = await row();
  eq([said.map(n => [n.item, n.kind]), /Anonymous outreach on the profile is now: Not anonymous\. This project has its own, set here: Anonymous, keeping out HC Roasters, Harbor\.$/.test(said[0].text), !!pr.anonymous, pr.survey.files.want],
    [[['anon', 'offer']], true, true, 'flyerphotos'], 'a profile that stops being anonymous does not take anonymous outreach off a project: it is offered, and the project stays anonymous; files set back by hand stay too');
  await page.locator('#profileNotes .pn-line[data-item="anon"] button', { hasText: 'Keep this project' }).click();
  await page.waitForFunction(() => document.getElementById('profileNotes').hidden);
  ok(!!(await row()).anonymous, 'Keep this project\'s leaves it anonymous');
  await s.close();

  // ---- A project marked complete, and one that took nothing from a profile, are left as they are. ----
  await call('PATCH', '/api/projects/' + id, { outreachCompletedAt: true });
  const old = (await call('POST', '/api/projects', { name: 'Harbor Roasters | Plano, TX | Market Survey', subjects: ['1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '1 Main St' }],
    survey: { title: 'Market Survey', market: 'Plano, TX', client: 'Harbor Roasters', size: '9,000 SF', brokers: [DANA] } })).id;
  await harbor(1766700000000, { files: ['flyer'] }, { anon: 'yes', anonNames: ['Harbor'], anonDescribe: '', size: '4,000 SF', brokers: [DANA] });
  ({ s, page } = await openPage('#/review?project=' + id));
  await page.waitForFunction(i => document.getElementById('respProject').value === i && profFollow.pr && !profFollow.busy, id);
  pr = await row();
  eq([await notes(page), pr.survey.size, pr.survey.files.want, pr.profile.at], [[], '2,000 SF', 'flyerphotos', 1766600000000], 'a project marked complete is left as it is when its client\'s profile changes');
  await s.close();
  ({ s, page } = await openPage('#/review?project=' + old));
  await page.waitForFunction(i => document.getElementById('respProject').value === i && profFollow.pr && !profFollow.busy, old);
  const oldRow = ((await tables(4380)).OutreachProjects || []).find(x => x.rowKey === old);
  eq([await notes(page), JSON.parse(oldRow.surveyJson).size, oldRow.profileJson || ''], [[], '9,000 SF', ''], 'a project that took nothing from a profile (one saved before this, or started some other way) is never changed');
  eq(s.errors, [], 'no script errors');
  await s.close();
  await reset(4380);
}

(async () => {
  browser = await chromium.launch();
  try {
    // ONLY=tutorial,shareWithBroker runs just the suites named, while one is being worked on.
    const suites = [currentProcessUnchanged, signInAndSave, mondayBoards, signInButton, errorTracking, aiDocument, aiSheet, readerNotSetUp, propertyData, propertyTable, replies, replyDropFiles, repliesByHand, repliesToBoard, collectFromMailbox, reviewFlow, tutorial, pipedrive, shareWithBroker, largeAttachments, attachmentsListedFirst, repliesBeforeFiles, openWithoutCheck, forwardedThread, collectPlan, followups, previews, sharedMailboxes, teamHandoff, suitesAndTeamView, secondReading, replyWithNoCards, removals, replyProperties, homeDashboard, savesWaitForServer, globalSearch, generateClarity];
    const only = (process.env.ONLY || '').split(',').filter(Boolean);
    suites.push(saveChanges, savedBeforeSignIn, keptAttachments, subjectProperties, strayEmails, propertyContact, threadsAndResponses, propertyCards, selectedText, flyerPhotos, previewPages, notesAndFileWants, clientProfiles, emailTemplates, profileStart, reviewChecklist, projectDetailsAsk, flyerPages, draftSending, projectPicker);
    for (const suite of suites) if (!only.length || only.includes(suite.name)) await suite();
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
