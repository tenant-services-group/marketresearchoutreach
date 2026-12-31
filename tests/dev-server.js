'use strict';
/* Local copy of the tool for the checks: serves src/, runs the API handlers in-process, and stands in
   for every outside service (Table Storage, Microsoft sign-in, Document Intelligence, Azure OpenAI,
   Pipedrive, and Microsoft Graph for the error emails).
   No keys, no cost, no real data.   node tests/dev-server.js   (PORT, default 4380; NO_AI=1 leaves the
   reader unconfigured, NO_PD=1 leaves Pipedrive unconfigured, NO_MAIL=1 leaves the error emails and
   the Errors list unconfigured, NO_SURVEY=1 leaves the Market Survey tool's templates unconfigured) */
const http = require('http');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { execFileSync } = require('child_process');
const Module = require('module');

const ROOT = path.join(__dirname, '..');
const PORT = parseInt(process.env.PORT || '4380', 10);
const BASE = `http://127.0.0.1:${PORT}`;
const TENANT = '11111111-2222-3333-4444-555555555555';
const CLIENT = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';

process.env.STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.ENTRA_CLIENT_ID = CLIENT;
process.env.ENTRA_TENANT_ID = TENANT;
process.env.ENTRA_AUTHORITY = `${BASE}/mock/entra`;
process.env.DEBUG_RESPONSE = 'true';
process.env.SEARCH_CACHE_MS = '0';                               // the search reads what was saved a moment ago
if (!process.env.NO_AI) {
  process.env.DOCINTEL_ENDPOINT = `${BASE}/mock/di`;
  process.env.DOCINTEL_KEY = 'k';
  process.env.AZURE_OPENAI_ENDPOINT = `${BASE}/mock/aoai`;
  process.env.AZURE_OPENAI_KEY = 'k';
  process.env.AZURE_OPENAI_DEPLOYMENT = 'mock-mini';
}
if (process.env.PAGE_LIMIT) process.env.DAILY_PAGE_LIMIT_PER_USER = process.env.PAGE_LIMIT;
// Error tracking: who may open the Errors list and is emailed, and the mailbox the emails go from.
const ADMIN = 'boss@tsgtest.com';
if (!process.env.NO_MAIL) {
  process.env.ADMIN_EMAILS = ` ${ADMIN.toUpperCase()} `;        // as someone might type it
  process.env.GRAPH_TENANT_ID = TENANT;
  process.env.GRAPH_CLIENT_ID = 'mail-app';
  process.env.GRAPH_CLIENT_SECRET = 'mail-secret';
  process.env.GRAPH_SENDER_UPN = 'notices@tsgtest.com';
  process.env.GRAPH_LOGIN_ENDPOINT = `${BASE}/mock/graph/login`;
  process.env.GRAPH_ENDPOINT = `${BASE}/mock/graph/v1.0`;
}
const PD_APP = { id: 'pd-client-id', secret: 'pd-client-secret' };
if (!process.env.NO_PD) {
  process.env.PIPEDRIVE_CLIENT_ID = PD_APP.id;
  process.env.PIPEDRIVE_CLIENT_SECRET = PD_APP.secret;
  process.env.PIPEDRIVE_OAUTH_BASE = `${BASE}/mock/pd`;
  process.env.PIPEDRIVE_API_BASE = `${BASE}/mock/pd`;
  process.env.PIPEDRIVE_PAGE_SIZE = '3';        // small, so the checks see more than one page
}

// The Market Survey tool's storage (its client templates and Team Directory), read for the Survey box at
// Generate. Stood in for below; NO_SURVEY=1 leaves it unconfigured.
// (an account key, as a connection that may write has; /mock/survey?sas=ro makes it a read-only shared access signature)
const SURVEY_CONN = 'SurveyStandIn=true;AccountKey=stand-in';
const SURVEY_CONN_RO = 'SurveyStandIn=true;SharedAccessSignature=sv=2024-11-04&ss=b&srt=co&sp=rl&sig=stand-in';
if (!process.env.NO_SURVEY) process.env.SURVEY_STORAGE_CONNECTION_STRING = SURVEY_CONN;

// Monday.com is stood in for at /mock/monday. It stays "not set up" (no token) until a check
// turns it on with /mock/monday?on=1, and /mock/reset turns it off again.
process.env.MONDAY_API_URL = `${BASE}/mock/monday/v2`;
delete process.env.MONDAY_API_TOKEN;

/* ── Table Storage, in memory, with the real service's limits ── */
const tables = new Map();
const broken = new Set();   // tables made to fail: /mock/break?table=…
const fail = (statusCode, message) => Object.assign(new Error(message), { statusCode });
const keyOf = e => `${e.partitionKey}\u0000${e.rowKey}`;
function checkEntity(e) {
  if (typeof e.partitionKey !== 'string' || typeof e.rowKey !== 'string' || !e.rowKey) throw fail(400, 'PropertiesNeedValue');
  if (/[\/\\#?\u0000-\u001f]/.test(e.partitionKey + e.rowKey)) throw fail(400, 'OutOfRangeInput: key characters');
  let total = 0;
  for (const [k, v] of Object.entries(e)) {
    if (typeof v === 'string') { if (v.length > 32 * 1024) throw fail(400, `PropertyValueTooLarge: ${k} (${v.length} chars)`); total += v.length * 2; }
    else if (v !== null && typeof v === 'object') throw fail(400, `InvalidInput: ${k} is not a simple value`);
  }
  if (total > 1024 * 1024) throw fail(413, 'EntityTooLarge');
}
class TableClient {
  constructor(name) { this.name = name; }
  static fromConnectionString(conn, name) { return new TableClient(name); }
  get rows() { if (broken.has(this.name)) throw fail(500, 'the storage service is not answering'); const t = tables.get(this.name); if (!t) throw fail(404, 'TableNotFound'); return t; }
  async createTable() { if (tables.has(this.name)) throw fail(409, 'TableAlreadyExists'); tables.set(this.name, new Map()); }
  async getEntity(pk, rk) { const e = this.rows.get(`${pk}\u0000${rk}`); if (!e) throw fail(404, 'ResourceNotFound'); return Object.assign({}, e); }
  write(e, mode, etag) {
    checkEntity(e);
    const old = this.rows.get(keyOf(e));
    if (etag && etag !== '*' && (!old || old.etag !== etag)) throw fail(412, 'UpdateConditionNotSatisfied');
    const next = Object.assign(mode === 'Merge' && old ? Object.assign({}, old) : {}, e, { etag: crypto.randomUUID(), timestamp: new Date().toISOString() });
    this.rows.set(keyOf(e), next);
  }
  async createEntity(e) { if (this.rows.has(keyOf(e))) throw fail(409, 'EntityAlreadyExists'); this.write(e, 'Replace'); }
  async updateEntity(e, mode = 'Merge', options = {}) { if (!this.rows.has(keyOf(e))) throw fail(404, 'ResourceNotFound'); this.write(e, mode, options.etag); }
  async upsertEntity(e, mode = 'Merge') { this.write(e, mode); }
  async deleteEntity(pk, rk) { if (!this.rows.delete(`${pk}\u0000${rk}`)) throw fail(404, 'ResourceNotFound'); }
  listEntities(options = {}) {
    const filter = (options.queryOptions && options.queryOptions.filter) || '';
    const m = /^PartitionKey eq '((?:[^']|'')*)'$/.exec(filter);
    const by = /^readBy eq '((?:[^']|'')*)'$/.exec(filter);
    if (filter && !m && !by) throw fail(400, `the stand-in does not understand the filter: ${filter}`);
    const pk = m ? m[1].replace(/''/g, "'") : null;
    const reader = by ? by[1].replace(/''/g, "'") : null;
    const list = Array.from(this.rows.values()).filter(e => (pk === null || e.partitionKey === pk) && (reader === null || e.readBy === reader))
      .sort((a, b) => (keyOf(a) < keyOf(b) ? -1 : 1)).map(e => Object.assign({}, e));
    return (async function* () { for (const e of list) yield e; })();
  }
  async submitTransaction(actions) {
    if (!actions.length) throw fail(400, 'InvalidInput: empty transaction');
    if (actions.length > 100) throw fail(400, 'InvalidInput: more than 100 operations');
    const pks = new Set(actions.map(a => a[1].partitionKey));
    if (pks.size !== 1) throw fail(400, 'CommandsInBatchActOnDifferentPartitions');
    if (new Set(actions.map(a => keyOf(a[1]))).size !== actions.length) throw fail(400, 'InvalidDuplicateRow');
    const before = new Map(this.rows);
    try {
      for (const [op, e, mode] of actions) {
        if (op === 'upsert') this.write(e, mode || 'Merge');
        else if (op === 'delete') { if (!this.rows.delete(keyOf(e))) throw fail(404, 'ResourceNotFound'); }
        else if (op === 'create') { if (this.rows.has(keyOf(e))) throw fail(409, 'EntityAlreadyExists'); this.write(e, 'Replace'); }
        else if (op === 'update') { if (!this.rows.has(keyOf(e))) throw fail(404, 'ResourceNotFound'); this.write(e, mode || 'Merge'); }
        else throw fail(400, `unknown operation ${op}`);
      }
    } catch (err) { tables.set(this.name, before); throw err; }
  }
}

/* ── The Market Survey tool's container, in memory: what shared/surveylink.js reads, written the way that
   tool writes it (metadata values URI-encoded). /mock/survey?empty=1 empties it, ?fresh=1 fills it again, ?broken=1 makes it fail. ── */
const enc = o => Object.fromEntries(Object.entries(o).map(([k, v]) => [k, encodeURIComponent(String(v))]));
function surveyFresh() {
  const m = new Map();
  const put = (name, meta, body) => m.set(name, { buffer: Buffer.from(JSON.stringify(body || {})), metadata: meta ? enc(meta) : {}, lastModified: new Date('2026-11-20T15:00:00Z') });
  put('templates/a1b2c3/tpl-office.json', { name: 'Kelly Services | Market Survey', title: 'Market Survey', client: 'Kelly Services', industry: 'office', owner: 'Dev User', fields: 22, updated: 1764000000000 });
  put('templates/d4e5f6/tpl-retail.json', { name: 'Café Rio | Retail Survey', title: 'Retail Survey', client: 'Café Rio', industry: 'retail', owner: 'Second User', fields: 18, updated: 1765000000000 });
  put('templates/d4e5f6/tpl-odd.json', { name: 'Acme Labs | Market Survey', title: 'Market Survey', client: 'Acme Labs', industry: 'spaceport', owner: 'Second User' });
  put('templates/bad owner/tpl.json', { name: 'Not listed' });
  put('templates/a1b2c3/readme.txt', { name: 'Not a template' });
  put('surveys/a1b2c3/s1.json', { title: 'A survey, not a template' });
  // Client Profiles, as the Market Survey tool writes them: the list reads the metadata, the cheat sheet the document
  const profile = (id, d) => put('profiles/' + id + '.json', { name: d.name, aka: (d.aka || []).join('|'), asset: d.asset || '', updated: d.updatedAt }, Object.assign({ v: 1, id }, d));
  profile('11111111-1111-4111-8111-111111111111', { name: 'Northwind Dental', aka: ['Northwind'], asset: 'Retail with occasional office', notes: ['National dental group', 'Typically looking for 2,500-3,500 SF on a 10-year lease', 'Build-out is plumbing intensive'],
    comments: 'Northwind Dental is interested in the type of space, total SF and the co-tenants that share the lot.', updatedAt: 1766000000000, updatedBy: 'admin@tsgnational.com', secret: 'not passed on',
    req: { files: ['flyer', 'floorplan', 'photos'], filesNote: '', current: 'current', currentNote: 'existing Northwind offices', comp: 'yes', national: ['Bright Smile Dental', 'Oak Dental'], local: 'independent dental offices', unmet: 'yes', unmetNote: '', pages: ['financial'] } });
  profile('22222222-2222-4222-8222-222222222222', { name: 'Harbor Coffee', aka: ['Harbor Roasters'], asset: 'Retail', notes: ['Regional coffee roaster'], comments: 'Harbor Coffee is interested in delivery timing and the TI allowance.', updatedAt: 1766100000000,
    req: { files: ['flyer', 'photos'], current: 'current', comp: 'yes', national: [], local: 'independent coffee shops', unmet: 'yes', pages: [] },
    // what a new outreach project for this client starts with
    outreach: { anon: 'yes', anonNames: ['Harbor Coffee', 'HC Roasters'], anonDescribe: 'a regional coffee roaster', size: '1,800 - 2,400 SF', brokers: [{ name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'dana.broker@tsgnational.com' }], secret: 'not passed on' } });
  profile('33333333-3333-4333-8333-333333333333', { name: 'Quill Labs', aka: [], asset: '', notes: ['Looking at expansion, not relocation'], comments: '', updatedAt: 1766200000000, req: {} });
  put('profiles/not-a-profile.json', { name: 'Not listed' }, { name: 'Not listed' });
  put('profiles/44444444-4444-4444-8444-444444444444.json', { asset: 'No name: not listed' }, { asset: 'x' });
  put('settings/people.json', null, { people: [
    { name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'Dana.Broker@tsgnational.com' },
    { name: 'Alex Lead', phone: '214-555-0102', email: 'alex.lead@tsgnational.com' },
    { name: '' },
  ] });
  return m;
}
let surveyBlobs = surveyFresh();
let surveyBroken = false;
let surveyRefusesWrites = false;      // the storage answers a write as it does a connection that may only read
let surveyEtag = 0;
const surveyContainer = () => ({
  listBlobsFlat: ({ prefix }) => (async function* () {
    if (surveyBroken) throw fail(403, 'AuthorizationPermissionMismatch');
    for (const [name, b] of surveyBlobs) if (name.startsWith(prefix || '')) yield { name, metadata: Object.assign({}, b.metadata), properties: { lastModified: b.lastModified } };
  })(),
  getBlockBlobClient: name => ({
    downloadToBuffer: async () => { if (surveyBroken) throw fail(403, 'AuthorizationPermissionMismatch'); const b = surveyBlobs.get(name); if (!b) throw Object.assign(fail(404, 'BlobNotFound'), { code: 'BlobNotFound' }); return b.buffer; },
    // one read with the blob's version, and a write that goes through only against that version: what a template saved from Start Outreach uses
    download: async () => { if (surveyBroken) throw fail(403, 'AuthorizationPermissionMismatch'); const b = surveyBlobs.get(name); if (!b) throw Object.assign(fail(404, 'BlobNotFound'), { code: 'BlobNotFound' });
      return { etag: b.etag || '"0"', readableStreamBody: require('stream').Readable.from([b.buffer]) }; },
    uploadData: async (buf, o) => {
      if (surveyBroken || surveyRefusesWrites) throw fail(403, 'AuthorizationPermissionMismatch');
      const b = surveyBlobs.get(name), c = (o && o.conditions) || {};
      if (c.ifNoneMatch === '*' && b) throw fail(409, 'BlobAlreadyExists');
      if (c.ifMatch && (!b || (b.etag || '"0"') !== c.ifMatch)) throw fail(412, 'ConditionNotMet');
      surveyBlobs.set(name, { buffer: Buffer.from(buf), metadata: (b && b.metadata) || {}, lastModified: new Date(), etag: '"' + (++surveyEtag) + '"' });
    },
  }),
});

/* ── Blob Storage, in memory: the calls shared/files.js makes ── */
const blobs = new Map();   // name → { buffer, contentType }
const BlobServiceClient = {
  fromConnectionString: conn => String(conn).startsWith('SurveyStandIn=true') ? { getContainerClient: () => surveyContainer() } : ({
    getContainerClient: () => ({
      createIfNotExists: async () => {},
      getBlockBlobClient: name => ({
        uploadData: async (buf, o) => { blobs.set(name, { buffer: Buffer.from(buf), contentType: (o && o.blobHTTPHeaders && o.blobHTTPHeaders.blobContentType) || '' }); },
        downloadToBuffer: async () => { const b = blobs.get(name); if (!b) throw fail(404, 'BlobNotFound'); return b.buffer; },
        deleteIfExists: async () => { blobs.delete(name); },
      }),
      listBlobsFlat: ({ prefix }) => (async function* () { for (const name of Array.from(blobs.keys())) if (name.startsWith(prefix || '')) yield { name }; })(),
    }),
  }),
};

/* ── stub the Azure packages ── */
const routes = [];
const realLoad = Module._load;
Module._load = function (request) {
  if (request === '@azure/functions') return { app: { http: (name, opts) => routes.push(Object.assign({ name }, opts, { re: toRe(opts.route) })) } };
  if (request === '@azure/data-tables') return { TableClient };
  if (request === '@azure/storage-blob') return { BlobServiceClient };
  return realLoad.apply(this, arguments);
};
function toRe(route) {
  const names = [];
  const src = route.replace(/\/\{(\w+)\?\}/g, (_, n) => { names.push(n); return '(?:/([^/]+))?'; })
    .replace(/\{(\w+)\}/g, (_, n) => { names.push(n); return '([^/]+)'; });
  return { re: new RegExp('^/api/' + src + '$'), names };
}
for (const f of fs.readdirSync(path.join(ROOT, 'api/src/functions'))) require(path.join(ROOT, 'api/src/functions', f));

/* ── Microsoft sign-in: a signing key of our own, published where the API looks for the tenant's ── */
const { publicKey, privateKey } = crypto.generateKeyPairSync('rsa', { modulusLength: 2048 });
const other = crypto.generateKeyPairSync('rsa', { modulusLength: 2048 });     // a key the API has never heard of
const KID = 'test-key-1';
const b64 = v => Buffer.from(typeof v === 'string' ? v : JSON.stringify(v)).toString('base64url');
function token(claims, opts = {}) {
  const now = Math.floor(Date.now() / 1000);
  const body = Object.assign({
    aud: CLIENT, iss: `https://login.microsoftonline.com/${TENANT}/v2.0`, tid: TENANT, iat: now, nbf: now, exp: now + 3600,
    oid: crypto.createHash('sha1').update(String(claims.preferred_username || 'x')).digest('hex').slice(0, 32), name: 'Dev User',
  }, claims);
  const head = b64({ alg: opts.alg || 'RS256', typ: 'JWT', kid: opts.kid || KID });
  const data = `${head}.${b64(body)}`;
  const sig = crypto.sign('RSA-SHA256', Buffer.from(data), opts.wrongKey ? other.privateKey : privateKey).toString('base64url');
  return `${data}.${sig}`;
}

/* ── Document Intelligence and Azure OpenAI ── */
const diOps = new Map();
const mockLog = [];
let mailFails = false;
function pdfPages(buf) {
  const tmp = path.join(require('os').tmpdir(), 'mock-' + crypto.randomUUID() + '.pdf');
  fs.writeFileSync(tmp, buf);
  try {
    return execFileSync('pdftotext', ['-layout', tmp, '-'], { encoding: 'utf8' }).split('\f').map(s => s.trim()).filter(Boolean);
  } catch (e) { return null; } finally { fs.unlinkSync(tmp); }
}
function mockDocIntel(req, res, body, url) {
  const send = (status, obj, headers) => { res.writeHead(status, Object.assign({ 'content-type': 'application/json' }, headers)); res.end(JSON.stringify(obj || {})); };
  if (req.method === 'POST' && /:analyze$/.test(url.pathname)) {
    mockLog.push({ svc: 'di', bytes: body.length, q: url.search });
    if (/output=figures/.test(url.search)) return send(400, { error: { code: 'InvalidArgument', message: 'figures not offered' } });   // as an older service version answers
    if (body.subarray(0, 60).includes('FAILME')) return send(400, { error: { code: 'InvalidRequest', innererror: { code: 'UnsupportedContent', message: 'bad' } } });
    const id = crypto.randomUUID();
    let pages = body.subarray(0, 5).toString() === '%PDF-' ? (pdfPages(body) || [])
      : ['Scanned Flyer Plaza\n1 Image Way, Dallas, TX 75201\nAvailable: 4,200 SF\nAsking Rate: $31.00/SF NNN\nLeasing Contact: Sam Scan, Scan Realty, sam@scanrealty.com'];
    const m = /pages=1-(\d+)/.exec(decodeURIComponent(url.search)); if (m) pages = pages.slice(0, +m[1]);
    diOps.set(id, { pages, polls: 0 });
    return send(202, {}, { 'operation-location': `${BASE}/mock/di/documentintelligence/documentModels/prebuilt-layout/analyzeResults/${id}?api-version=x` });
  }
  const m = /analyzeResults\/([0-9a-f-]+)$/.exec(url.pathname);
  if (req.method === 'GET' && m) {
    const op = diOps.get(m[1]);
    if (!op) return send(404, { error: { code: 'NotFound' } });
    if (op.polls++ < 1) return send(200, { status: 'running' });
    let content = '', pages = [];
    op.pages.forEach((t, i) => { pages.push({ pageNumber: i + 1, spans: [{ offset: content.length, length: t.length }] }); content += t + '\n'; });
    return send(200, { status: 'succeeded', analyzeResult: { content, pages } });
  }
  send(404, {});
}
/* The stand-in for the model: reads the plain blocks the fixture reports are written in. */
function readBlocks(text) {
  const out = [];
  let page = null;
  const blocks = [];
  let cur = null;
  for (const raw of text.split('\n')) {
    const line = raw.trim();
    const pm = /^=== Page (\d+) ===$/.exec(line);
    if (pm) { page = +pm[1]; continue; }
    const am = /^(.+?),\s*([A-Za-z .'-]+),\s*([A-Z]{2})\s+(\d{5})$/.exec(line);
    if (am) { cur = { page, name: blocks.prevLine || '', street: am[1], city: am[2], state: am[3], zip: am[4], lines: [] }; blocks.push(cur); continue; }
    if (cur && line) cur.lines.push(line);
    blocks.prevLine = line;
  }
  for (const b of blocks) {
    const get = re => { for (const l of b.lines) { const m = re.exec(l); if (m) return m[1].trim(); } return null; };
    const contact = get(/^Leasing Contact:\s*(.+)$/i);
    let first = null, last = null, company = null, email = null;
    const data = [];
    const add = (key, value) => { if (value) data.push({ key, value }); };
    if (contact) {
      const parts = contact.split(',').map(s => s.trim());
      const who = (parts[0] || '').split(/\s+/);
      first = who[0] || null; last = who.slice(1).join(' ') || null;
      company = parts[1] || null;
      email = parts.find(p => /@/.test(p)) || null;
      add('brokerphone', parts.find(p => /^\(?\d{3}\)?[ .-]\d{3}[ .-]\d{4}$/.test(p)));
    }
    add('sf', (get(/^Available:\s*(.+)$/i) || '').split(';').map(s => s.trim().replace(/\s+-\s+/, ' | ')).filter(Boolean).join('\n'));
    add('rate', get(/^Asking Rate:\s*(.+)$/i));
    add('yearbuilt', get(/^Year Built:\s*(.+)$/i));
    add('propmanager', get(/^Property Manager:\s*(.+)$/i));
    add('owner', get(/^Owner:\s*(.+)$/i));
    add('parking', get(/^Parking:\s*(.+)$/i));
    add('availdate', get(/^Available Date:\s*(.+)$/i));
    out.push({ street: b.street, city: b.city, state: b.state, zip: b.zip, name: b.name && !/[:@]/.test(b.name) ? b.name : null, company, first, last, email, data, _page: b.page });
  }
  return out;
}
/* A reply, read the way a model would: a line that starts with a property's street and a colon
   is about that property; with one property asked about, the other lines are about it; with
   several, a line that names none has no clear owner. */
function readReply(user) {
  const known = [...user.matchAll(/^(\d+): ([^,\n]+)/gm)].map(m => ({ n: +m[1], street: m[2].trim() }));
  const email = user.slice(user.indexOf('<email>') + 7, user.lastIndexOf('</email>'));
  const attAt = email.indexOf('<attachment');
  // The whole thread is read, as the model is asked to: the newest message, and every earlier one
  // that the list "Who wrote the messages" does not give to the asking side. The newest comes
  // first, so where two messages give the same thing the newer one is the one taken.
  const whole = (attAt === -1 ? email : email.slice(0, attAt)).replace(/^(?:>\s?)+/gm, '');
  const who = [...user.matchAll(/^\d+\. .*: (ASKING side|answering side|side not known)/gm)].map(m => m[1]);
  const parts = whole.split(/\n(?=From: .*\n(?:Sent|Date|To|Subject): )|\n(?=On .{6,300} wrote:\n)/);
  const body = (who.length === parts.length ? parts.filter((part, i) => i === 0 || who[i] !== 'ASKING side') : parts.slice(0, 1))
    .map((part, i) => (i === 0 ? part : part.replace(/^(?:From|Sent|Date|To|Cc|Subject): .*$|^On .* wrote:$|^_{8,}$|^-{2,}.*-{2,}$/gm, ''))).join('\n');
  const subject = (/^Subject: (.*)$/m.exec(body) || [])[1] || '';
  const asked = known.filter(k => subject.toLowerCase().includes(k.street.toLowerCase()));
  const entries = new Map();
  const unassigned = [];
  const entry = (key, init) => { if (!entries.has(key)) entries.set(key, Object.assign({ known: null, street: null, city: null, state: null, zip: null, name: null, status: 'unknown', status_quote: null, elimination: null, elimination_quote: null, data: [], notes: [] }, init)); return entries.get(key); };
  const facts = (e, line) => {
    const add = (key, value) => { if (value && !e.data.some(d => d.key === key)) e.data.push({ key, value, quote: line }); };
    // the mistake: every suite handed over as items of its own (a "suite", an "sf" and a "rate" each) instead of lines of one value
    if (/SPLITSUITES/.test(line)) {
      for (const m of line.matchAll(/Suite (\w+)[^;]*?([\d,]+ SF)(?:[^;]*?(\$[\d.]+\/SF(?: (?:NNN|FS|MG))?))?/g)) {
        e.data.push({ key: 'suite', value: m[1], quote: line }, { key: 'sf', value: m[2], quote: line });
        if (m[3]) e.data.push({ key: 'rate', value: m[3], quote: line });
      }
      return;
    }
    const suites = [...line.matchAll(/Suite (\w+)[^;.]*?([\d,]+ SF)/g)].map(m => `Suite ${m[1]} | ${m[2]}`);
    add('sf', suites.length ? suites.join('\n') : (/([\d,]+ SF)\b/.exec(line) || [])[1]);
    // parking and signage as a model words them: praise, a count where the ratio is asked for, the ratio inside a sentence
    add('parking', (/((?:ample|plenty of|lots of)[^.;]*parking|parking ratio (?:of |is )[\d.]+\s*\/\s*1,000 SF|\d+ surface spaces)/i.exec(line) || [])[1]);
    add('signage', (/((?:good|great|excellent) signage|(?:monument|pylon|building|fascia)[^.;:]*signage[^.;]*)/i.exec(line) || [])[1]);
    add('rate', (/(\$[\d.]+\/SF(?: (?:NNN|FS|MG))?)/.exec(line) || /asking (\$[\d.]+ per square foot)/i.exec(line) || [])[1]);
    // the amounts as a model hands them over: with their unit and the words around them
    add('expenses', (/(\$[\d.]+(?:\/SF| per square foot) (?:in OPEX|for NNN expenses))/i.exec(line) || [])[1]);
    // "$29.50 NNN" is a rate with its lease type; "NNN is about $1,700 per month" is a monthly estimate, handed over with its period
    add('rate', (/asking (\$[\d.]+ (?:NNN|FS|MG))\b/i.exec(line) || [])[1]);
    add('expenses', (/NNN (?:is|are|runs?) (?:about |around )?(\$[\d,.]+ per month)/i.exec(line) || [])[1]);
    add('ti', (/TI of (\$[\d.]+-\$[\d.]+\/SF)/i.exec(line) || [])[1]);
    add('availdate', (/available (\d{4}-\d{2}-\d{2})/i.exec(line) || [])[1]);
    add('flyer', (/(https?:\/\/\S+?)[.)]?(?:\s|$)/.exec(line) || [])[1]);
    add('term', (/(\d+-\d+ year term)/i.exec(line) || [])[1]);
    if (/HALLUCINATE/.test(line)) e.data.push({ key: 'parking', value: '9/1,000 SF', quote: 'parking is nine per thousand' });
    // minute notes: a statement with no figure in it; plus the mistakes a model can make
    for (const sent of line.split(/(?<=[.!?])\s+/)) {
      const said = sent.replace(/^\d[^:]*:\s*/, '');
      if (/\b(landlord|owner|ownership|sublease|tours?|prefers?|requires?)\b/i.test(said) && !/[\d$]/.test(said)) e.notes.push({ text: '- ' + said, quote: said });
      else if (/\bdelivered\b/i.test(said)) e.notes.push({ text: said, quote: said });                    // a detail no field holds, figure or not
      else if (/^(great|excellent) (visibility|location)\b/i.test(said)) e.notes.push({ text: said, quote: said });   // the mistake: praise, kept as a note
      else if (/\b(landlord|owner) is asking\b/i.test(said)) e.notes.push({ text: said, quote: said });    // the mistake: the rate, said again as a note
    }
    if (/attached/i.test(line)) e.notes.push({ text: 'A flyer is attached to the email.', quote: line });
    if (/REPEATNOTE/.test(line)) e.notes.push({ text: (/(\$[\d.]+\/SF(?: (?:NNN|FS|MG))?)/.exec(line) || [])[1] || '', quote: line });
    if (/HALLUCINATE/.test(line)) e.notes.push({ text: 'The landlord is very motivated.', quote: 'the landlord told us he is motivated' });
    if (e.status === 'unknown') {
      const st = /nothing available|fully leased|no space|not available/i.test(line) ? 'non-affirmative' : /may |might |could /i.test(line) ? 'possible' : /available|we have|offering/i.test(line) ? 'affirmative' : 'unknown';
      if (st !== 'unknown') { e.status = st; e.status_quote = line; }
      // why it is out, when the reply says: only for a property that is out, and only from the reasons a reply can give
      if (st === 'non-affirmative') {
        const why = /fully leased|nothing available|no space/i.test(line) ? 'Availability Issues' : /landlord will not|ownership will not/i.test(line) ? 'Landlord Constraints' : /GUESSREASON/.test(line) ? 'Broker Removed' : null;
        if (why) { e.elimination = why; e.elimination_quote = line; }
      }
    }
  };
  for (const raw of body.split('\n')) {
    const line = raw.trim();
    if (!line || /^Subject:/.test(line) || /^(hi|hello|thanks|regards|best)\b/i.test(line)) continue;
    const k = known.find(x => line.toLowerCase().startsWith(x.street.toLowerCase() + ':') || line.toLowerCase().startsWith(x.street.toLowerCase().replace(/\bpkwy\b/, 'parkway') + ':'));
    if (k) { facts(entry('k' + k.n, { known: k.n }), line); continue; }
    // the mistake: a property given a second time, as an entry of its own, for another of its suites
    const k2 = /^ALSO /.test(line) && known.find(x => line.toLowerCase().startsWith('also ' + x.street.toLowerCase() + ':'));
    if (k2) { facts(entry('again' + k2.n + line, { known: k2.n }), line); continue; }
    const am = /(\d+ [A-Za-z0-9 .]+?), ([A-Za-z .]+), ([A-Z]{2}) (\d{5})/.exec(line);
    if (am && !known.some(x => x.street.toLowerCase() === am[1].toLowerCase())) { facts(entry('n' + am[1], { street: am[1], city: am[2], state: am[3], zip: am[4] }), line); continue; }
    if (am) { facts(entry('k' + known.find(x => x.street.toLowerCase() === am[1].toLowerCase()).n, { known: known.find(x => x.street.toLowerCase() === am[1].toLowerCase()).n }), line); continue; }
    if (!/[\d$]|available|leased|http/i.test(line)) continue;
    if (asked.length === 1) facts(entry('k' + asked[0].n, { known: asked[0].n }), line);
    else unassigned.push({ what: line.slice(0, 80), quote: line });
  }
  // attached flyers: the same blocks the report reader's stand-in understands
  for (const m of email.matchAll(/<attachment name="[^"]*">\n([\s\S]*?)\n<\/attachment>/g)) {
    for (const b of readBlocks(m[1])) {
      const k = known.find(x => x.street.toLowerCase() === b.street.toLowerCase());
      const e = k ? entry('k' + k.n, { known: k.n }) : entry('n' + b.street, { street: b.street, city: b.city, state: b.state, zip: b.zip, name: b.name });
      for (const d of b.data) if (d.key !== 'notes' && !e.data.some(x => x.key === d.key)) e.data.push({ key: d.key, value: d.value, quote: d.value.split('\n')[0] });
    }
  }
  // What the newest answering-side message does: an automatic reply, a question, a request to
  // talk, a hand-off. Read from that message only, as the model is asked to.
  const newest = (who.length === parts.length && who[0] === 'ASKING side' ? '' : parts[0] || '').split('\n').map(l => l.trim()).filter(l => l && !/^(?:From|Sent|Date|To|Cc|Subject):/.test(l));
  const lineOf = re => newest.find(l => re.test(l)) || null;
  const callLine = lineOf(/\b(give me a call|call me|call to discuss|hop on a call|set up a call|talk by phone|let'?s talk)\b/i);
  const refLine = lineOf(/\b(please (?:reach out to|contact)|is handled by|handles this|looping in)\b/i);
  const question = newest.find(l => /\?\s*$/.test(l) && !/let me know if you have (?:any )?questions/i.test(l) && l !== callLine) || null;
  const reply = {
    out_of_office: newest.some(l => /out of (?:the )?office|automatic reply|on vacation|away from the office/i.test(l)),
    question,
    call: callLine,
    call_phone: callLine ? ((/(\(?\d{3}\)?[\s.-]\d{3}[\s.-]\d{4})/.exec(newest.join(' ')) || [])[1] || null) : null,
    referral: refLine,
    referral_name: refLine ? ((/(?:reach out to|contact|handled by|looping in) ([A-Z][a-z]+ [A-Z][a-z]+)/.exec(refLine) || [])[1] || null) : null,
    referral_email: refLine ? ((/([\w.+-]+@[\w-]+\.[\w.]+\w)/.exec(refLine) || [])[1] || null) : null,
  };
  // Who to reach about each property, as a model would give it: the person the newest message
  // hands off to, or else whoever answered, with the number of their signature. And the mistakes a
  // model can make: a number that is nowhere in the email, and a person of the asking side.
  const phoneIn = text => ((/(?:^|[^\d])((?:\(\d{3}\)\s?|\d{3}[\s.-])\d{3}[\s.-]\d{4})/.exec(String(text).replace(/^.*\bfax\b.*$/gim, '')) || [])[1] || null);
  const writers = [...user.matchAll(/^\d+\. (.*?): (ASKING side|answering side|side not known)/gm)].map(m => ({ who: m[1], side: m[2] }));
  const person = w => { const m = /^(.*?)\s*(?:<([^>]*)>)?$/.exec(w.who === 'writer not named' ? '' : w.who) || []; return { name: (m[1] || '').trim() || null, email: m[2] || null }; };
  const at = writers.findIndex(w => w.side !== 'ASKING side');
  let contact = { contact_name: null, contact_email: null, contact_phone: null, contact_company: null, contact_quote: null };
  if (refLine && reply.referral_name) contact = { contact_name: reply.referral_name, contact_email: reply.referral_email, contact_phone: phoneIn(refLine), contact_company: null, contact_quote: refLine };
  else if (at !== -1) {
    const mine = writers.length === parts.length ? parts[at] : parts[0] || '';
    const p = person(writers[at]);
    contact = { contact_name: p.name, contact_email: p.email, contact_phone: phoneIn(mine), contact_company: null, contact_quote: mine.split('\n').find(l => phoneIn(l)) || null };
  }
  if (/WRONGPHONE/.test(whole)) contact.contact_phone = '555-000-9999';
  const asker = writers.find(w => w.side === 'ASKING side');
  if (/ASKERCONTACT/.test(whole) && asker) { const p = person(asker); contact = { contact_name: p.name, contact_email: p.email, contact_phone: phoneIn(parts[writers.indexOf(asker)] || ''), contact_company: null, contact_quote: null }; }
  return { properties: Array.from(entries.values()).map(e => Object.assign(e, contact)), unassigned, reply };
}
/* A follow-up, written the way a model would: from the first name, whether they replied, and what to ask for.
   Its wording differs from the standard wording, so a check can tell who wrote a draft. A message
   with an "ECHO:" line has that line written back, to stand in for a model that says what it should not. */
function writeFollowup(user) {
  const first = (/^Broker's first name: (.*)$/m.exec(user) || [])[1];
  const name = first && first !== 'not known' ? first : '';
  const replied = /^Has the broker replied: yes$/m.test(user);
  const asks = [...user.matchAll(/^- ([^\n:]+): (.+)$/gm)].map(m => ({ address: m[1], ask: m[2].split('; ') }));
  const echo = (/^ECHO: (.*)$/m.exec(user) || [])[1];
  if (echo) return { text: echo };
  const ask = asks.map(a => 'Could you send over the ' + a.ask.join(', ') + (asks.length > 1 ? ' for ' + a.address : '') + '?').join(' ');
  return { text: (replied ? (name ? name + ',\n\nThanks! ' : 'Thanks! ') + ask : (name ? 'Hi ' + name + ',\n\n' : '') + (/follow-up 2 of 2/.test(user) ? 'Circling back on this one for our client survey. ' : 'We would love to include your property in our client survey and need to confirm the details. ') + ask) + '\n\nThank you,\nSam Analyst' };
}
function mockOpenAI(req, res, body) {
  const send = (status, obj) => { res.writeHead(status, { 'content-type': 'application/json' }); res.end(JSON.stringify(obj)); };
  let p; try { p = JSON.parse(body.toString('utf8')); } catch (e) { return send(400, { error: { code: 'bad', message: 'json' } }); }
  const user = p.messages[1].content, schema = p.response_format.json_schema;
  mockLog.push({ svc: 'aoai', schema: schema.name, chars: user.length, strict: schema.strict });
  if (/AIDOWN/.test(user)) return send(500, { error: { code: 'InternalServerError', message: 'down' } });
  let out;
  if (schema.name === 'reply_properties') {
    out = readReply(user);
  } else if (schema.name === 'followup_draft') {
    out = writeFollowup(user);
  } else if (schema.name === 'outreach_properties') {
    out = { properties: readBlocks(user.slice(user.indexOf('<document>'))) };
  } else {
    // column matching: the titles the rules cannot place, placed the way a model would
    const cols = [...user.matchAll(/^(\d+): "([^"]*)"/gm)].map(m => ({ i: +m[1], h: m[2].toLowerCase() }));
    const find = re => cols.filter(c => re.test(c.h)).map(c => c.i).slice(0, 1);
    out = {};
    for (const key of Object.keys(schema.schema.properties)) out[key] = [];
    out.x_email = find(/reach them at|e-?mail/);
    out.x_contact = find(/^who to call$/);
    out.x_company = find(/^their shop$/);
    out.x_street = find(/^where$/);
    out.x_city = find(/^town$/);
    out.x_name = find(/^called$/);
    out.notes = find(/^broker notes$|^remarks from/);
    out.rate = find(/^what they want/);
    out.sf = find(/^how big/);
  }
  send(200, { choices: [{ finish_reason: 'stop', message: { content: JSON.stringify(out) } }] });
}

/* ── Pipedrive: the approval page, the token service, and the lists the API reads ── */
const PD_ME = { id: 7, name: 'Dana Broker', email: 'Dana.Broker@tsgtest.com', company_name: 'TSG Test Co' };
const PD_ORGS = { 11: 'Acme Logistics', 12: 'Borealis Health', 13: 'Cedar Retail Group' };
const PD_PEOPLE = [
  { id: 101, name: 'Ana Lopez', first_name: 'Ana', last_name: 'Lopez', owner_id: 7, org_id: 11, emails: [{ value: 'ana.lopez@acme.example', primary: true, label: 'work' }], marketing_status: 'subscribed' },
  { id: 102, name: 'Ben Okafor', first_name: 'Ben', last_name: 'Okafor', owner_id: 7, org_id: 12, emails: [{ value: 'ben.home@mail.example', primary: false }, { value: 'ben.okafor@borealis.example', primary: true }], marketing_status: 'no_consent' },
  { id: 103, name: 'Cy Tran', first_name: 'Cy', last_name: 'Tran', owner_id: 7, org_id: 11, emails: [] },                                                   // no email address
  { id: 104, name: 'Dee Unsub', first_name: 'Dee', last_name: 'Unsub', owner_id: 7, org_id: 13, emails: [{ value: 'dee@cedar.example', primary: true }], marketing_status: 'unsubscribed' },
  { id: 105, name: 'Eli Van Der Berg', first_name: null, last_name: null, owner_id: 7, org_id: null, emails: [{ value: 'eli@solo.example', primary: true }] },   // a name in one piece, no company
  { id: 106, name: 'Someone Else', first_name: 'Someone', last_name: 'Else', owner_id: 8, org_id: 12, emails: [{ value: 'else@borealis.example', primary: true }] }, // a colleague's contact
  { id: 107, name: 'Fay Ng', first_name: 'Fay', last_name: 'Ng', owner_id: 7, org_id: 13, emails: [{ value: 'fay.ng@cedar.example', primary: true }, { value: 'not an email', primary: false }] },
  { id: 108, name: 'Ana Lopez', first_name: 'Ana', last_name: 'Lopez', owner_id: 7, org_id: 11, emails: [{ value: 'ana.lopez@acme.example', primary: true }] },   // the same person entered twice
];
const pdFresh = () => ({ n: 0, codes: new Map(), access: new Set(), refresh: new Set(), deny: false, noConsent: false, ignoreOwner: false, orgsDown: false, busy: false, log: [] });
let pd = pdFresh();
function mockPipedrive(req, res, body, url) {
  const send = (status, obj, headers) => { res.writeHead(status, Object.assign({ 'content-type': 'application/json' }, headers)); res.end(obj === undefined ? '' : JSON.stringify(obj)); };
  const p = url.pathname.slice('/mock/pd'.length), q = url.searchParams;
  // switches for the checks:  /mock/pd/set?deny=1&noConsent=1&ignoreOwner=1&orgsDown=1&busy=1  ·  ?expire=1 (access tokens stop working)  ·  ?revoke=1 (the approval is withdrawn)
  if (p === '/set') {
    for (const k of ['deny', 'noConsent', 'ignoreOwner', 'orgsDown', 'busy']) if (q.has(k)) pd[k] = q.get(k) === '1';
    if (q.get('expire')) pd.access.clear();
    if (q.get('revoke')) { pd.access.clear(); pd.refresh.clear(); }
    return send(200, { ok: true });
  }
  if (p === '/log') return send(200, pd.log);

  if (p === '/oauth/authorize') {
    pd.log.push({ what: 'authorize', client: q.get('client_id'), redirect: q.get('redirect_uri') });
    if (q.get('client_id') !== PD_APP.id || !q.get('redirect_uri')) { res.writeHead(400, { 'content-type': 'text/plain' }); return res.end('unknown app'); }
    const back = new URL(q.get('redirect_uri'));
    if (pd.deny) back.searchParams.set('error', 'user_denied');
    else { const code = 'code-' + (++pd.n); pd.codes.set(code, q.get('redirect_uri')); back.searchParams.set('code', code); }
    if (q.get('state')) back.searchParams.set('state', q.get('state'));
    res.writeHead(302, { location: back.href }); return res.end();
  }
  const basicOk = () => req.headers.authorization === 'Basic ' + Buffer.from(`${PD_APP.id}:${PD_APP.secret}`).toString('base64');
  if (p === '/oauth/token' && req.method === 'POST') {
    const f = new URLSearchParams(body.toString('utf8'));
    pd.log.push({ what: 'token', grant: f.get('grant_type') });
    if (!basicOk()) return send(401, { success: false, error: 'invalid_client' });
    const issue = refresh => {
      const access = 'at-' + (++pd.n);
      pd.access.clear(); pd.access.add(access); pd.refresh.add(refresh);
      return send(200, { access_token: access, token_type: 'Bearer', expires_in: 3600, refresh_token: refresh, scope: 'base,contacts:read', api_domain: 'https://tsg-test.pipedrive.com' });
    };
    if (f.get('grant_type') === 'authorization_code') {
      const code = f.get('code');
      if (!pd.codes.has(code) || pd.codes.get(code) !== f.get('redirect_uri')) return send(400, { success: false, error: 'invalid_grant', message: 'Invalid authorization code' });
      pd.codes.delete(code);                       // a code works once
      return issue('rt-' + (++pd.n));
    }
    if (f.get('grant_type') === 'refresh_token') {
      if (!pd.refresh.has(f.get('refresh_token'))) return send(400, { success: false, error: 'invalid_grant', message: 'Invalid refresh token' });
      return issue(f.get('refresh_token'));
    }
    return send(400, { success: false, error: 'unsupported_grant_type' });
  }
  if (p === '/oauth/revoke' && req.method === 'POST') {
    const f = new URLSearchParams(body.toString('utf8'));
    pd.log.push({ what: 'revoke', known: pd.refresh.has(f.get('token')), basic: basicOk() });
    if (pd.refresh.delete(f.get('token'))) pd.access.clear();
    return send(200, {});
  }

  // the account's API: a current access token, or 401
  if (!pd.access.has(String(req.headers.authorization || '').replace(/^Bearer /, ''))) return send(401, { success: false, error: 'unauthorized access', errorCode: 401 });
  if (p === '/api/v1/users/me') return send(200, { success: true, data: PD_ME });
  if (p === '/api/v2/persons') {
    pd.log.push({ what: 'persons', owner: q.get('owner_id'), limit: q.get('limit'), cursor: q.get('cursor'), fields: q.get('include_fields') });
    if (pd.busy) return send(429, { success: false, error: 'rate limit' });
    if (q.get('include_fields') && pd.noConsent) return send(400, { success: false, error: 'include_fields: unknown field' });
    const all = PD_PEOPLE.filter(x => pd.ignoreOwner || !q.get('owner_id') || String(x.owner_id) === q.get('owner_id'));
    const at = parseInt(q.get('cursor') || '0', 10), n = parseInt(q.get('limit') || '100', 10);
    const data = all.slice(at, at + n).map(x => { const o = Object.assign({}, x); if (!q.get('include_fields')) delete o.marketing_status; return o; });
    return send(200, { success: true, data, additional_data: { next_cursor: at + n < all.length ? String(at + n) : null } });
  }
  if (p === '/api/v2/organizations') {
    pd.log.push({ what: 'organizations', ids: q.get('ids') });
    if (pd.orgsDown) return send(500, { success: false, error: 'down' });
    return send(200, { success: true, data: String(q.get('ids') || '').split(',').filter(id => PD_ORGS[id]).map(id => ({ id: +id, name: PD_ORGS[id] })), additional_data: { next_cursor: null } });
  }
  send(404, { success: false, error: 'not found' });
}

/* ── Monday.com: an account of many boards; board 77 has the three columns a broker sets, and an item per address ── */
const MONDAY_COLUMNS = [
  { id: 'name', title: 'Name', type: 'name', settings_str: '{}' },
  { id: 'aff', title: 'Affirmatives', type: 'status', settings_str: JSON.stringify({ labels: { 0: 'Possible Affirmative', 1: '*Affirmative', 2: '* Non-Affirmative', 5: '' }, labels_positions_v2: { 1: 0, 0: 1, 2: 2, 5: 3 }, labels_colors: { 0: { color: '#fdab3d' }, 1: { color: '#00c875' }, 2: { color: '#df2f4a' } } }) },
  { id: 'choice', title: 'Broker Choice', type: 'status', settings_str: JSON.stringify({ labels: { 0: 'Maybe', 1: 'Yes', 2: 'No', 5: 'Pending' }, labels_positions_v2: { 1: 0, 0: 1, 2: 2, 5: 3 }, labels_colors: { 0: { color: '#fdab3d' }, 1: { color: '#00c875' }, 2: { color: '#df2f4a' }, 5: { color: '#c4c4c4' } } }) },
  { id: 'elim', title: 'Elimination Reason', type: 'status', settings_str: JSON.stringify({ labels: { 0: 'Landlord Constraints', 7: 'Pending', 9: 'Too Small' }, labels_colors: { 0: { color: '#fdab3d' }, 7: { color: '#579bfc' } } }) },
  { id: 'notes', title: 'Notes', type: 'long_text', settings_str: '{}' },
  // what the response report writes, named as the Market Research Emails Board template names them
  { id: 'estatus', title: 'Email Status', type: 'status', settings_str: JSON.stringify({ labels: { 0: '*Email Sent', 1: '*Email Received' } }) },
  { id: 'erecv', title: 'Email Received Date', type: 'date', settings_str: '{}' },
  { id: 'sf', title: 'Square footage', type: 'text', settings_str: '{}' },
  { id: 'flink', title: 'Flyer Link', type: 'text', settings_str: '{}' },
  { id: 'ffile', title: 'Flyer Attachment', type: 'file', settings_str: '{}' },
  { id: 'cemail', title: 'Contact Email', type: 'email', settings_str: '{}' },
];
// What a column's value reads as (its `text`), from what was written to it.
function mondayText(column, val) {
  if (val == null || val === '') return '';
  if (typeof val === 'string') return val;
  if (column.type === 'status') return val.label || '';
  if (column.type === 'date') return val.date || '';
  if (column.type === 'link') return (val.text ? val.text + ' - ' : '') + (val.url || '');
  return val.text || '';
}
// What the account holds, newest first, as Monday lists it: mostly sub-item boards, docs and
// custom objects, with the boards people work on spread among them. The two boards the checks
// use are the oldest, on the fifth page of 200; one board shows on two pages, as one made
// while the list is read does. 101 workspaces: one more than a page of them.
const mondayBoard = (id, name, groups, type) => ({ id, name, url: `https://tsg.monday.example/boards/${id}`, board_kind: 'public', type: type || 'board', workspace: { id: '5' }, groups });
const MONDAY_OBJECTS = (() => {
  const list = [];
  for (let i = 0; i < 860; i++) {
    const type = i % 3 === 0 ? 'board' : ['sub_items_board', 'custom_object', 'sub_items_board', 'document'][i % 4];
    list.push(mondayBoard(String(1000 + i), type === 'board' ? `Project board ${i}` : `Subitems of ${i}`, [{ id: 'topics', title: 'Group Title' }], type));
  }
  list.splice(200, 0, list[198]);
  list.push(mondayBoard('77', 'Outreach board', [{ id: 'g1', title: 'Market' }]));
  list.push(mondayBoard('88', 'Dallas Retail 2019', [{ id: 'g_up', title: 'Uptown' }, { id: 'g_de', title: 'Deep Ellum' }]));
  return list;
})();
const MONDAY_WORKSPACES = [{ id: '5', name: 'Research Department' }].concat(Array.from({ length: 100 }, (_, i) => ({ id: String(600 + i), name: `Workspace ${i + 1}` })));
const mondayFresh = () => ({ on: false, columns: MONDAY_COLUMNS, items: [], log: [], fail: false, pageSize: 0, nextId: 9500, asked: [], failUpdates: false });
let mondayState = mondayFresh();
// A sign-in's display name, when a check does not give one: ana.lopez@… is Ana Lopez.
const nameOf = email => String(email).split('@')[0].split(/[._-]+/).filter(Boolean).map(w => w[0].toUpperCase() + w.slice(1)).join(' ');

/** Write column values to an item the way Monday does; the error it would answer with, or ''. */
function mondayWrite(item, cv, makeLabels) {
  for (const [col, val] of Object.entries(cv)) {
    const column = mondayState.columns.find(c => c.id === col);
    if (!column) return `column ${col} not found`;
    if (column.type === 'file') return 'file columns are not set this way';
    if (column.type === 'status' && val) {
      const labels = Object.values(JSON.parse(column.settings_str).labels || {});
      if (!labels.includes(val.label) && !makeLabels) return `This status label doesn't exist: ${val.label}`;
    }
    const text = mondayText(column, val);
    if (text) item.values[col] = text; else delete item.values[col];
  }
  return '';
}

function mockMonday(req, res, body, url) {
  const send = (status, data) => { res.writeHead(status, { 'content-type': 'application/json' }); res.end(JSON.stringify(data)); };
  if (url.pathname === '/mock/monday') {
    // ?on=1&items=addr|addr  &noChoice=1 (a board without a Broker Choice column)  &set=addr:colId:label  &fail=1
    // &pageSize=n (the board hands its items over n at a time)  &failUpdates=1 (an update cannot be posted)
    // → { on, items: [{ id, name, values, updates: [text], files: [{ column, name, size }] }], log, asked: [what was asked of it] }
    const q = url.searchParams;
    require(path.join(ROOT, 'api/src/functions/shares.js'))._resetBoards();   // what the API remembers of the board
    if (q.get('on')) {
      mondayState = mondayFresh();
      mondayState.on = true;
      process.env.MONDAY_API_TOKEN = 'mock-monday-token';
      if (q.get('noChoice')) mondayState.columns = MONDAY_COLUMNS.filter(c => c.id !== 'choice');
      mondayState.items = String(q.get('items') || '').split('|').filter(Boolean).map((name, i) => ({ id: String(9000 + i), name, values: {} }));
    }
    for (const one of q.getAll('set')) { const [name, col, ...rest] = one.split(':'); const it = mondayState.items.find(x => x.name === name); if (it) it.values[col] = rest.join(':'); }
    if (q.get('fail')) mondayState.fail = q.get('fail') === '1';
    if (q.get('pageSize')) mondayState.pageSize = parseInt(q.get('pageSize'), 10) || 0;
    if (q.get('failUpdates')) mondayState.failUpdates = q.get('failUpdates') === '1';
    return send(200, { on: mondayState.on, items: mondayState.items, log: mondayState.log, asked: mondayState.asked });
  }
  if (req.headers.authorization !== 'mock-monday-token') return send(401, { errors: [{ message: 'Not authenticated' }] });
  if (url.pathname.endsWith('/file')) {
    // A file for an item's File column, as the multipart endpoint takes it.
    const raw = body.toString('latin1');
    const m = /add_file_to_column\s*\(\s*item_id:\s*(\d+)\s*,\s*column_id:\s*\\?"([^"\\]+)/.exec(raw);
    const file = /name="variables\[file\]";\s*filename="([^"]*)"\r\n(?:[^\r\n]+\r\n)*\r\n([\s\S]*?)\r\n--/.exec(raw);
    const item = m && mondayState.items.find(x => x.id === m[1]);
    if (!item || !file) return send(200, { errors: [{ message: 'Item not found' }] });
    if (mondayState.fail) return send(200, { errors: [{ message: 'User unauthorized to perform action' }] });
    const name = Buffer.from(file[1], 'latin1').toString('utf8');
    (item.files = item.files || []).push({ column: m[2], name, size: file[2].length });
    item.values[m[2]] = ((item.values[m[2]] ? item.values[m[2]] + ', ' : '') + `https://tsg.monday.example/protected_static/1/resources/${item.files.length}/${encodeURIComponent(name)}`);
    mondayState.asked.push('file');
    return send(200, { data: { add_file_to_column: { id: String(700 + item.files.length) } } });
  }
  let q = {};
  try { q = JSON.parse(body.toString('utf8')); } catch (e) { return send(400, { errors: [{ message: 'bad body' }] }); }
  const query = String(q.query || ''), v = q.variables || {};
  if (/change_multiple_column_values/.test(query)) {
    if (mondayState.fail) return send(200, { errors: [{ message: 'User unauthorized to perform action' }] });
    const item = mondayState.items.find(x => x.id === String(v.item));
    if (!item || String(v.board) !== '77') return send(200, { errors: [{ message: 'Item not found' }] });
    const cv = JSON.parse(v.cv);
    const bad = mondayWrite(item, cv, /create_labels_if_missing/.test(query));
    if (bad) return send(200, { errors: [{ message: bad }] });
    mondayState.log.push({ item: item.name, cv });
    mondayState.asked.push('change');
    return send(200, { data: { change_multiple_column_values: { id: item.id } } });
  }
  if (/create_item/.test(query)) {
    if (mondayState.fail) return send(200, { errors: [{ message: 'User unauthorized to perform action' }] });
    if (String(v.board) !== '77') return send(200, { errors: [{ message: 'Board not found' }] });
    const item = { id: String(mondayState.nextId++), name: String(v.name), values: {} };
    const bad = mondayWrite(item, JSON.parse(v.cv || '{}'), /create_labels_if_missing/.test(query));
    if (bad) return send(200, { errors: [{ message: bad }] });
    mondayState.items.push(item);
    mondayState.log.push({ item: item.name, created: true, cv: JSON.parse(v.cv || '{}') });
    mondayState.asked.push('create');
    return send(200, { data: { create_item: { id: item.id } } });
  }
  if (/create_update/.test(query)) {
    const item = mondayState.items.find(x => x.id === String(v.item));
    if (!item) return send(200, { errors: [{ message: 'Item not found' }] });
    if (mondayState.failUpdates) return send(200, { errors: [{ message: 'User unauthorized to perform action' }] });
    // text_body: the update as plain text, the way Monday hands it back
    const text = String(v.body || '').replace(/<br\s*\/?>/gi, '\n').replace(/<\/p>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&').trim();
    (item.updates = item.updates || []).unshift(text);
    mondayState.asked.push('update');
    return send(200, { data: { create_update: { id: String(800 + item.updates.length) } } });
  }
  if (/updates\s*\(/.test(query)) {
    const item = mondayState.items.find(x => x.id === String((v.id || [])[0]));
    mondayState.asked.push('updates');
    return send(200, { data: { items: item ? [{ updates: (item.updates || []).map(t => ({ text_body: t })) }] : [] } });
  }
  // The board's items, a page at a time (the response report reads every page before it writes).
  const pageOf = (start) => {
    const n = mondayState.pageSize || parseInt((/limit:\s*(\d+)/.exec(query) || [])[1], 10) || 500;
    const cols = (v.cols || []).map(String);
    const items = mondayState.items.slice(start, start + n).map(it => ({ id: it.id, name: it.name, column_values: cols.map(c => ({ id: c, text: it.values[c] || '' })) }));
    return { cursor: start + n < mondayState.items.length ? 'at:' + (start + n) : null, items };
  };
  if (/next_items_page/.test(query)) {
    mondayState.asked.push('page');
    return send(200, { data: { next_items_page: pageOf(parseInt(String(v.cursor || '').replace('at:', ''), 10) || 0) } });
  }
  if (/items_page/.test(query) && /cursor/.test(query)) {
    if (String((v.id || [])[0]) !== '77') return send(200, { data: { boards: [] } });
    mondayState.asked.push('page');
    return send(200, { data: { boards: [{ items_page: pageOf(0) }] } });
  }
  if (/columns\s*\{\s*id\s+title\s+type\s*\}/.test(query)) {
    if (String((v.id || [])[0]) !== '77') return send(200, { data: { boards: [] } });
    return send(200, { data: { boards: [{ id: '77', url: 'https://tsg.monday.example/boards/77', columns: mondayState.columns.map(c => ({ id: c.id, title: c.title, type: c.type })) }] } });
  }
  if (/settings_str/.test(query)) {
    if (String((v.id || [])[0]) !== '77') return send(200, { data: { boards: [] } });
    return send(200, { data: { boards: [{ id: '77', url: 'https://tsg.monday.example/boards/77', columns: mondayState.columns,
      items_page: { items: mondayState.items.map(it => ({ id: it.id, name: it.name, column_values: mondayState.columns.filter(c => c.id !== 'name').map(c => ({ id: c.id, text: it.values[c.id] || '' })) })) } }] } });
  }
  if (/workspaces/.test(query)) {
    // A page at a time, as Monday gives it: the page asked for, of the size written in the query.
    const page = Math.max(1, parseInt(v.page, 10) || 1);
    const size = (re, d) => parseInt((re.exec(query) || [])[1], 10) || d;
    const slice = (list, n) => list.slice((page - 1) * n, page * n);
    return send(200, { data: { workspaces: slice(MONDAY_WORKSPACES, size(/workspaces\s*\(\s*limit:\s*(\d+)/, 25)), boards: slice(MONDAY_OBJECTS, size(/boards\s*\(\s*limit:\s*(\d+)/, 25)) } });
  }
  send(200, { errors: [{ message: 'the stand-in does not answer this query' }] });
}

/* ── the server ── */
const TYPES = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript', '.json': 'application/json', '.png': 'image/png', '.css': 'text/css' };
const server = http.createServer((req, res) => {
  const chunks = [];
  req.on('data', c => chunks.push(c));
  req.on('end', async () => {
    const body = Buffer.concat(chunks);
    const url = new URL(req.url, BASE);
    try {
      if (url.pathname === `/mock/entra/${TENANT}/discovery/v2.0/keys`) {
        const jwk = publicKey.export({ format: 'jwk' });
        res.writeHead(200, { 'content-type': 'application/json' });
        return res.end(JSON.stringify({ keys: [{ kty: 'RSA', use: 'sig', kid: KID, n: jwk.n, e: jwk.e }] }));
      }
      if (url.pathname === '/mock/token') {
        // ?email=…&name=…, and for the sign-in checks: &aud= &tid= &iss= &exp= (seconds from now) &wrongKey=1 &alg= &kid=
        const q = url.searchParams, claims = { preferred_username: q.get('email') || 'dev.user@tsgnational.com', name: q.get('name') || nameOf(q.get('email') || 'dev.user@tsgnational.com') };
        for (const k of ['aud', 'tid', 'iss']) if (q.get(k)) claims[k] = q.get(k);
        if (q.get('exp')) claims.exp = Math.floor(Date.now() / 1000) + parseInt(q.get('exp'), 10);
        res.writeHead(200, { 'content-type': 'application/json' });
        return res.end(JSON.stringify({ token: token(claims, { wrongKey: !!q.get('wrongKey'), alg: q.get('alg'), kid: q.get('kid') }), username: claims.preferred_username, name: claims.name }));
      }
      if (url.pathname.startsWith('/mock/di/')) return mockDocIntel(req, res, body, url);
      if (url.pathname.startsWith('/mock/aoai/')) return mockOpenAI(req, res, body);
      if (url.pathname.startsWith('/mock/pd/')) return mockPipedrive(req, res, body, url);
      if (url.pathname.startsWith('/mock/monday')) return mockMonday(req, res, body, url);
      // Microsoft Graph, for the error emails: the app's own sign-in, then sendMail.
      if (url.pathname === `/mock/graph/login/${TENANT}/oauth2/v2.0/token`) {
        const f = new URLSearchParams(body.toString('utf8'));
        const good = f.get('client_id') === 'mail-app' && f.get('client_secret') === 'mail-secret' && f.get('grant_type') === 'client_credentials';
        res.writeHead(good ? 200 : 401, { 'content-type': 'application/json' });
        return res.end(JSON.stringify(good ? { access_token: 'graph-app-token', expires_in: 3600 } : { error: 'invalid_client' }));
      }
      const sendMail = /^\/mock\/graph\/v1\.0\/users\/([^/]+)\/sendMail$/.exec(url.pathname);
      if (sendMail) {
        if (req.headers.authorization !== 'Bearer graph-app-token') { res.writeHead(401); return res.end('{}'); }
        if (mailFails) { res.writeHead(403, { 'content-type': 'application/json' }); return res.end(JSON.stringify({ error: { code: 'ErrorAccessDenied' } })); }
        const m = JSON.parse(body.toString('utf8')).message;
        mockLog.push({ svc: 'mail', from: decodeURIComponent(sendMail[1]), to: m.toRecipients.map(r => r.emailAddress.address), subject: m.subject, html: m.body.content });
        res.writeHead(202); return res.end();
      }
      if (url.pathname === '/mock/break') {       // ?table=Name makes that table fail; no table mends them all; ?mail=1 / ?mail=0 for the mailbox
        if (url.searchParams.get('mail')) mailFails = url.searchParams.get('mail') === '1';
        else if (url.searchParams.get('table')) broken.add(url.searchParams.get('table'));
        else broken.clear();
        res.writeHead(200); return res.end('ok');
      }
      if (url.pathname === '/mock/log') { res.writeHead(200, { 'content-type': 'application/json' }); return res.end(JSON.stringify(mockLog)); }
      if (url.pathname === '/mock/tables') {
        const dump = {}; for (const [n, t] of tables) dump[n] = Array.from(t.values());
        res.writeHead(200, { 'content-type': 'application/json' }); return res.end(JSON.stringify(dump));
      }
      if (url.pathname === '/mock/row') {         // POST { table, entity }: a row as an earlier version of the tool left it
        const { table, entity } = JSON.parse(body.toString('utf8') || '{}');
        if (!tables.has(table)) tables.set(table, new Map());
        tables.get(table).set(keyOf(entity), Object.assign({}, entity));
        res.writeHead(200); return res.end('ok');
      }
      if (url.pathname === '/mock/unown') {       // ?id=<project id>: the project as one saved before sign-in was required, with no owner
        const row = (tables.get('OutreachProjects') || new Map()).get(`project\u0000${url.searchParams.get('id')}`);
        if (row) { row.owner = ''; delete row.ownerClaimedAt; }
        res.writeHead(row ? 200 : 404); return res.end(row ? 'ok' : 'no such project');
      }
      if (url.pathname === '/mock/blobs') {
        res.writeHead(200, { 'content-type': 'application/json' });
        return res.end(JSON.stringify(Array.from(blobs, ([name, b]) => ({ name, size: b.buffer.length, contentType: b.contentType }))));
      }
      if (url.pathname === '/mock/survey') {
        if (url.searchParams.get('empty')) surveyBlobs = new Map();
        if (url.searchParams.get('fresh')) surveyBlobs = surveyFresh();
        if (url.searchParams.get('broken')) surveyBroken = url.searchParams.get('broken') === '1';
        if (url.searchParams.get('readonly')) surveyRefusesWrites = url.searchParams.get('readonly') === '1';
        if (url.searchParams.get('sas') && !process.env.NO_SURVEY) process.env.SURVEY_STORAGE_CONNECTION_STRING = url.searchParams.get('sas') === 'ro' ? SURVEY_CONN_RO : SURVEY_CONN;
        // ?put=<blob name> with a JSON body writes a blob as the Market Survey tool would (its email templates, say), with &meta=<JSON> beside it; ?get=<blob name> reads one
        if (url.searchParams.get('put')) surveyBlobs.set(url.searchParams.get('put'), { buffer: body, metadata: url.searchParams.get('meta') ? enc(JSON.parse(url.searchParams.get('meta'))) : {}, lastModified: new Date(), etag: '"' + (++surveyEtag) + '"' });
        if (url.searchParams.get('get')) { const b = surveyBlobs.get(url.searchParams.get('get')); res.writeHead(b ? 200 : 404, { 'content-type': 'application/json' }); return res.end(b ? b.buffer : 'null'); }
        res.writeHead(200, { 'content-type': 'application/json' });
        return res.end(JSON.stringify(Array.from(surveyBlobs.keys())));
      }
      if (url.pathname === '/mock/reset') {
        surveyBlobs = surveyFresh(); surveyBroken = false; surveyRefusesWrites = false;
        if (!process.env.NO_SURVEY) process.env.SURVEY_STORAGE_CONNECTION_STRING = SURVEY_CONN;
        for (const t of tables.values()) t.clear(); blobs.clear(); mockLog.length = 0; pd = pdFresh();
        mondayState = mondayFresh(); delete process.env.MONDAY_API_TOKEN; require(path.join(ROOT, 'api/src/functions/shares.js'))._resetBoards();
        broken.clear(); mailFails = false; require(path.join(ROOT, 'api/src/shared/errorlog'))._reset();
        res.writeHead(200); return res.end('ok');
      }

      if (url.pathname.startsWith('/api/')) {
        const route = routes.find(r => r.re.re.test(url.pathname) && r.methods.includes(req.method));
        if (!route) { res.writeHead(404, { 'content-type': 'application/json' }); return res.end(JSON.stringify({ ok: false, error: 'no such route' })); }
        const m = route.re.re.exec(url.pathname);
        const params = {}; route.re.names.forEach((n, i) => { if (m[i + 1] !== undefined) params[n] = decodeURIComponent(m[i + 1]); });
        const request = {
          method: req.method, url: url.href, params, query: url.searchParams, headers: new Headers(req.headers),
          arrayBuffer: async () => body.buffer.slice(body.byteOffset, body.byteOffset + body.length),
          text: async () => body.toString('utf8'),
          json: async () => JSON.parse(body.toString('utf8')),
        };
        const errors = [];
        const out = await route.handler(request, { error: (...a) => errors.push(a.join(' ')), log() {} });
        if (errors.length && process.env.VERBOSE) console.error(errors.join('\n'));
        res.writeHead(out.status || 200, out.headers || {});
        return res.end(out.body);
      }

      let file = path.join(ROOT, 'src', decodeURIComponent(url.pathname));
      if (!file.startsWith(path.join(ROOT, 'src'))) { res.writeHead(403); return res.end(); }
      if (!fs.existsSync(file) || fs.statSync(file).isDirectory()) file = path.join(ROOT, 'src/index.html');
      res.writeHead(200, { 'content-type': TYPES[path.extname(file)] || 'application/octet-stream' });
      res.end(fs.readFileSync(file));
    } catch (err) {
      res.writeHead(500, { 'content-type': 'text/plain' });
      res.end(String(err && err.stack));
    }
  });
});
server.listen(PORT, '127.0.0.1', () => console.log(`outreach dev server on ${BASE}`));
