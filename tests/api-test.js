'use strict';
/* Checks of the API on its own, against the local stand-in server:  node tests/api-test.js
   (the server must be running on PORT, default 4380; run.sh starts it). */
const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

const BASE = `http://127.0.0.1:${process.env.PORT || 4380}`;
let passed = 0, failed = 0;
const ok = (cond, what, detail) => {
  if (cond) { passed++; if (process.env.VERBOSE) console.log('  ok   ' + what); }
  else { failed++; console.log('  FAIL ' + what + (detail !== undefined ? '\n       ' + JSON.stringify(detail).slice(0, 600) : '')); }
};
const eq = (a, b, what) => ok(JSON.stringify(a) === JSON.stringify(b), what, { got: a, want: b });

const tok = async (q = '') => (await (await fetch(`${BASE}/mock/token?${q}`)).json()).token;
let ME;
async function api(method, url, body, opts = {}) {
  const headers = Object.assign({}, opts.headers);
  const token = opts.token === undefined ? ME : opts.token;
  if (token) headers['X-TSG-Auth'] = token;
  let payload = body;
  if (body && !(body instanceof Buffer)) { payload = JSON.stringify(body); headers['Content-Type'] = 'application/json'; }
  const res = await fetch(BASE + url, { method, headers, body: payload });
  const text = await res.text();
  let data; try { data = JSON.parse(text); } catch (e) { data = { raw: text }; }
  return { status: res.status, data };
}
const sheetFile = (rows, name = 'Sheet1') => {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows), name);
  return Buffer.from(XLSX.write(wb, { bookType: 'xlsx', type: 'buffer' })).toString('base64');
};
const sleep = ms => new Promise(r => setTimeout(r, ms));

async function readDocument(file, name, token) {
  const start = await api('POST', '/api/extract/start', fs.readFileSync(path.join(__dirname, 'fx', file)), { headers: { 'x-file-name': encodeURIComponent(name || file) }, token });
  if (start.status !== 202) return { start };
  let result;
  for (let i = 0; i < 20; i++) {
    result = await api('GET', '/api/extract/result/' + start.data.opId, null, { token });
    if (result.data.status !== 'running') break;
    await sleep(50);
  }
  const rows = [];
  for (const s of result.data.sections || []) {
    const m = await api('POST', '/api/extract/map', { text: s.text, fileName: name || file }, { token });
    if (!m.data.ok) return { start, result, mapError: m };
    rows.push(...m.data.rows);
  }
  return { start, result, rows };
}

(async () => {
  await fetch(BASE + '/mock/reset');
  ME = await tok('email=Dev.User@tsgnational.com&name=Dev%20User');
  const TEAMMATE = await tok('email=second.user@tsgnational.com&name=Second%20User');

  console.log('sign-in');
  {
    for (const [url, method] of [['/api/projects', 'GET'], ['/api/projects', 'POST'], ['/api/monday/boards', 'GET'], ['/api/respond', 'POST'],
      ['/api/extract/start', 'POST'], ['/api/extract/result/x', 'GET'], ['/api/extract/map', 'POST'], ['/api/extract/sheet', 'POST'],
      ['/api/projects/9999999999999-abcdef/properties', 'GET'], ['/api/projects/9999999999999-abcdef/properties', 'PUT'],
      ['/api/projects/9999999999999-abcdef/properties/abcdefgh', 'PATCH'], ['/api/projects/9999999999999-abcdef', 'DELETE']]) {
      const r = await api(method, url, method === 'GET' || method === 'DELETE' ? null : { x: 1 }, { token: null });
      ok(r.status === 401 && r.data.code === 'signin', `${method} ${url} needs sign-in`, r);
    }
    const cfg = await api('GET', '/api/config', null, { token: null });
    ok(cfg.status === 200 && cfg.data.entra.clientId && cfg.data.features.reader === true && cfg.data.fields.length > 50, '/api/config is open and lists what is set up', cfg.data.features);
    eq(cfg.data.fields.filter(f => /Est\. \(\$\/SF\/Yr\)$/.test(f.label)).map(f => [f.key, f.label, f.cat, f.type]),
      [['expenses', 'NNN Est. ($/SF/Yr)', 'financial', 'currency'], ['eest', 'E Est. ($/SF/Yr)', 'financial', 'currency'], ['janitorial', 'Janitorial Est. ($/SF/Yr)', 'financial', 'currency']],
      'the expense estimates a property can hold, each its own field: NNN, electric and janitorial');
    const bad = {
      'signed with another key': await tok('wrongKey=1'),
      'issued for another app': await tok('aud=someone-else'),
      'from another tenant': await tok('tid=99999999-2222-3333-4444-555555555555'),
      'from another issuer': await tok('iss=https://evil.example/v2.0'),
      'expired': await tok('exp=-4000'),
      'unknown key id': await tok('kid=nope'),
      'not a token': 'abc.def.ghi',
    };
    for (const [what, t] of Object.entries(bad)) {
      const r = await api('GET', '/api/projects', null, { token: t });
      ok(r.status === 401, `a token ${what} is refused`, r);
    }
    // "alg: none" with the signature dropped
    const parts = ME.split('.');
    const none = Buffer.from(JSON.stringify({ alg: 'none', typ: 'JWT', kid: 'test-key-1' })).toString('base64url') + '.' + parts[1] + '.';
    ok((await api('GET', '/api/projects', null, { token: none })).status === 401, 'an unsigned token is refused');
    // a changed body under a good signature
    const claims = JSON.parse(Buffer.from(parts[1], 'base64url').toString()); claims.preferred_username = 'boss@tsgnational.com';
    const forged = parts[0] + '.' + Buffer.from(JSON.stringify(claims)).toString('base64url') + '.' + parts[2];
    ok((await api('GET', '/api/projects', null, { token: forged })).status === 401, 'a token with a changed body is refused');
    ok((await api('GET', '/api/projects', null, { token: 'Bearer ' + ME })).status === 200, 'a good token is accepted (with or without "Bearer")');
    ok((await api('GET', '/api/projects', null, { token: await tok('exp=-120') })).status === 200, 'two minutes past expiry is within the allowed clock difference');
  }

  console.log('projects');
  let pid1;
  {
    const drafts = [{ email: 'Jane.Smith@cushwake.example', name: 'Jane', subject: '5700 Granite Pkwy' }, { email: 'oreyes@stream.example', name: 'Omar', subject: '1 Main St' }];
    const c = await api('POST', '/api/projects', { name: 'Dallas Office', owner: 'someone.else@evil.example', subjects: ['5700 Granite Pkwy', '1 Main St'], drafts });
    ok(c.data.ok && c.data.id, 'a project saves', c);
    pid1 = c.data.id;
    const list = await api('GET', '/api/projects');
    eq(list.data.projects.map(p => [p.name, p.owner, p.draftCount, p.propertyCount]), [['Dallas Office', 'dev.user@tsgnational.com', 2, 0]], 'it is saved under the signed-in person, whatever the request says');
    ok((await api('GET', '/api/projects?owner=second.user@tsgnational.com')).data.projects.length === 0, '?owner= narrows the list');
    ok((await api('GET', '/api/projects', null, { token: TEAMMATE })).data.projects.length === 1, 'a teammate sees the project');
    const p = await api('PATCH', '/api/projects/' + pid1, { openedEmails: ['jane.smith@cushwake.example'], notes: { 'a|b': 'call back' } });
    ok(p.data.ok, 'opened marks and notes still save', p);
    {
      // a reply's note moved to its property's Notes: taken off the reply, and the reply still counts as heard from
      await api('PATCH', '/api/projects/' + pid1, { notes: { 'c|d': 'moved soon', 'e|f': 'stays' } });
      const mv = await api('PATCH', '/api/projects/' + pid1, { notesMoved: ['c|d', 'never|there'] });
      const after = (await api('GET', '/api/projects/' + pid1)).data.project.notes;
      const kept = JSON.parse((await (await fetch(BASE + '/mock/tables')).json()).OutreachProjects.find(e => e.rowKey === pid1).notesMovedJson || '[]');
      eq([mv.data.ok, after['c|d'], after['e|f'], after['a|b'], kept], [true, undefined, 'stays', 'call back', ['c|d']], 'a moved note is taken off the reply and the reply is remembered; one that had no note is not', mv.data);
      await api('PATCH', '/api/projects/' + pid1, { notes: { 'e|f': '' } });
    }
    const put = await api('PUT', '/api/projects/' + pid1, { name: 'Dallas Office', subjects: ['x'], drafts }, { token: TEAMMATE });
    ok(put.data.ok, 'a regenerate updates the project', put);
    const got = await api('GET', '/api/projects/' + pid1);
    ok(got.data.project.owner === 'dev.user@tsgnational.com' && got.data.project.drafts[0].opened === true && got.data.project.notes['a|b'] === 'call back', 'the owner, opened marks and notes survive a regenerate', got.data.project);

    // completed marks: which reply of a thread was marked, so a later reply in it is pending again
    const key1 = 'jane.smith@cushwake.example|5700 granite pkwy', key2 = 'oreyes@stream.example|1 main st';
    let done = await api('PATCH', '/api/projects/' + pid1, { addCompleted: [key1, key2], completedAt: { [key1]: '2026-12-02T15:00:00Z', 'someone@else.example|x': '2026-01-01T00:00:00Z' } });
    let marks = (await api('GET', '/api/projects/' + pid1)).data.project;
    eq([done.data.ok, marks.completed.slice().sort(), marks.completedAt], [true, [key1, key2].sort(), { [key1]: '2026-12-02T15:00:00.000Z' }], 'a completed mark is kept with the time its reply was received; a mark given none has none');
    await api('PATCH', '/api/projects/' + pid1, { addCompleted: [key1], completedAt: { [key1]: '2026-12-05T09:30:00Z' } });
    eq((await api('GET', '/api/projects/' + pid1)).data.project.completedAt, { [key1]: '2026-12-05T09:30:00.000Z' }, 'marking a later reply of the thread moves the time on');
    await api('PATCH', '/api/projects/' + pid1, { removeCompleted: [key1, key2] });
    marks = (await api('GET', '/api/projects/' + pid1)).data.project;
    eq([marks.completed, marks.completedAt], [[], {}], 'a mark taken off takes its time with it');
  }

  console.log('what an outreach collects, and the survey it is for');
  {
    // The Market Survey tool's client templates and Team Directory, read from its storage.
    ok((await api('GET', '/api/survey/options', null, { token: null })).status === 401, 'the survey options need sign-in');
    let o = await api('GET', '/api/survey/options');
    eq(o.data.templates.map(t => [t.owner, t.id, t.name, t.client, t.title, t.industry, t.ownerName]), [
      ['d4e5f6', 'tpl-odd', 'Acme Labs | Market Survey', 'Acme Labs', 'Market Survey', '', 'Second User'],
      ['d4e5f6', 'tpl-retail', 'Café Rio | Retail Survey', 'Café Rio', 'Retail Survey', 'retail', 'Second User'],
      ['a1b2c3', 'tpl-office', 'Kelly Services | Market Survey', 'Kelly Services', 'Market Survey', 'office', 'Dev User'],
    ], 'client templates are listed A to Z, their names read as that tool writes them; other files, surveys and odd names are left out');
    ok(o.data.connected === true && o.data.templates[2].updatedAt === 1764000000000, 'each with when it was last saved', o.data.templates[2]);
    eq(o.data.people, [
      { name: 'Alex Lead', title: '', phone: '214-555-0102', email: 'alex.lead@tsgnational.com' },
      { name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'dana.broker@tsgnational.com' },
    ], 'the Team Directory, A to Z; a person with no name is left out');
    ok((await api('GET', '/api/config', null, { token: null })).data.features.surveyLink === true, '/api/config says the templates can be read');
    await fetch(BASE + '/mock/survey?broken=1');
    o = await api('GET', '/api/survey/options');
    ok(o.status === 502 && /client templates could not be read/.test(o.data.error) && /SURVEY_STORAGE_CONNECTION_STRING/.test(o.data.error), 'storage that refuses says which setting to check', o);
    await fetch(BASE + '/mock/survey?broken=0&empty=1');
    o = await api('GET', '/api/survey/options');
    eq([o.status, o.data.connected, o.data.templates, o.data.people], [200, true, [], []], 'an empty container: no templates and nobody in the directory');
    await fetch(BASE + '/mock/survey?fresh=1');
    const off = `http://127.0.0.1:${process.env.PORT_NOAI || 4381}`;
    const offMe = (await (await fetch(off + '/mock/token')).json()).token;
    const offOpts = await (await fetch(off + '/api/survey/options', { headers: { 'X-TSG-Auth': offMe } })).json();
    const offCfg = await (await fetch(off + '/api/config')).json();
    eq([offOpts.ok, offOpts.connected, offOpts.templates, offCfg.features.surveyLink], [true, false, [], false], 'where the Market Survey tool is not connected, the options say so and list nothing');

    // The Client Profiles, read from the same storage: the list from each blob's metadata, a profile opened one at a time.
    ok((await api('GET', '/api/clients', null, { token: null })).status === 401 && (await api('GET', '/api/clients/11111111-1111-4111-8111-111111111111', null, { token: null })).status === 401, 'the client profiles need sign-in');
    let cl = await api('GET', '/api/clients');
    eq([cl.status, cl.data.connected, cl.data.clients], [200, true, [
      { id: '22222222-2222-4222-8222-222222222222', name: 'Harbor Coffee', aka: ['Harbor Roasters'], asset: 'Retail', updatedAt: 1766100000000 },
      { id: '11111111-1111-4111-8111-111111111111', name: 'Northwind Dental', aka: ['Northwind'], asset: 'Retail with occasional office', updatedAt: 1766000000000 },
      { id: '33333333-3333-4333-8333-333333333333', name: 'Quill Labs', aka: [], asset: '', updatedAt: 1766200000000 },
    ]], 'client profiles are listed A to Z with their other spellings and asset type, read as that tool writes them; a file that is not a profile and a profile with no name are left out');
    cl = await api('GET', '/api/clients/11111111-1111-4111-8111-111111111111');
    eq([cl.status, cl.data.client], [200, { id: '11111111-1111-4111-8111-111111111111', name: 'Northwind Dental', aka: ['Northwind'], asset: 'Retail with occasional office',
      notes: ['National dental group', 'Typically looking for 2,500-3,500 SF on a 10-year lease', 'Build-out is plumbing intensive'], comments: 'Northwind Dental is interested in the type of space, total SF and the co-tenants that share the lot.',
      req: { files: ['flyer', 'floorplan', 'photos'], filesNote: '', current: 'current', currentNote: 'existing Northwind offices', comp: 'yes', national: ['Bright Smile Dental', 'Oak Dental'], local: 'independent dental offices', unmet: 'yes', unmetNote: '', pages: ['financial'] },
      outreach: { anon: '', anonNames: [], anonDescribe: '', size: '', brokers: [] }, updatedAt: 1766000000000 }], 'a profile is opened as the cheat sheet shows it: only what is known is passed on, not who saved it');
    cl = await api('GET', '/api/clients/22222222-2222-4222-8222-222222222222');
    eq(cl.data.client.outreach, { anon: 'yes', anonNames: ['Harbor Coffee', 'HC Roasters'], anonDescribe: 'a regional coffee roaster', size: '1,800 - 2,400 SF', brokers: [{ name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'dana.broker@tsgnational.com' }] },
      'and with what a new outreach project for the client starts with: anonymous and the names to keep out, its size requirement, its broker');
    cl = await api('GET', '/api/clients/33333333-3333-4333-8333-333333333333');
    eq([cl.data.client.comments, cl.data.client.req, cl.data.client.outreach], ['', { files: [], filesNote: '', current: '', currentNote: '', comp: '', national: [], local: '', unmet: '', unmetNote: '', pages: [] }, { anon: '', anonNames: [], anonDescribe: '', size: '', brokers: [] }], 'a profile with little on it is read with the rest empty');
    eq([(await api('GET', '/api/clients/99999999-9999-4999-8999-999999999999')).status, (await api('GET', '/api/clients/not-a-profile')).status, (await api('GET', '/api/clients/44444444-4444-4444-8444-444444444444')).status], [404, 404, 404],
      'an id with no profile, an id that is not one, and a file with no name under one are all not found');
    ok((await api('POST', '/api/clients', { name: 'X' })).status >= 400 && (await api('PUT', '/api/clients/11111111-1111-4111-8111-111111111111', { name: 'X' })).status >= 400 && (await api('DELETE', '/api/clients/11111111-1111-4111-8111-111111111111')).status >= 400,
      'nothing is written to a profile from here: there is no route that changes one');
    await fetch(BASE + '/mock/survey?broken=1');
    cl = await api('GET', '/api/clients');
    ok(cl.status === 502 && /client profiles could not be read/.test(cl.data.error) && /SURVEY_STORAGE_CONNECTION_STRING/.test(cl.data.error) && (await api('GET', '/api/clients/11111111-1111-4111-8111-111111111111')).status === 502, 'storage that refuses says which setting to check', cl);
    await fetch(BASE + '/mock/survey?broken=0&empty=1');
    cl = await api('GET', '/api/clients');
    eq([cl.status, cl.data.connected, cl.data.clients], [200, true, []], 'an empty container: no client profiles');
    await fetch(BASE + '/mock/survey?fresh=1');
    const offClients = await (await fetch(off + '/api/clients', { headers: { 'X-TSG-Auth': offMe } })).json();
    eq([offClients.ok, offClients.connected, offClients.clients, (await fetch(off + '/api/clients/11111111-1111-4111-8111-111111111111', { headers: { 'X-TSG-Auth': offMe } })).status], [true, false, [], 404], 'where the Market Survey tool is not connected, there are no client profiles');

    // The team's email templates, kept in the same storage: read for Start Outreach, and added to when a person saves an email of their own.
    const putDoc = doc => fetch(BASE + '/mock/survey?put=settings/emailtemplates.json', { method: 'POST', body: JSON.stringify(doc) });
    const getDoc = async () => (await fetch(BASE + '/mock/survey?get=settings/emailtemplates.json')).json();
    ok((await api('GET', '/api/templates', null, { token: null })).status === 401 && (await api('POST', '/api/templates', { client: 'X', type: 'Market Survey', body: 'Hi' }, { token: null })).status === 401, 'the email templates need sign-in, to read and to save');
    let tp = await api('GET', '/api/templates');
    eq([tp.status, tp.data.connected, tp.data.canSave, tp.data.general, tp.data.clients, (await api('GET', '/api/config', null, { token: null })).data.features.templateSave], [200, true, true, [], [], true], 'with none saved the lists are empty, and the site says a template can be saved from here');
    await putDoc({ v: 1, updatedAt: 1766300000000, general: [{ id: 'g1', type: 'Office', body: 'Hello NAME,\n\nADDRESS\n{sf} SF', fields: [{ key: 'sf', label: 'Approx. SF', blank: '____' }], source: 'admin', updatedAt: 1766300000000, updatedBy: 'admin@tsgnational.com', secret: 'x' }, { id: 'g2', type: '', body: 'no name' }],
      clients: { quilllabs: { name: 'Quill Labs', templates: [{ id: 'q1', type: 'Market Survey', body: 'Hi NAME,\nADDRESS\nQuill.', fields: [], source: 'admin', updatedAt: 1766300000000, updatedBy: 'admin@tsgnational.com' }] },
        harborcoffee: { name: 'Harbor Coffee', templates: [{ id: 'h1', type: 'Fair Market Value', body: 'Hi NAME,\nADDRESS\nHarbor.', fields: [], source: 'admin', updatedAt: 1766300000000, updatedBy: 'admin@tsgnational.com' }] }, 'Bad Key': { name: 'Not listed', templates: [{ id: 'b', type: 'X', body: 'x' }] }, empty: { name: 'Empty', templates: [] } } });
    tp = await api('GET', '/api/templates');
    eq([tp.data.general, tp.data.clients.map(c => [c.key, c.name, c.templates.map(x => x.type + ':' + x.id)])], [[{ id: 'g1', type: 'Office', body: 'Hello NAME,\n\nADDRESS\n{sf} SF', fields: [{ key: 'sf', label: 'Approx. SF', blank: '____' }], source: 'admin', updatedAt: 1766300000000, updatedBy: 'admin@tsgnational.com' }],
      [['harborcoffee', 'Harbor Coffee', ['Fair Market Value:h1']], ['quilllabs', 'Quill Labs', ['Market Survey:q1']]]], 'the general templates and each client\'s are read as that tool writes them, the clients A to Z; a template with no name, a client with none and a key that is not a name are left out');
    // a person saves an email of their own as a client's template
    let sv = await api('POST', '/api/templates', { client: 'northwind', type: ' Market  Survey ', body: 'Hi NAME,\r\n\r\nIs space available at:\r\nADDRESS\r\n\r\nThanks', fields: [{ key: 'sf', label: 'SF', blank: '__' }], id: 'chosen', source: 'admin' });
    eq([sv.status, sv.data.client, sv.data.template.type, sv.data.template.body, sv.data.template.fields, sv.data.template.source, sv.data.template.updatedBy, /^[A-Za-z0-9_-]{8,}$/.test(sv.data.template.id) && sv.data.template.id !== 'chosen'],
      [200, { key: 'northwinddental', name: 'Northwind Dental' }, 'Market Survey', 'Hi NAME,\n\nIs space available at:\nADDRESS\n\nThanks', [{ key: 'sf', label: 'SF', blank: '__' }], 'outreach', 'dev.user@tsgnational.com', true],
      'an email saved for a client is kept under its profile\'s name, whichever spelling was given, line for line, marked as saved from Outreach by the person signed in');
    sv = await api('POST', '/api/templates', { client: 'Northwind Dental', type: 'market survey', body: 'Hi NAME,\nADDRESS\nSecond.' });
    eq([sv.status, sv.data.code, /already a template for Market Survey/.test(sv.data.error)], [409, 'exists', true], 'a second one for the same project type is refused, in a word the page can read');
    sv = await api('POST', '/api/templates', { client: 'Northwind Dental', type: 'market survey', body: 'Hi NAME,\nADDRESS\nSecond.', replace: true });
    eq([sv.status, sv.data.template.body, sv.data.template.prev.body, sv.data.template.prev.fields.length, sv.data.template.type], [200, 'Hi NAME,\nADDRESS\nSecond.', 'Hi NAME,\n\nIs space available at:\nADDRESS\n\nThanks', 1, 'Market Survey'],
      'asked to replace it, the new one takes its place and the one before is kept with it for an admin to bring back');
    sv = await api('POST', '/api/templates', { client: 'Northwind', type: 'Fair Market Value', body: 'Hi NAME,\nADDRESS\nFMV.' });
    const sv2 = await api('POST', '/api/templates', { client: 'Acme Labs', type: 'Market Survey', body: 'Hi NAME,\nADDRESS\nAcme.' });
    let kept = await getDoc();
    eq([sv.status, sv2.status, sv2.data.client, Object.keys(kept.clients).sort(), kept.clients.northwinddental.templates.map(x => x.type), kept.general.length, kept.clients.quilllabs.templates[0].id],
      [200, 200, { key: 'acmelabs', name: 'Acme Labs' }, ['acmelabs', 'harborcoffee', 'northwinddental', 'quilllabs'], ['Market Survey', 'Fair Market Value'], 1, 'q1'],
      'another project type is kept beside it; a client with no profile is kept under the name given; what was there is left as it was');
    eq([(await api('POST', '/api/templates', { client: '', type: 'Market Survey', body: 'Hi' })).status, (await api('POST', '/api/templates', { client: 'Acme Labs', type: '', body: 'Hi' })).status, (await api('POST', '/api/templates', { client: 'Acme Labs', type: 'X', body: '   ' })).status,
      (await api('PUT', '/api/templates', { client: 'Acme Labs' })).status >= 400, (await api('DELETE', '/api/templates')).status >= 400], [400, 400, 400, true, true], 'a template needs a client, a project type and an email; there is no route here that changes or removes one');
    const both = await Promise.all([api('POST', '/api/templates', { client: 'One At Once', type: 'Market Survey', body: 'Hi NAME ADDRESS 1' }), api('POST', '/api/templates', { client: 'Two At Once', type: 'Market Survey', body: 'Hi NAME ADDRESS 2' })]);
    kept = await getDoc();
    eq([both.map(b => b.status), !!kept.clients.oneatonce, !!kept.clients.twoatonce], [[200, 200], true, true], 'two saved at the same moment are both kept');
    // a connection that may only read
    await fetch(BASE + '/mock/survey?sas=ro');
    tp = await api('GET', '/api/templates');
    sv = await api('POST', '/api/templates', { client: 'Read Only', type: 'Market Survey', body: 'Hi' });
    eq([tp.data.canSave, tp.data.general.length, (await api('GET', '/api/config', null, { token: null })).data.features.templateSave, sv.status, sv.data.code, /may write/.test(sv.data.error), !!(await getDoc()).clients.readonly],
      [false, 1, false, 409, 'readonly', true, false], 'with a connection that may only read, the templates are still read, the site says none can be saved, and a save is refused with the setting to change');
    await fetch(BASE + '/mock/survey?sas=key&readonly=1');
    sv = await api('POST', '/api/templates', { client: 'Read Only', type: 'Market Survey', body: 'Hi' });
    eq([sv.status, sv.data.code, !!(await getDoc()).clients.readonly], [409, 'readonly', false], 'and so is one the storage itself refuses');
    await fetch(BASE + '/mock/survey?readonly=0&broken=1');
    tp = await api('GET', '/api/templates');
    ok(tp.status === 502 && /email templates could not be read/.test(tp.data.error), 'storage that does not answer says which setting to check', tp);
    await fetch(BASE + '/mock/survey?broken=0&fresh=1');
    const offTpl = await (await fetch(off + '/api/templates', { headers: { 'X-TSG-Auth': offMe } })).json();
    const offSave = await fetch(off + '/api/templates', { method: 'POST', headers: { 'X-TSG-Auth': offMe, 'Content-Type': 'application/json' }, body: JSON.stringify({ client: 'X', type: 'Market Survey', body: 'Hi' }) });
    eq([offTpl.connected, offTpl.canSave, offTpl.general, offTpl.clients, offSave.status, (await (await fetch(off + '/api/config')).json()).features.templateSave], [false, false, [], [], 409, false], 'where the Market Survey tool is not connected there are no saved templates and none can be saved');

    // What a project took from its client's profile is kept with it, tidied, and changed with the project.
    {
      const P = '22222222-2222-4222-8222-222222222222';
      const took = { files: { want: 'flyerphotos', note: ' site plan too ' }, size: ' 1,800 - 2,400 SF ', brokers: [{ name: 'Dana Broker', email: 'Dana.Broker@tsgnational.com', extra: 1 }, { title: 'no name' }], anon: { names: ['HC Roasters', 'hc roasters', 'x'], describe: 'a regional coffee roaster' }, other: 1 };
      const c = await api('POST', '/api/projects', { name: 'Started From A Profile', subjects: ['1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '1 Main St' }], survey: { title: 'Market Survey', market: 'Dallas, TX', client: 'Harbor Coffee', size: '1,800 - 2,400 SF', files: { want: 'flyerphotos' } },
        profile: { id: P, at: 1766100000000, took, said: [{ item: 'size', kind: 'offer', was: '5,000 SF', now: '2,000 SF', at: 5 }, { item: 'size', kind: 'followed' }, { item: 'made up' }], extra: 1 } });
      let pj = (await api('GET', '/api/projects/' + c.data.id)).data.project;
      eq([pj.profile, pj.survey.files], [{ id: P, at: 1766100000000, took: { files: { want: 'flyerphotos', note: 'site plan too' }, size: '1,800 - 2,400 SF', brokers: [{ name: 'Dana Broker', title: '', phone: '', email: 'dana.broker@tsgnational.com' }], anon: { names: ['HC Roasters'], describe: 'a regional coffee roaster' } },
        said: [{ item: 'size', kind: 'offer', was: '5,000 SF', now: '2,000 SF', at: 5 }] }, { want: 'flyerphotos', note: '' }], 'a project keeps what it took from its client\'s profile, tidied, and what is still to be said of a change to it; a client may want the flyer with photos');
      let up = await api('PATCH', '/api/projects/' + c.data.id, { profile: { id: P, at: 1766200000000, took: { files: null, size: '', brokers: [], anon: null }, said: [] } });
      pj = (await api('GET', '/api/projects/' + c.data.id)).data.project;
      eq([up.data.ok, pj.profile, pj.survey.client], [true, { id: P, at: 1766200000000, took: { files: null, size: '', brokers: [], anon: null }, said: [] }, 'Harbor Coffee'], 'it is changed on its own, and the project\'s details stay as they are');
      up = await api('PUT', '/api/projects/' + c.data.id, { name: 'Started From A Profile', subjects: ['1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '1 Main St' }] });
      eq([(await api('GET', '/api/projects/' + c.data.id)).data.project.profile.at, (await api('PATCH', '/api/projects/' + c.data.id, { profile: { id: 'not-a-profile' } })).data.ok, (await api('GET', '/api/projects/' + c.data.id)).data.project.profile], [1766200000000, true, null],
        'generated again without it, it is kept; one that names no profile clears it');
      eq(['flyerphotos', 'floorplanphotos', 'all', 'everything'].map(w => require('../api/src/shared/plan').cleanFiles({ want: w })), [{ want: 'flyerphotos', note: '' }, { want: 'floorplanphotos', note: '' }, { want: 'all', note: '' }, null], 'the files a client wants can be the flyer with photos, the floor plan with photos, or all three');
      await api('DELETE', '/api/projects/' + c.data.id);
    }

    // Which email a project was started from is kept with it, and the admins are told of a new one started without a saved template.
    {
      const mails = async () => (await (await fetch(BASE + '/mock/log')).json()).filter(e => e.svc === 'mail' && /without a saved template/.test(e.subject));
      const before = (await mails()).length;
      const d1 = [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }];
      let c1 = await api('POST', '/api/projects', { name: 'Template From A Saved One', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'saved', kind: 'client', name: 'Northwind Dental', saved: true, extra: 1 } });
      eq([c1.data.ok, c1.data.templateNotice, (await api('GET', '/api/projects/' + c1.data.id)).data.project.template, (await mails()).length - before],
        [true, undefined, { source: 'saved', kind: 'client', name: 'Northwind Dental', type: '', saved: false }, 0], 'a project started from a saved template keeps which one, and nobody is emailed');
      let c2 = await api('POST', '/api/projects', { name: 'Template <Pasted> & Co', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'pasted', kind: 'client', name: 'ignored', type: 'Market Survey', saved: true, body: 'The email itself is never kept' } });
      let sent = await mails();
      const m = sent[sent.length - 1];
      eq([c2.data.templateNotice, sent.length - before, (await api('GET', '/api/projects/' + c2.data.id)).data.project.template], ['sent', 1, { source: 'pasted', kind: '', name: '', type: 'Market Survey', saved: true }],
        'a new project started from a pasted email keeps that it was, and whether it was saved as a template; the admins are emailed once');
      ok(m.to.join() === 'boss@tsgtest.com' && m.subject === 'Outreach: Template <Pasted> & Co was started without a saved template' && /Template &lt;Pasted&gt; &amp; Co/.test(m.html) && m.html.includes('dev.user@tsgnational.com') && /pasted text/.test(m.html)
        && /Yes, as the client’s Market Survey template/.test(m.html) && new RegExp('#/review\\?project=' + c2.data.id).test(m.html) && !/never kept/.test(m.html), 'the email names the project, who started it and whether the email was saved, links to the project, and holds none of the email\'s words', m);
      c2 = await api('PUT', '/api/projects/' + c2.data.id, { name: 'Template <Pasted> & Co', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'uploaded', saved: false } });
      eq([c2.data.ok, (await mails()).length - before, (await api('GET', '/api/projects/' + c2.data.id)).data.project.template], [true, 1, { source: 'uploaded', kind: '', name: '', type: '', saved: false }], 'generated again, the project keeps the email it is made from now, and nobody is emailed a second time');
      const c3 = await api('POST', '/api/projects', { name: 'Template Uploaded', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'uploaded' } });
      sent = await mails();
      ok(c3.data.templateNotice === 'sent' && sent.length - before === 2 && /an uploaded Word file/.test(sent[sent.length - 1].html) && /Saved as a template<\/td><td[^>]*>No</.test(sent[sent.length - 1].html), 'an uploaded one that was not saved says so', sent[sent.length - 1]);
      const c4 = await api('POST', '/api/projects', { name: 'Template Not Said', subjects: ['5700 Granite Pkwy'], drafts: d1 });
      const c5 = await api('POST', '/api/projects', { name: 'Template Odd', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'guessed' } });
      eq([c4.data.templateNotice, c5.data.templateNotice, (await api('GET', '/api/projects/' + c4.data.id)).data.project.template, (await api('GET', '/api/projects/' + c5.data.id)).data.project.template, (await mails()).length - before], [undefined, undefined, null, null, 2],
        'a project that does not say, or says something unknown, keeps nothing and emails nobody');
      await fetch(BASE + '/mock/break?mail=1');
      const c6 = await api('POST', '/api/projects', { name: 'Template While Mail Is Down', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'pasted' } });
      await fetch(BASE + '/mock/break?mail=0');
      eq([c6.data.ok, c6.data.templateNotice, !!c6.data.id], [true, 'failed', true], 'when the email cannot be sent the project is saved all the same');
      const offNew = await (await fetch(off + '/api/projects', { method: 'POST', headers: { 'X-TSG-Auth': offMe, 'Content-Type': 'application/json' }, body: JSON.stringify({ name: 'Template Off Site', subjects: ['5700 Granite Pkwy'], drafts: d1, template: { source: 'pasted' } }) })).json();
      eq([offNew.ok, offNew.templateNotice], [true, undefined], 'where the notices are not set up nobody is emailed, and the project is saved');
      for (const id of [c1.data.id, c2.data.id, c3.data.id, c4.data.id, c5.data.id, c6.data.id]) await api('DELETE', '/api/projects/' + id);
    }

    // What the email asked for, and the survey, kept with the project.
    const drafts = [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy' }];
    const checklist = [
      { text: 'Rental Rate and estimate of any additional expenses', keys: ['rate', 'expenses', 'madeup', 'rate'], high: true },
      { text: '  Parking Ratio:\n(? /1,000 SF) ', keys: ['parking'] },
      { text: 'parking ratio: (? /1,000 SF)', keys: [] },
      { text: 'Co-tenancy concerns', keys: [], high: 'yes' },
      { text: '', keys: ['sf'] },
      'not an item',
    ];
    const template = { owner: 'a1b2c3', id: 'tpl-office', name: 'Kelly Services | Market Survey', client: 'Kelly Services', title: 'Market Survey', industry: 'office' };
    const survey = { template: Object.assign({ logo: 'dropped' }, template), title: 'Market Survey', market: 'Dallas, TX', client: 'Kelly Services', size: '5,000 - 8,000 SF',
      brokers: [{ name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'Dana.Broker@tsgnational.com' }, { name: 'dana broker' }, { name: '' }, 'x'], extra: 'dropped' };
    const c = await api('POST', '/api/projects', { name: 'Collecting', subjects: ['5700 Granite Pkwy'], drafts, checklist, survey });
    ok(c.data.ok, 'a project saves with what it collects and its survey', c);
    let p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
    eq(p.checklist, [
      { text: 'Rental Rate and estimate of any additional expenses', keys: ['rate', 'expenses'], high: true },
      { text: 'Parking Ratio: (? /1,000 SF)', keys: ['parking'], high: false },
      { text: 'Co-tenancy concerns', keys: [], high: false },
    ], 'the checklist is kept tidied: unknown fields dropped, an item asked twice kept once, an empty one left out');
    eq(p.survey, { template, title: 'Market Survey', market: 'Dallas, TX', client: 'Kelly Services', size: '5,000 - 8,000 SF',
      brokers: [{ name: 'Dana Broker', title: 'Senior Associate', phone: '214-555-0101', email: 'dana.broker@tsgnational.com' }] }, 'the survey is kept: its template, details and brokers, each broker once');
    let listed = (await api('GET', '/api/projects')).data.projects.find(x => x.id === c.data.id);
    eq([listed.survey, listed.checklistCount], [{ title: 'Market Survey', market: 'Dallas, TX', client: 'Kelly Services', size: '5,000 - 8,000 SF', template: 'Kelly Services | Market Survey', industry: 'office' }, 3], 'the project list shows the survey and how many items are asked for');

    await api('PUT', '/api/projects/' + c.data.id, { name: 'Collecting', subjects: ['x'], drafts });
    p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
    ok(p.checklist.length === 3 && p.survey.market === 'Dallas, TX', 'a regenerate that does not send them keeps them', p);
    await api('PUT', '/api/projects/' + c.data.id, { name: 'Collecting', subjects: ['x'], drafts, checklist: [{ text: 'Rate', keys: ['rate'], high: true }], survey: { market: 'Austin, TX' } });
    p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
    eq([p.checklist.length, p.survey.market, p.survey.template, p.survey.brokers], [1, 'Austin, TX', null, []], 'a regenerate that sends them replaces them');
    let r = await api('PATCH', '/api/projects/' + c.data.id, { survey: null });
    p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
    eq([r.data.ok, p.survey, p.checklist.length], [true, null, 1], 'the survey can be cleared on its own');
    {
      // the files the client wants: kept with the survey, changed on their own, and listed with the project
      await api('PATCH', '/api/projects/' + c.data.id, { survey: { market: 'Austin, TX', client: 'Kelly Services', files: { want: 'floorplan', note: '  Site plan too,\twhen there is one ' } } });
      p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
      eq([p.survey.files, p.survey.market], [{ want: 'floorplan', note: 'Site plan too, when there is one' }, 'Austin, TX'], 'a survey says which files the client wants, and a line of instructions');
      let f = await api('PATCH', '/api/projects/' + c.data.id, { surveyFiles: { want: 'both', note: '' } });
      p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
      const listed = (await api('GET', '/api/projects')).data.projects.find(x => x.id === c.data.id);
      eq([f.data.ok, p.survey.files, p.survey.market, p.survey.client, listed.survey.files], [true, { want: 'both', note: '' }, 'Austin, TX', 'Kelly Services', { want: 'both', note: '' }],
        'it can be changed on its own: the rest of the details stay, and the list of projects carries it', f.data);
      f = await api('PATCH', '/api/projects/' + c.data.id, { surveyFiles: { want: 'everything', note: '' } });
      p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
      eq([f.data.ok, p.survey.files, p.survey.market], [true, undefined, 'Austin, TX'], 'a choice that is not one of the four says nothing, which clears it');
      await api('PATCH', '/api/projects/' + c.data.id, { surveyFiles: { want: 'photos' } });
      await api('PATCH', '/api/projects/' + c.data.id, { survey: null });
      await api('PATCH', '/api/projects/' + c.data.id, { surveyFiles: { want: 'photos', note: '' } });
      p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
      eq([p.survey.files, p.survey.client], [{ want: 'photos', note: '' }, ''], 'a project with no details yet can still say it');
      await api('PATCH', '/api/projects/' + c.data.id, { survey: null });
    }
    r = await api('PATCH', '/api/projects/' + c.data.id, { checklist: Array.from({ length: 45 }, (_, i) => ({ text: 'Item ' + i, keys: [] })) });
    p = (await api('GET', '/api/projects/' + c.data.id)).data.project;
    eq([r.data.ok, p.checklist.length, p.checklist[39].text], [true, 40, 'Item 39'], 'a checklist holds up to 40 items');

    const odd = (await api('POST', '/api/projects', { name: 'Odd', subjects: ['s'], drafts, survey: { template: { owner: '../x', id: 'y' } } })).data.id;
    eq((await api('GET', '/api/projects/' + odd)).data.project.survey, null, 'a survey with nothing usable in it is not kept');
    const plain = (await api('POST', '/api/projects', { name: 'Plain', subjects: ['s'], drafts })).data.id;
    p = (await api('GET', '/api/projects/' + plain)).data.project;
    listed = (await api('GET', '/api/projects')).data.projects.find(x => x.id === plain);
    eq([p.checklist, p.survey, listed.survey, listed.checklistCount], [[], null, null, 0], 'a project saved without them, as every earlier one was, has none');
    for (const id of [c.data.id, odd, plain]) await api('DELETE', '/api/projects/' + id);   // the checks below expect the first project alone
  }

  console.log('property records');
  {
    const base = `/api/projects/${pid1}/properties`;
    ok((await api('GET', '/api/projects/0000000000000-zzzzzz/properties')).status === 404, 'records of a project that does not exist: 404');
    ok((await api('GET', '/api/projects/not-an-id/properties')).status === 404, 'a malformed project id: 404');
    const rows = [
      { pid: 'row-aaaaaa', row: { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: 'jane.smith@cushwake.example', city: 'Plano', state: 'TX', zip: '75024' },
        data: { sf: 'Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', rate: '$38.00 + NNN', yearbuilt: '2001', nonsense: 'dropped', name: 'not from data' },
        extra: { 'CoStar ID': '12345' }, source: { kind: 'ai-document', file: 'blocks.pdf', page: 1 } },
      { pid: 'row-bbbbbb', row: { address: '1 Main St', email: 'oreyes@stream.example', firstName: 'Omar', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'layout.pdf' } },
      { pid: 'row-cccccc', row: { address: '42 Lake Rd', propertyName: 'Lakeside Center', city: 'Frisco', state: 'TX', zip: '75034' } },
      { row: { city: 'Nowhere' } },
    ];
    const put = await api('PUT', base, { properties: rows });
    eq([put.data.saved, put.data.kept, put.data.removed], [3, 0, 0], 'a list saves; a row with no address or name is left out');
    let got = (await api('GET', base, null, { token: TEAMMATE })).data;
    eq(got.properties.map(p => p.pid), ['row-aaaaaa', 'row-bbbbbb', 'row-cccccc'], 'a teammate reads the records, in the order of the list');
    const a = got.properties[0];
    eq(a.values, { sf: 'Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', rate: '$38.00 + NNN', yearbuilt: '2001', name: 'Granite Park Three', address: '5700 Granite Pkwy, Plano, TX 75024', brokerco: 'Cushman & Wakefield', brokername: 'Jane Smith', brokeremail: 'jane.smith@cushwake.example' }, 'values carry the hidden data and the survey fields written from the row');
    eq([a.extra, a.source.kind, a.source.file, a.source.page, a.source.by, a.createdBy], [{ 'CoStar ID': '12345' }, 'ai-document', 'blocks.pdf', 1, 'dev.user@tsgnational.com', 'dev.user@tsgnational.com'], 'extra columns and the source are kept');
    ok(got.properties[1].values.name === '1 Main St', 'a property with no name is named by its street for the survey');
    ok((await api('GET', '/api/projects')).data.projects[0].propertyCount === 3, 'the project shows how many properties it holds');

    // a teammate corrects the record
    let patch = await api('PATCH', `${base}/row-aaaaaa`, { row: { email: 'jane@cushwake.example' }, data: { rate: '$39.00 SF/Year/NNN', term: '5 years', yearbuilt: '', bogus: 'x' }, status: 'affirmative' }, { token: TEAMMATE });
    ok(patch.data.ok, 'a teammate can correct a record', patch);
    const pr = patch.data.property;
    eq([pr.row.email, pr.data.rate, pr.data.term, pr.data.yearbuilt, pr.data.bogus, pr.status, pr.updatedBy], ['jane@cushwake.example', '$39.00 + NNN', '5 years', undefined, undefined, 'affirmative', 'second.user@tsgnational.com'], 'the change is saved, tidied like an imported value, and signed');
    eq(Object.keys(pr.meta).sort(), ['email', 'rate', 'status', 'term', 'yearbuilt'], 'each changed value is marked as edited');
    ok(pr.meta.rate.src === 'edit' && pr.meta.rate.by === 'second.user@tsgnational.com' && pr.values.brokeremail === 'jane@cushwake.example', 'with who changed it; the survey fields follow the row');
    ok((await api('PATCH', `${base}/row-aaaaaa`, { data: { term: '5 years' } })).data.property.updatedBy === 'second.user@tsgnational.com', 'saving the same value again changes nothing');
    ok((await api('PATCH', `${base}/row-zzzzzz`, { data: { term: '1' } })).status === 404, 'a record that does not exist: 404');
    ok((await api('PATCH', `${base}/row-cccccc`, { row: { address: '', propertyName: '' } })).status === 400, 'a record cannot lose both its address and its name');

    // the sender regenerates from the list in their browser, which still has the old email and rate
    rows[0].data.rate = '$38.00 + NNN'; rows[0].data.parking = '4.5/1,000 SF';
    rows[1].row.firstName = 'Omar J.';
    const again = await api('PUT', base, { properties: rows.slice(0, 2) });
    eq([again.data.saved, again.data.kept, again.data.removed], [2, 0, 1], 'sending the list again: a property dropped from it is removed');
    got = (await api('GET', base)).data;
    const a2 = got.properties[0];
    eq([a2.row.email, a2.data.rate, a2.data.term, a2.data.yearbuilt, a2.data.parking, a2.status, a2.createdBy], ['jane@cushwake.example', '$39.00 + NNN', '5 years', undefined, '4.5/1,000 SF', 'affirmative', 'dev.user@tsgnational.com'], 'what the team changed by hand is kept; new values from the list come in');
    ok(got.properties[1].row.firstName === 'Omar J.', 'a value nobody edited in the record follows the list');

    // the browser lost its ids (Start over, same report): matched by address, not doubled
    const lost = await api('PUT', base, { properties: [{ row: Object.assign({}, rows[0].row) }, { pid: 'row-dddddd', row: { address: '1 MAIN ST.', zip: '75201', email: 'x@y.example' } }, { row: { address: '900 Oak Ave', zip: '75038' } }] });
    eq([lost.data.saved, lost.data.kept, lost.data.removed], [3, 0, 0], 'rows without their ids are matched to their records by address');
    got = (await api('GET', base)).data;
    eq(got.properties.map(p => p.pid).slice(0, 2), ['row-aaaaaa', 'row-bbbbbb'], 'so the records keep their ids');
    ok(got.properties[0].data.term === '5 years', 'and what was collected');
    // a list that no longer has an edited property: the record stays
    const drop = await api('PUT', base, { properties: [{ pid: 'row-bbbbbb', row: rows[1].row }] });
    eq([drop.data.saved, drop.data.kept, drop.data.removed], [1, 1, 1], 'a property the team has worked on is not removed with the list');
    ok((await api('GET', '/api/projects')).data.projects[0].propertyCount === 2, 'and still counts');

    // two people at once
    const before = (await api('GET', base)).data.properties.find(p => p.pid === 'row-bbbbbb');
    const [x, y] = await Promise.all([api('PATCH', `${base}/row-bbbbbb`, { data: { term: '3 years' } }), api('PATCH', `${base}/row-bbbbbb`, { data: { ltype: 'NNN' } }, { token: TEAMMATE })]);
    ok([x.status, y.status].every(s => s === 200 || s === 409) && (x.status === 200 || y.status === 200), 'two saves at once: at least one lands, and a clash is reported, not lost silently', [x.status, y.status, before.updatedAt]);

    // limits
    const big = await api('PUT', base, { properties: Array.from({ length: 230 }, (_, i) => ({ row: { address: `${i + 1} Bulk St`, zip: '75001' }, data: { notes: 'n'.repeat(5000), amenities: 'a'.repeat(5000) }, extra: Object.fromEntries(Array.from({ length: 50 }, (_, k) => [`Col ${k}`, 'v'.repeat(250)])) })) });
    ok(big.data.ok && big.data.saved === 230, 'a long list with long values saves (in batches, each value within what a table row holds)', big.data);
    const bulk = (await api('GET', base)).data.properties.find(p => p.row.address === '7 Bulk St');
    ok(bulk.data.notes.length === 2000 && Object.keys(bulk.extra).length === 40 && bulk.extra['Col 0'].length === 200, 'long text and extra columns are cut to their limits', [bulk.data.notes.length, Object.keys(bulk.extra).length]);
    ok((await api('PUT', base, { properties: [{ row: { address: 'x'.repeat(9 * 1024 * 1024) } }] })).status === 413, 'a request past the size limit is refused');

    // deleting the project takes its records with it
    const c2 = await api('POST', '/api/projects', { name: 'Throwaway', drafts: [{ email: 'a@b.example', name: 'A', subject: 's' }] });
    await api('PUT', `/api/projects/${c2.data.id}/properties`, { properties: [{ row: { address: '1 Gone St' } }] });
    ok((await api('DELETE', '/api/projects/' + c2.data.id)).data.ok, 'a project deletes');
    const dump = await (await fetch(BASE + '/mock/tables')).json();
    ok(!dump.OutreachProperties.some(e => e.partitionKey === c2.data.id), 'and its property records go with it');
  }

  console.log('the report reader: documents');
  {
    const r = await readDocument('blocks.pdf');
    ok(r.start.status === 202 && r.result.data.status === 'succeeded' && r.result.data.pageCount === 2, 'a PDF in an unfamiliar layout is read', r.start.data);
    eq(r.rows.map(x => x.row), [
      { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: 'jane.smith@cushwake.example', city: 'Plano', state: 'TX', zip: '75024' },
      { address: '1 Main St', propertyName: 'Main Street Tower', leasingCompany: 'Stream Realty', firstName: 'Omar', lastName: 'Reyes', email: 'oreyes@stream.example', city: 'Dallas', state: 'TX', zip: '75201' },
      { address: '42 Lake Rd', propertyName: 'Lakeside Center', leasingCompany: '', firstName: '', lastName: '', email: '', city: 'Frisco', state: 'TX', zip: '75034' },
      { address: '900 Oak Ave', propertyName: 'Oak Business Park', leasingCompany: 'CBRE', firstName: 'Ann', lastName: 'Lee', email: 'ann.lee@cbre.example', city: 'Irving', state: 'TX', zip: '75038' },
    ], 'its properties come back as the nine columns; one with no leasing contact has none');
    eq(r.rows[0].data, { brokerphone: '214-555-0101', sf: 'Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', rate: '$38.00 + NNN', yearbuilt: '2001', propmanager: 'Acme Management', owner: 'Granite Holdings LLC', parking: '4.5/1,000 SF' }, 'the rest is kept as data under the survey keys, with the rate written the survey way');
    eq([r.rows[1].data.rate, r.rows[3].data.availdate, r.rows.map(x => x.page)], ['$29.50 FS', '2027-03-01', [1, 1, 2, 2]], 'a full-service rate, a date and the page numbers');
    const log = await (await fetch(BASE + '/mock/log')).json();
    ok(log.filter(l => l.svc === 'aoai' && l.schema === 'outreach_properties').every(l => l.strict === true), 'the model is held to the schema');

    const img = await api('POST', '/api/extract/start', Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), Buffer.alloc(64)]), { headers: { 'x-file-name': 'scan.png' } });
    ok(img.status === 202, 'an image (a scan) is accepted', img);
    ok((await api('POST', '/api/extract/start', fs.readFileSync(path.join(__dirname, 'fx/not-a-pdf.pdf')), { headers: { 'x-file-name': 'not-a-pdf.pdf' } })).status === 415, 'a file that is not what its name says is refused');
    ok((await api('POST', '/api/extract/start', Buffer.from('x'), { headers: { 'x-file-name': 'notes.docx' } })).status === 415, 'a file type the reader does not take is refused');
    ok((await api('GET', '/api/extract/result/not-an-id')).status === 400, 'a made-up operation id is refused');
    eq((await api('POST', '/api/extract/map', { text: '   ', fileName: 'x.pdf' })).data.rows, [], 'an empty section gives no rows');
    ok((await api('POST', '/api/extract/map', { text: 'x'.repeat(9000), fileName: 'x.pdf' })).status === 413, 'a section too long for one pass is refused');
    const down = await api('POST', '/api/extract/map', { text: '=== Page 1 ===\nAIDOWN\n1 A St, Dallas, TX 75201', fileName: 'x.pdf' });
    ok(down.status === 502 && /unavailable/.test(down.data.error), 'the model being down is reported plainly', down);
    const usage = (await (await fetch(BASE + '/mock/tables')).json()).OutreachUsage;
    ok(usage.length === 1 && usage[0].pages === 2, 'pages read are counted once per document, per person', usage);
  }

  console.log('the text read from a reply\'s attachment: kept by the file\'s fingerprint, so the same file is not read twice');
  {
    const flyer = fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf'));
    const other = fs.readFileSync(path.join(__dirname, 'fx', 'blocks.pdf'));
    const diCalls = async () => (await (await fetch(BASE + '/mock/log')).json()).filter(l => l.svc === 'di').length;
    const docText = async () => (await (await fetch(BASE + '/mock/tables')).json()).OutreachDocText || [];
    const start = (file, name, keep) => api('POST', '/api/extract/start', file, { headers: Object.assign({ 'x-file-name': name }, keep ? { 'x-keep-text': '1' } : {}) });
    const finish = async (opId, key) => {
      let result;
      for (let i = 0; i < 20; i++) {
        result = await api('GET', '/api/extract/result/' + opId + (key ? '?k=' + key : ''));
        if (result.data.status !== 'running') break;
        await sleep(50);
      }
      return result;
    };
    const report = await start(flyer, 'flyer.pdf', false);
    await finish(report.data.opId);
    ok(report.status === 202 && report.data.key === undefined && (await docText()).length === 0, 'a report is read as before, and nothing is kept of it', report.data);

    const first = await start(flyer, 'flyer.pdf', true);
    const firstDone = await finish(first.data.opId, first.data.key);
    ok(first.status === 202 && /^[0-9a-f]{96}$/.test(first.data.key) && firstDone.data.status === 'succeeded' && firstDone.data.sections.length > 0,
      'a reply\'s attachment is read the first time, and the page is given a key for its text', first.data);
    const kept = await docText();
    ok(kept.length === 1 && /^[0-9a-f]{64}$/.test(kept[0].rowKey) && !/flyer\.pdf/.test(JSON.stringify(kept[0])) && kept[0].pageCount >= 1,
      'its text is kept under the file\'s fingerprint, without the file or its name', kept);

    const used = async () => ((await (await fetch(BASE + '/mock/tables')).json()).OutreachUsage || []).reduce((n, u) => n + u.pages, 0);
    const pagesBefore = await used(), callsBefore = await diCalls();
    const again = await start(flyer, 'Same flyer, another name.pdf', true);
    eq([again.status, again.data.status, again.data.kept, again.data.sections, await diCalls() - callsBefore, await used() - pagesBefore], [200, 'succeeded', true, firstDone.data.sections, 0, 0],
      'the same file again, under any name, is answered at once with the same text: the reader is not asked, and no page is counted');

    // A key given for one reading cannot keep another file's text.
    const forged = await start(other, 'blocks.pdf', true);
    await finish(forged.data.opId, first.data.key);
    ok((await docText()).length === 1, 'a key from another reading keeps nothing', await docText());
    const notKept = await start(other, 'blocks.pdf', true);
    ok(notKept.status === 202, 'so that file is read afresh the next time', notKept.data);
    await finish(notKept.data.opId, notKept.data.key);
    ok((await docText()).length === 2, 'and kept then, with its own key');
  }

  console.log('the report reader: spreadsheets');
  {
    const sheet = (rows, fileName = 'list.xlsx', token) => api('POST', '/api/extract/sheet', { fileName, data: sheetFile(rows) }, { token });
    // titles on the third row, a title block above, familiar headers
    let r = await sheet([
      ['North Dallas Prospects'], [],
      ['Property Address', 'City', 'State', 'Zip', 'Property Name', 'Company', 'Contact Name', 'Email Address', 'Phone', 'Asking Rent', 'Avail SF', 'Year Built', 'Internal Ref'],
      ['5700 Granite Pkwy', 'Plano', 'Texas', '75024', 'Granite Park Three', 'Cushman & Wakefield', 'Jane Smith, CCIM', 'Jane.Smith@cushwake.example', '214-555-0101', '$38.00 NNN', 6167, 2001, 'R-17'],
      ['1 Main St', 'Dallas', 'TX', 75201, '1 Main St', 'Stream Realty', 'Reyes, Omar', 'oreyes@stream.example', null, 29.5, 12400, null, null],
      [null, null, null, null, null, null, null, null, null, null, null, null, 'orphan'],
    ]);
    ok(r.data.ok && r.data.rows.length === 2 && r.data.skipped === 1, 'a list with its titles on the third row is read; a row with no property is skipped', r.data);
    eq(r.data.rows[0], { row: { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: 'Jane.Smith@cushwake.example', city: 'Plano', state: 'TX', zip: '75024' },
      data: { sf: '6,167 SF', rate: '$38.00 + NNN', yearbuilt: '2001', brokerphone: '214-555-0101' }, extra: { 'Internal Ref': 'R-17' }, page: null }, 'each row: the nine columns, the data, and the column that matched nothing');
    eq([r.data.rows[1].row.propertyName, r.data.rows[1].row.firstName, r.data.rows[1].row.lastName, r.data.rows[1].row.zip, r.data.rows[1].data.rate], ['', 'Omar', 'Reyes', '75201', '$29.50'], 'a name that repeats the street is blank; "Last, First" is split; a bare number is a rate');

    // headers no rule knows: the model places them
    r = await sheet([
      ['Called', 'Where', 'Town', 'Who to call', 'Their shop', 'Reach them at', 'What they want per foot', 'How big', 'Remarks from broker'],
      ['Oak Business Park', '900 Oak Ave, Irving, TX 75038', '', 'Ann Lee', 'CBRE', 'ann.lee@cbre.example', '$22.00/SF/yr NNN', '20,000 SF', 'Dock high'],
    ], 'odd.xlsx');
    eq([r.data.method, r.data.rows[0].row, r.data.rows[0].data], ['ai', { address: '900 Oak Ave', propertyName: 'Oak Business Park', leasingCompany: 'CBRE', firstName: 'Ann', lastName: 'Lee', email: 'ann.lee@cbre.example', city: 'Irving', state: 'TX', zip: '75038' }, { sf: '20,000 SF', rate: '$22.00 + NNN', notes: 'Dock high' }],
      'titles no rule knows are placed by the model; a whole address in one cell is split');

    // a CoStar export goes by the survey tool's fixed rules
    r = await sheet([
      ['PropertyID', 'Property Address', 'City', 'State', 'Zip', 'Property Name', 'Total Available Space (SF)', 'Rent/SF/Yr', 'RBA', 'Submarket Name', 'Leasing Company Name', 'Leasing Company Contact', 'Leasing Company Phone', 'Building Class', 'Percent Leased', 'Building Operating Expenses', 'Property Manager Name'],
      [1, '5700 Granite Pkwy', 'Plano', 'TX', '75024-1234', 'Granite Park Three', 6167, '$38.00/nnn', 250000, 'Legacy', 'Cushman & Wakefield', 'Jane Smith', '2145550101', 'A', 91.5, '$9.10', 'Acme Management'],
      [2, '1 Main St', 'Dallas', 'TX', '75201', null, 0, '$30.00 (Est.)', 90000, 'CBD', 'Stream Realty', 'Omar Reyes', null, 'B', 80, null, null],
    ], 'costar.xlsx');
    eq([r.data.method, r.data.rows.length], ['costar', 2], 'a CoStar export is recognised');
    eq(r.data.rows[0].row, { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: '', city: 'Plano', state: 'TX', zip: '75024' }, 'its rows carry the leasing contact (CoStar gives no email)');
    eq([r.data.rows[0].data.rate, r.data.rows[0].data.sf, r.data.rows[0].data.brokerphone, r.data.rows[0].data.expenses, r.data.rows[0].data.propmanager, r.data.rows[0].data.class, r.data.rows[0].data.submarket],
      ['$38.00 + NNN', '6,167 SF', '214.555.0101', undefined, 'Acme Management', 'A', 'Legacy'], 'read by the survey tool\'s house rules: expenses left blank, the phone written its way');
    eq([r.data.rows[1].data.rate, r.data.rows[1].row.propertyName, r.data.rows[1].flags], [undefined, '', ['no-availability']], 'an estimated rent is left blank; a property with nothing available is flagged');

    // csv, and the refusals
    r = await api('POST', '/api/extract/sheet', { fileName: 'list.csv', data: Buffer.from('Address,City,State,Zip,First Name,Last Name,Email\n"12 Elm St, Suite 4",Plano,TX,75024,Bo,Li,bo@li.example\n').toString('base64') });
    eq(r.data.rows[0].row, { address: '12 Elm St, Suite 4', propertyName: '', leasingCompany: '', firstName: 'Bo', lastName: 'Li', email: 'bo@li.example', city: 'Plano', state: 'TX', zip: '75024' }, 'a CSV is read');
    ok((await api('POST', '/api/extract/sheet', { fileName: 'old.xls', data: 'AAAA' })).status === 415, 'a legacy .xls is refused with what to do');
    ok((await api('POST', '/api/extract/sheet', { fileName: 'fake.xlsx', data: Buffer.from('not a zip').toString('base64') })).status === 415, 'a workbook that is not one is refused');
    ok((await sheet([['Nothing'], ['here']])).status === 422, 'a sheet with no table of properties: 422');
  }

  console.log('reading a reply about a property that is not on file');
  {
    await fetch(BASE + '/mock/reset');
    // Sent from the tool, with nothing on file: the streets of the subject are all the project knows.
    const pr = (await api('POST', '/api/projects', { name: 'No list', subjects: ['77 Ghost Ln'], drafts: [{ email: 'cory@sv.example', name: 'Cory', subject: '77 Ghost Ln' }] })).data.id;
    const base = `/api/projects/${pr}`;
    const read = (subject, bodyText, addresses) => api('POST', base + '/replies/read', { reply: { fromEmail: 'cory@sv.example', fromName: 'Cory', receivedAt: '2026-12-01T15:00:00Z', subject, bodyText, addresses } });
    const brief = r => r.data.entries.map(e => [e.row.address, e.isNew, e.pid, e.status, e.elimination]);

    let r = await read('RE: 77 Ghost Ln', 'Hi,\nNothing available, the center is fully leased.', ['77 Ghost Ln']);
    eq([brief(r), r.data.listed], [[['77 Ghost Ln', true, '', 'non-affirmative', 'Availability Issues']], false],
      'an answer that names no property goes to the street the email was sent about, as a property to add', r.data);
    const sent = (await (await fetch(BASE + '/mock/log')).json()).filter(x => x.svc === 'aoai').length;
    ok(sent >= 1, 'the reader was asked');

    r = await read('RE: 77 Ghost Ln', 'Hi,\nNothing available, the center is fully leased.\n9 Other Way, Plano, TX 75024: we have 2,000 SF available.', ['77 Ghost Ln']);
    eq(brief(r).map(x => [x[0], x[3]]), [['77 Ghost Ln', 'non-affirmative'], ['9 Other Way', 'affirmative']],
      'a property offered instead is an entry of its own, and the refusal stays with the one asked about', r.data);

    r = await read('RE: 77 Ghost Lane', '77 Ghost Lane, Plano, TX 75024: nothing available, fully leased.', ['77 Ghost Ln']);
    eq(r.data.entries.map(e => [e.row.address, e.row.city, e.row.zip, e.status]), [['77 Ghost Lane', 'Plano', '75024', 'non-affirmative']],
      'the street written out in the reply is the same property, once, with the place the reply gives', r.data);

    r = await read('RE: Space for our client', 'Hi,\nNothing available, the center is fully leased.', ['Space for our client']);
    eq(brief(r), [], 'a subject that is not a street address is never taken for a property', r.data);

    // On file: the record is used, and nothing is made up beside it.
    await api('PUT', base + '/properties', { properties: [{ row: { address: '77 Ghost Ln', email: 'cory@sv.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } }] });
    r = await read('RE: 77 Ghost Ln', 'Hi,\nNothing available, the center is fully leased.', ['77 Ghost Ln']);
    eq(r.data.entries.map(e => [e.row.address, e.isNew, !!e.pid, e.status]), [['77 Ghost Ln', false, true, 'non-affirmative']], 'once the property is on file, the answer goes to its record', r.data);
    await api('DELETE', base);
  }

  console.log('reading replies');
  {
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Replies', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, data: { rate: '$36.00 + NNN', yearbuilt: '2001' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '42 Lake Rd', email: 'other@x.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout', file: 'r.pdf' } },
    ] });
    let recs = (await api('GET', base + '/properties')).data.properties;
    const pidOf = a => recs.find(x => x.row.address === a).pid;
    const reply = (bodyText, over) => Object.assign({ fromEmail: 'Jane@CW.example', fromName: 'Jane Smith', receivedAt: '2026-12-01T15:00:00Z', subject: 'RE: 5700 Granite Pkwy, 1 Main St', bodyText, addresses: ['5700 Granite Pkwy', '1 Main St'] }, over);
    const read = (bodyText, over, attachments) => api('POST', base + '/replies/read', { reply: reply(bodyText, over), attachments });

    ok((await api('POST', base + '/replies/read', { reply: reply('x') }, { token: '' })).status === 401, 'reading a reply needs the sign-in');
    ok((await read('   ')).status === 400, 'a reply with no text: 400');
    ok((await api('POST', '/api/projects/0000000000000-zzzz/replies/read', { reply: reply('x') })).status === 404, 'an unknown project: 404');

    // several properties in one email, each with its own values
    let r = await read([
      'Hi,',
      '5700 Granite Parkway: we have Suite 300 at 6,167 SF and Suite 450 at 2,100 SF available at $38.00/SF NNN. Flyer: https://flyers.example/granite.pdf',
      '1 Main St: nothing available, the building is fully leased.',
      'We also have 900 Oak Ave, Irving, TX 75038 with 20,000 SF available 2027-03-01.',
      'Thanks,', 'Jane',
      '', 'From: Me', 'Sent: Monday', 'Is 42 Lake Rd, Frisco, TX 75034 available at $10.00/SF?',
    ].join('\n'));
    ok(r.status === 200 && r.data.entries.length === 3, 'a reply about three properties gives three entries', r.data);
    const g = r.data.entries.find(e => e.pid === pidOf('5700 Granite Pkwy')), m = r.data.entries.find(e => e.pid === pidOf('1 Main St')), o = r.data.entries.find(e => e.isNew);
    const val = (e, k) => (e.values.find(v => v.key === k) || {});
    eq([val(g, 'sf').value, val(g, 'rate').value, val(g, 'flyer').value, g.status], ['Suite 300 | 6,167 SF\nSuite 450 | 2,100 SF', '$38.00 + NNN', 'https://flyers.example/granite.pdf', 'affirmative'], 'the first property gets its own suites, rate, flyer link and status');
    eq([val(g, 'rate').state, val(g, 'rate').stored, val(g, 'sf').state, val(g, 'rate').verified], ['changed', '$36.00 + NNN', 'new', true], 'each value says whether it is new or changes what is on file, and its quote is found in the email');
    eq([m.status, m.values.length, /fully leased/.test(m.statusQuote)], ['non-affirmative', 0, true], 'the second property is non-affirmative and takes none of the first one\'s values');
    eq([o.row.address, o.row.city, o.row.zip, val(o, 'sf').value, val(o, 'availdate').value, o.pid], ['900 Oak Ave', 'Irving', '75038', '20,000 SF', '2027-03-01', ''], 'a property the broker added is returned as new, with its own values');
    ok(!r.data.entries.some(e => e.pid === pidOf('42 Lake Rd')), 'the inquiry quoted under the reply is not read as an answer');

    // a value with no clear owner is not guessed
    r = await read('Both are available. The rate is $28.00/SF NNN.\n');
    eq([r.data.entries.filter(e => e.values.length).length, r.data.unassigned.length, /\$28/.test(r.data.unassigned[1] ? r.data.unassigned[1].what : r.data.unassigned[0].what)], [0, r.data.unassigned.length, true], 'with several properties, a value that names none is left unassigned', r.data);
    // one property asked about: its values need no address
    r = await read('Yes, 4,000 SF available at $30.00/SF FS, 3-5 year term.', { subject: 'RE: 1 Main St', addresses: ['1 Main St'] });
    eq([r.data.entries.length, r.data.entries[0].pid, val(r.data.entries[0], 'rate').value, val(r.data.entries[0], 'term').value], [1, pidOf('1 Main St'), '$30.00 FS', '3-5 year term'], 'a reply about one property gives that property the values');
    // a quote that is not in the email
    r = await read('Available, 1,000 SF. HALLUCINATE', { subject: 'RE: 1 Main St', addresses: ['1 Main St'] });
    eq([val(r.data.entries[0], 'parking').verified, val(r.data.entries[0], 'sf').verified], [false, true], 'a value whose quote is not in the email is marked unverified');
    // an attached flyer, and an address written another way
    r = await read('See attached.', { subject: 'RE: 5700 Granite Pkwy', addresses: ['5700 Granite Pkwy'] }, [{ name: 'flyer.pdf', text: 'Granite Park Three\n5700 Granite Pkwy, Plano, TX 75024\nAvailable: 6,167 SF\nYear Built: 2001\nParking: 4.5/1,000 SF' }]);
    eq([r.data.entries.length, r.data.entries[0].pid, val(r.data.entries[0], 'parking').value, val(r.data.entries[0], 'yearbuilt').state], [1, pidOf('5700 Granite Pkwy'), '4.5/1,000 SF', 'same'], 'an attached flyer is read with the reply; a value already on file is marked the same');
    r = await read('We can also offer 5700 Granite Parkway, Plano, TX 75024 - 900 SF available.', { subject: 'RE: 1 Main St', addresses: ['1 Main St'] });
    eq([r.data.entries.length, r.data.entries[0].pid, r.data.entries[0].isNew], [1, pidOf('5700 Granite Pkwy'), false], '"Parkway" and "Pkwy" are the same property, not a new one', r.data.entries);

    // saving what was confirmed
    const src = { from: 'jane@cw.example', date: '2026-12-01T15:00:00Z' };
    ok((await api('POST', base + '/replies/apply', { source: src, items: [{ pid: pidOf('1 Main St'), status: 'non-affirmative' }] }, { token: '' })).status === 401, 'saving needs the sign-in');
    ok((await api('POST', base + '/replies/apply', { source: src, items: [] })).status === 400, 'nothing chosen: 400');
    await api('PATCH', `${base}/properties/${pidOf('5700 Granite Pkwy')}`, { data: { parking: '5/1,000 SF' } });   // a hand correction
    r = await api('POST', base + '/replies/apply', { source: src, items: [
      { pid: pidOf('5700 Granite Pkwy'), data: { sf: 'Suite 300 | 6,167 SF', rate: '$38.00/SF NNN', parking: '4.5/1,000 SF', bogus: 'x' }, status: 'affirmative' },
      { pid: pidOf('1 Main St'), status: 'non-affirmative' },
      { create: { row: { address: '900 Oak Ave', city: 'Irving', state: 'TX', zip: '75038' } }, likePid: pidOf('5700 Granite Pkwy'), data: { sf: '20,000 SF' }, status: 'possible' },
      { pid: 'nosuchpid123' },
    ] });
    ok(r.status === 200 && r.data.results.length === 4, 'apply answers per property', r.data);
    const [a, b, c, d] = r.data.results;
    eq([a.applied.sort(), a.kept, a.property.data.rate, a.property.data.parking, a.property.status], [['rate', 'sf', 'status'], ['parking'], '$38.00 + NNN', '5/1,000 SF', 'affirmative'], 'confirmed values are written; a hand-corrected value is kept');
    eq([a.property.meta.rate.src, a.property.meta.rate.from, a.property.meta.rate.date, a.property.meta.rate.by], ['reply', 'jane@cw.example', '2026-12-01T15:00:00Z', 'dev.user@tsgnational.com'], 'each value records whose reply it came from, its date, and who saved it');
    eq([b.applied, b.property.status], [['status'], 'non-affirmative'], 'a status alone is saved');
    eq([c.created, c.property.row.email, c.property.row.leasingCompany, c.property.data.sf, c.property.source.kind, c.property.status], [true, 'jane@cw.example', 'C&W', '20,000 SF', 'reply', 'possible'], 'the added property is created with the contact of the property the reply was about');
    ok(d.error && !d.property, 'a property that is gone is reported, the rest still saved', d);
    eq(r.data.propertyCount, 4, 'the project\'s count follows');
    // forcing a hand-corrected value, and saving twice
    r = await api('POST', base + '/replies/apply', { source: src, items: [
      { pid: pidOf('5700 Granite Pkwy'), data: { parking: '4.5/1,000 SF', rate: '$38.00 + NNN' }, force: ['parking'] },
      { create: { row: { address: '900 Oak Ave', city: 'Irving', state: 'TX', zip: '75038' } }, data: { rate: '$22.00/SF NNN' } },
    ] });
    eq([r.data.results[0].applied, r.data.results[0].property.data.parking, r.data.results[0].property.meta.parking.src], [['parking'], '4.5/1,000 SF', 'reply'], 'a hand-corrected value is replaced only when the person ticks it; an unchanged value is not rewritten');
    eq([r.data.results[1].created, r.data.results[1].pid === c.pid, r.data.results[1].property.data.sf], [false, true, '20,000 SF'], 'adding the same property twice updates the one record');
    // the list sent again: reply values and the added property stay
    r = await api('PUT', base + '/properties', { properties: recs.slice(0, 3).map(x => ({ pid: x.pid, row: x.row, data: { rate: '$36.00 + NNN' }, source: { kind: 'layout', file: 'r.pdf' } })) });
    recs = (await api('GET', base + '/properties')).data.properties;
    eq([recs.length, recs.find(x => x.row.address === '5700 Granite Pkwy').data.rate, recs.some(x => x.row.address === '900 Oak Ave'), r.data.kept], [4, '$38.00 + NNN', true, 1], 'sending the list again keeps what the replies gave and the added property');
    // read again: only what changed is new
    r = await read('5700 Granite Parkway: Suite 300 at 6,167 SF available at $39.00/SF NNN.');
    const again = r.data.entries[0];
    eq([val(again, 'sf').state, val(again, 'rate').state, val(again, 'rate').stored, val(again, 'rate').storedBy.src], ['same', 'changed', '$38.00 + NNN', 'reply'], 'reading a newer reply shows only what changed');

    // minute notes: facts no field holds, a line each
    r = await read([
      '5700 Granite Parkway: Suite 300 at 6,167 SF available at $39.00/SF NNN. The landlord prefers a single tenant for the floor. Ownership requires board approval for any sublease. The flyer is attached for your review. REPEATNOTE HALLUCINATE',
      '1 Main St: nothing available. The owner prefers to hold the space for an existing tenant.',
    ].join('\n'));
    const gn = r.data.entries.find(e => e.pid === pidOf('5700 Granite Pkwy')), mn = r.data.entries.find(e => e.pid === pidOf('1 Main St'));
    eq([val(gn, 'notes').value, val(gn, 'notes').label, val(gn, 'notes').state, val(gn, 'notes').verified], ['The landlord prefers a single tenant for the floor.\nOwnership requires board approval for any sublease.', 'Notes', 'new', true], 'notes are short statements of fact, a line each, under the property they are about', val(gn, 'notes'));
    ok(!/attach|flyer/i.test(val(gn, 'notes').value), 'a note never says that something was attached');
    ok(!/\$39|6,167/.test(val(gn, 'notes').value) && val(gn, 'rate').value === '$39.00 + NNN', 'what is already in a field is not repeated in the notes');
    eq(gn.notesLeftOut, 1, 'a note that rests on words not in the email is left out, and counted');
    eq(val(mn, 'notes').value, 'The owner prefers to hold the space for an existing tenant.', 'each property has its own notes');
    ok(!Object.prototype.hasOwnProperty.call(gn, 'rec') && !Object.prototype.hasOwnProperty.call(gn, 'notes'), 'nothing internal is handed to the page');
    r = await api('POST', base + '/replies/apply', { source: src, items: [{ pid: pidOf('5700 Granite Pkwy'), data: { notes: val(gn, 'notes').value } }] });
    eq([r.data.results[0].applied, r.data.results[0].property.data.notes.split('\n').length, r.data.results[0].property.meta.notes.src], [['notes'], 2, 'reply'], 'confirmed notes are kept in the record\'s Comments field, line by line');
    // a later reply adds to the notes and repeats none
    r = await read('5700 Granite Parkway: The landlord prefers a single tenant for the floor. The landlord requires a tour before any proposal.');
    const later = val(r.data.entries[0], 'notes');
    eq([later.state, later.added, later.value.split('\n').length, later.stored.split('\n').length], ['changed', ['The landlord requires a tour before any proposal.'], 3, 2], 'a later reply adds its notes under the earlier ones and repeats none', later);
    r = await read('5700 Granite Parkway: The landlord prefers a single tenant for the floor.');
    eq(val(r.data.entries[0], 'notes').state, 'same', 'a note already on file is not offered again');
    r = await read('1 Main St: we have 2,000 SF available at $20.00/SF NNN.');
    ok(r.data.entries.length === 1 && val(r.data.entries[0], 'notes').value === undefined, 'a reply with nothing to note has no notes', r.data);

    // the amounts: Rate is the dollar amount and the lease type, NNN and the other dollar fields the amount alone
    const one = { subject: 'RE: 42 Lake Rd', addresses: ['42 Lake Rd'], fromEmail: 'other@x.example' };
    r = await read('42 Lake Rd: we have 6,167 SF available. Asking $45.00/SF NNN with $10.00/SF in OPEX. TI of $60-$70/SF. Space is delivered as a gray shell. Shell can be delivered about 12 months after lease execution.', one);
    let lk = r.data.entries[0];
    eq([val(lk, 'rate').value, val(lk, 'expenses').value, val(lk, 'ti').value], ['$45.00 + NNN', '$10.00', '$60.00-$70.00'], 'Rate is the amount and the lease type; NNN and TI are the dollar amount alone, without "/SF" or the words around it', lk.values);
    eq(val(lk, 'notes').value, 'Space is delivered as a gray shell.\nShell can be delivered about 12 months after lease execution.', 'the notes hold the details no field does, figures included');
    r = await read('42 Lake Rd: 3,400 SF available. Landlord is asking $32 per square foot plus $7.55 per square foot for NNN expenses.', one);
    lk = r.data.entries[0];
    eq([val(lk, 'rate').value, val(lk, 'expenses').value], ['$32.00 + NNN', '$7.55'], 'a rate given without its lease type takes it from the NNN expenses quoted beside it', lk.values);
    eq([val(lk, 'notes').value, lk.notesLeftOut || 0], [undefined, 0], 'a note that only says the rate and NNN again, in other words, is not kept: they have their own fields', lk);
    const { normalizeRate, normalizeAmount } = require('../api/src/shared/mapping');
    const { restatesAField } = require('../api/src/shared/replymap');
    eq(['$32.00 PSF', '$38.50/SF FS', '45 per square foot NNN', '$24/RSF modified gross'].map(normalizeRate), ['$32.00', '$38.50 FS', '$45.00 + NNN', '$24.00 + MG'], 'a rate loses its unit and keeps its lease type, written as the Market Survey tool writes it');
    eq(['$10.00/SF in OPEX', '7.55 psf NNN', '$60-$70/SF', '$5.00 over a 2025 base year', '$2,500 per month'].map(normalizeAmount), ['$10.00', '$7.55', '$60.00-$70.00', '$5.00 over a 2025 base year', '$2,500 per month'], 'an amount is the dollar figure alone; one that says more than a figure is left as written');
    eq([restatesAField('Landlord is asking $32 per square foot plus $7.55 per square foot for NNN expenses.', ['$32.00 + NNN', '$7.55']),
        restatesAField('Shell can be delivered about 12 months after lease execution.', ['$32.00 + NNN', '$7.55']),
        restatesAField('The rate is $32.00 NNN, and the landlord will add $5.00/SF for a ten-year term.', ['$32.00 + NNN', '$7.55'])], [true, false, false],
      'a note is dropped only when every figure in it is already in a field and it says nothing else');

    // one street under two spellings, and two streets that only share a number
    const { looseStreet } = require('../api/src/shared/replymap');
    eq(['123 Elm Street, Suite 400', '123 Elm St #200', '9 Main St Ste. 4B', '100 Main St, 3rd Floor', '42 Lake Rd Unit A'].map(looseStreet), ['123 elm st', '123 elm st', '9 main st', '100 main st', '42 lake rd'], 'a suite, unit or floor is not part of the street');
    eq(['100 Flamingo Rd', '100 Stemmons Fwy', '5 United Way', '77 Floor Covering Ln'].map(looseStreet), ['100 flamingo rd', '100 stemmons fwy', '5 united way', '77 floor covering ln'], 'a street name that starts like "Fl", "Ste" or "Unit" is kept whole');

    // the size on offer, from a flyer that words it another way
    {
      const { cleanReply, quoteFound, figuresFound, MAX_ATTACHMENT } = require('../api/src/shared/replymap');
      const rec = { pid: 'p1', row: { address: '42 Lake Rd' }, data: {}, meta: {} };
      const flyerText = 'LAKESIDE CENTER\n42 Lake Rd\nAVAILABLE\nSuite 110   |   4,200 RSF\nTotal Available: 12,000 square feet\nParking 4/1,000';
      const sizeOf = raw => { const e = cleanReply({ properties: [Object.assign({ known: 1, status: 'unknown', notes: [] }, raw)], unassigned: [] }, { records: [rec], known: [rec], text: flyerText }).entries[0]; return e.values.filter(v => ['sf', 'directavail', 'maxcontig', 'parking'].includes(v.key)).map(v => [v.key, v.value, v.verified]); };
      eq(sizeOf({ data: [{ key: 'directavail', value: '12,000', quote: 'Total Available: 12,000 square feet' }] }), [['sf', '12,000 SF', true], ['directavail', '12,000', true]],
        'a flyer\'s "total available" is also the size on offer: SF is filled from it');
      eq(sizeOf({ data: [{ key: 'maxcontig', value: '4,200 SF', quote: 'Suite 110 | 4,200 RSF' }] }).map(v => v[0] + ' ' + v[2]), ['sf true', 'maxcontig true'], 'so is the largest block, and a quote that differs only in spacing still counts as found');
      eq(sizeOf({ data: [{ key: 'sf', value: '4,200 SF', quote: 'the suite is forty-two hundred feet' }, { key: 'directavail', value: '12,000 SF', quote: 'Total Available: 12,000 square feet' }] }), [['sf', '4,200 SF', true], ['directavail', '12,000 SF', true]],
        'a size the reader did give is kept as given; one whose figure is in the flyer is ticked even when the quote is reworded');
      eq(sizeOf({ data: [{ key: 'sf', value: '9,999 SF', quote: 'about ten thousand feet' }, { key: 'parking', value: '4/1,000 SF', quote: 'parking is four per thousand' }] }), [['sf', '9,999 SF', false], ['parking', '4/1,000 SF', false]],
        'a size that is nowhere in the text still waits for a check, and so does any other value whose quote is not found');
      ok(quoteFound('Suite 110 4,200 RSF', flyerText.toLowerCase().replace(/\s+/g, ' ')) && !figuresFound('rate', '$12,000', new Set(['12,000'])) && MAX_ATTACHMENT >= 20000, 'more of a long flyer is read, and only sizes are matched by their figure');
    }

    // a web address is kept as the file's own: a PDF viewer's address in front of it, and a site's click marks after it, are left off
    {
      const { normalizeValue, cleanUrl } = require('../api/src/shared/mapping');
      const flyer = { key: 'flyer', label: 'Flyer', type: 'url' };
      eq(['extension://efaidnbmnnnibpcajpcglclefindmkaj/https://images1.example/d2/G4AlRL/Marketing%20Brochure%20%20Flyer.pdf?siteid=7017&lang=en-US&_gl=1*tbmjzg*_gcl_au*MTYz*_ga*ODYx',
        'chrome-extension://efaidnbmnnnibpcajpcglclefindmkaj/https://x.example/a.pdf', 'https://x.example/a.pdf?utm_source=mail&id=7#page=2', 'https://x.example/a.pdf?_gl=1&gclid=abc',
        'https://x.example/a.pdf', 'not a link', 'file:///C:/a.pdf', 'extension://abc/notes.txt'].map(u => normalizeValue(flyer, u)),
        ['https://images1.example/d2/G4AlRL/Marketing%20Brochure%20%20Flyer.pdf?siteid=7017&lang=en-US', 'https://x.example/a.pdf', 'https://x.example/a.pdf?id=7#page=2', 'https://x.example/a.pdf',
          'https://x.example/a.pdf', '', '', ''],
        'a link copied from a PDF viewer is kept as the file\'s own address; click marks are left off and everything else of the address is kept; what is not a web address is not a link');
      eq(cleanUrl('https://x.example/a.pdf?siteid=7017'), 'https://x.example/a.pdf?siteid=7017', 'an address with nothing to tidy comes back as it was');
    }
    // a note already on file is not added again, also when the notes on file are kept as one paragraph
    {
      const { cleanReply } = require('../api/src/shared/replymap');
      const said = 'The full building is currently vacant. Nearby anchors include Fischers Neighborhood Market and Whataburger. The roof was replaced in 2024.';
      const notesFor = onFile => {
        const rec = { pid: 'p1', row: { address: '4411 Evans Rd' }, data: { notes: onFile }, meta: {} };
        const e = cleanReply({ properties: [{ known: 1, status: 'affirmative', status_quote: null, data: [], notes: [
          { text: 'Nearby anchors include Fischers Neighborhood Market and Whataburger.', quote: 'Nearby anchors include Fischers Neighborhood Market and Whataburger' },
          { text: 'The roof was replaced in 2024.', quote: 'The roof was replaced in 2024' }] }], unassigned: [] }, { records: [rec], known: [rec], text: said }).entries[0];
        const v = e.values.find(x => x.key === 'notes');
        return v ? [v.value, v.added, v.state] : null;
      };
      const paragraph = 'The full building is currently vacant. Nearby anchors include Fischers Neighborhood Market and Whataburger. Tenant Improvement Allowance starting at $35.00/SF.';
      eq(notesFor(paragraph), [paragraph + '\nThe roof was replaced in 2024.', ['The roof was replaced in 2024.'], 'changed'],
        'a sentence that stands inside the notes on file is not added a second time; one that is new is added under them');
      eq(notesFor('Nearby anchors include Fischers Neighborhood Market and Whataburger.\nThe roof was replaced in 2024.')[2], 'same', 'notes that are all on file, a line each, add nothing');
    }
    // a size as a reply words it: the floor goes before the bar, a remark and a total go to the notes
    {
      const { cleanReply, replyPrompt } = require('../api/src/shared/replymap');
      const { tidySizes } = require('../api/src/shared/suites');
      const said = '28,093 SF Single or Multi-tenant Office/Flex Building. Three separately metered tenant suites. Floor 1 – 19,319 SF (two suites). Floor 2 – 8,774 SF (one suite). For Lease: asking $14.00-15.00/sf NNN depending on final SF, term, etc. OPEX Est.: $3.00/sf';
      const rec = { pid: 'p1', row: { address: '7700 Torino Dr' }, data: {}, meta: {} };
      const d = (key, value, quote) => ({ key, value, quote: quote || said });
      const read = data => cleanReply({ properties: [{ known: 1, status: 'affirmative', status_quote: null, notes: [{ text: 'Three separately metered tenant suites.', quote: 'Three separately metered tenant suites' }], data }], unassigned: [] },
        { records: [rec], known: [rec], text: said }).entries[0].values.map(v => [v.key, v.value]);
      eq(read([d('sf', '28,093 SF\nFloor 1 19,319 SF (two suites)\nFloor 2 8,774 SF (one suite)'), d('rate', '$14.00-15.00 NNN'), d('expenses', '$3.00')]),
        [['sf', 'Floor 1 | 19,319 SF\nFloor 2 | 8,774 SF'], ['rate', '$14.00-$15.00 + NNN'], ['expenses', '$3.00'],
          ['notes', 'Three separately metered tenant suites.\nTotal: 28,093 SF.\nFloor 1: two suites.\nFloor 2: one suite.']],
        'a total given with the floors that make it up, each floor with a remark: the floors are the spaces, each under its name with its size alone; the total and the remarks are notes');
      eq(read([d('sf', 'Floor 1 | 19,319 SF\nFloor 2 | 8,774 SF')])[0], ['sf', 'Floor 1 | 19,319 SF\nFloor 2 | 8,774 SF'], 'a size already in that form is left as it is');
      // A suite is never a value of its own on a card: the space is the one place it is kept.
      {
        const words = 'Suite 200 is available. Suite 300 is 8,450 SF and Suite 400 is 2,100 SF.';
        const lone = (data, onFile) => { const r = { pid: 'p1', row: { address: '7700 Torino Dr' }, data: onFile || {}, meta: {} };
          return cleanReply({ properties: [{ known: 1, status: 'affirmative', status_quote: null, notes: [], data }], unassigned: [] }, { records: [r], known: [r], text: words }).entries[0].values.map(v => [v.key, v.value, v.state]); };
        const suite = d('suite', '200', 'Suite 200 is available');
        eq(lone([suite]), [['sf', 'Suite 200 |', 'new']], 'a suite named with no size is a space whose size is still to come, not a Suite / Floor value');
        eq(lone([suite], { sf: '940 SF' }), [['sf', 'Suite 200 | 940 SF', 'changed']], 'the one size on file takes the name: the size is not lost');
        eq(lone([suite], { sf: 'Suite 200 | 940 SF' }), [], 'a suite the record already holds adds nothing');
        eq(lone([suite], { sf: 'Suite 100 | 2,000 SF\nSuite 300 | 8,450 SF' }), [['sf', 'Suite 100 | 2,000 SF\nSuite 300 | 8,450 SF\nSuite 200 |', 'changed']], 'another suite is a line under those on file, which are left as they are');
        eq(lone([suite, d('sf', 'Suite 300 | 8,450 SF\nSuite 400 | 2,100 SF', 'Suite 300 is 8,450 SF and Suite 400 is 2,100 SF')]), [['sf', 'Suite 300 | 8,450 SF\nSuite 400 | 2,100 SF', 'new'], ['notes', 'Suite / Floor: Suite 200.', 'new']],
          'a suite named beside sizes it does not belong to is a line of the notes');
        eq(lone([suite, d('sf', '940 SF', 'Suite 200 is available')]), [['sf', 'Suite 200 | 940 SF', 'new']], 'and one named beside its own size is written with it, as before');
      }
      eq([['28,093 SF\nFloor 1 – 19,319 SF (two suites)\nFloor 2 – 8,774 SF (one suite)'], ['Suite 300: 8,450 SF - end cap\n2nd Floor 12,100 RSF'], ['Suite 100 - 2,000-4,000 SF'], ['Building total: 28,093 SF\nFloor 1: 19,319 SF\nFloor 2: 8,774 SF']].map(x => tidySizes(x[0])),
        [{ sf: 'Floor 1 | 19,319 SF\nFloor 2 | 8,774 SF', notes: ['Total: 28,093 SF.', 'Floor 1: two suites.', 'Floor 2: one suite.'] },
          { sf: 'Suite 300 | 8,450 SF\n2nd Floor | 12,100 RSF', notes: ['Suite 300: end cap.'] },
          { sf: 'Suite 100 | 2,000-4,000 SF', notes: [] },
          { sf: 'Floor 1 | 19,319 SF\nFloor 2 | 8,774 SF', notes: ['Total: 28,093 SF.'] }],
        'a dash or a colon between the floor and its size, a remark after a dash, a range under a suite, a total that is named');
      eq(['4,200 SF', '2,500-10,000 SF', 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', '5,000 SF\n5,000 SF\n10,000 SF', '2,000 SF at $32.00 NNN', 'Suite 100 | 2,000 SF | $32.00 NNN', 'Available: 4,200 SF', 'Suite A | 4,000 SF\n6,000 SF\n10,000 SF'].map(v => tidySizes(v).sf === v && !tidySizes(v).notes.length),
        [true, true, true, true, true, true, true, true],
        'left as written: one size, a range, suites already in form, sizes with no names (a sum among them is not taken for a total), a size with its rate, and words it does not know');
      const prompt = JSON.stringify(replyPrompt({ reply: { fromEmail: 'a@b.com', fromName: 'A', subject: 'x', bodyText: said, addresses: ['7700 Torino Dr'] }, known: [rec], text: said, thread: null }));
      eq([/"Floor 1 \| 19,319 SF"/.test(prompt.replace(/\\"/g, '"')), /A total is not a space/.test(prompt), /never part of \\?"sf\\?"/.test(prompt)], [true, true, true],
        'the reader is told the same: the floor before the bar, a remark as a note, and a total not listed as a space');
    }
    // a figure quoted per month: there is no monthly field, so it is worked out per SF per year when one size is known
    {
      const { cleanReply } = require('../api/src/shared/replymap');
      const said = 'We have 2,366 SF available. Asking $29.50 NNN is about $1,700 per month.';
      const read = (data, onFile, text) => {
        const rec = { pid: 'p1', row: { address: '6065 Sports Village Rd' }, data: onFile || {}, meta: {} };
        const e = cleanReply({ properties: [{ known: 1, status: 'affirmative', status_quote: null, notes: [], data }], unassigned: [] }, { records: [rec], known: [rec], text: text || said }).entries[0];
        return e.values.map(v => [v.key, v.value, v.calc ? v.calc.text : '']);
      };
      const d = (key, value, quote) => ({ key, value, quote: quote || said });
      eq(read([d('sf', '2,366 SF'), d('rate', '$29.50 NNN'), d('expenses', '$1,700.00 per month')]),
        [['sf', '2,366 SF', ''], ['rate', '$29.50 + NNN', ''], ['expenses', '$8.62', '$1,700.00 per month × 12 ÷ 2,366 SF = $8.62 per SF per year'], ['notes', 'NNN Est. worked out from $1,700.00 per month over 2,366 SF.', '']],
        '"$29.50 NNN is about $1,700 per month": the rate keeps its lease type, and the monthly NNN is worked out per SF per year, with the sum and a note of the monthly figure');
      eq(read([d('rate', '$29.50 NNN'), d('expenses', '$1,700.00 per month')], { sf: '2,366 SF' })[1].slice(0, 2), ['expenses', '$8.62'], 'the size on file is used when the reply gives none');
      const noSize = read([d('rate', '$29.50 NNN'), d('expenses', '$1,700.00 per month')]);
      ok(noSize[1][1] === '$1,700.00 per month' && /monthly amount.*was not worked out/i.test(noSize[1][2]) && noSize.length === 2, 'with no size the monthly figure is kept as written, and says why', noSize);
      eq(read([d('sf', 'Suite 100 | 2,000 SF\nSuite 200 | 3,000 SF', 'x'), d('expenses', '$1,700 per month', 'NNN is $1,700 per month')], {}, 'Suite 100 2,000 SF Suite 200 3,000 SF NNN is $1,700 per month')[1][1], '$1,700.00 per month',
        'nor is it worked out over several suites: which one it is for is not known');
      eq(read([d('rate', '$2.50 per SF per month NNN', '$2.50 per SF per month NNN')], {}, 'Rent is $2.50 per SF per month NNN').slice(0, 1), [['rate', '$30.00 + NNN', '$2.50 per SF per month × 12 = $30.00 per SF per year']],
        'a rate per SF per month is the same figure times twelve, lease type kept');
      eq(read([d('sf', '2,366 SF', '2,366 SF'), d('rate', '$29.50 NNN', '$29.50 NNN'), d('expenses', '$5,816 per month', 'about $5,816 per month')], {}, '2,366 SF at $29.50 NNN, about $5,816 per month').map(v => v.slice(0, 2)),
        [['sf', '2,366 SF'], ['rate', '$29.50 + NNN'], ['notes', 'Base rent is about $5,816.00 per month.']], 'a monthly figure that is the rent said again is not kept as an NNN estimate');
      eq(read([d('sf', '2,366 SF', '2,366 SF'), d('expenses', '$8.50', 'NNNs run $8.50')], {}, '2,366 SF. NNNs run $8.50')[1], ['expenses', '$8.50', ''], 'a yearly figure is left as it is');
    }

    // where the model is not set up
    const off = `http://127.0.0.1:${process.env.PORT_NOAI || 4381}`;
    const offMe = (await (await fetch(off + '/mock/token')).json()).token;
    const pr2 = await (await fetch(off + '/api/projects', { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': offMe }, body: JSON.stringify({ name: 'Off', subjects: ['s'], drafts: [{ email: 'a@b.example', name: 'A', subject: 's' }] }) })).json();
    const offRes = await fetch(`${off}/api/projects/${pr2.id}/replies/read`, { method: 'POST', headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': offMe }, body: JSON.stringify({ reply: reply('hello') }) });
    eq([offRes.status, /not set up/.test((await offRes.json()).error)], [503, true], 'where the reader is not set up, reading a reply says so');
  }

  console.log('a project collected from a mailbox');
  {
    await fetch(BASE + '/mock/reset');
    const threads = [
      { email: 'Jane@CW.example', name: 'Jane Smith', subject: 'RE: Availability at 5700 Granite Pkwy' },
      { email: 'jane@cw.example', name: 'Jane Smith', subject: 'Availability at 5700 Granite Pkwy' },      // the same thread
      { email: 'omar@stream.example', name: 'Omar Reyes', subject: 'FW: 42 Lake Rd flyer' },
    ];
    ok((await api('POST', '/api/projects', { name: 'Plano search', drafts: threads, collect: { since: 'not a date' } })).status === 400, 'collecting needs a date to look from');
    let r = await api('POST', '/api/projects', { name: 'Plano search', drafts: threads, collect: { since: '2026-11-01T06:00:00Z', until: '2026-12-05T05:59:59Z', folder: 'Inbox', words: 'Plano, availability' } });
    ok(r.status === 200 && r.data.id, 'a project is saved from ticked emails', r.data);
    const base = `/api/projects/${r.data.id}`;
    let p = (await api('GET', base)).data.project;
    eq([p.drafts.length, p.drafts.map(d => d.email), p.collect.since, p.collect.folder, p.collect.words, p.owner], [2, ['jane@cw.example', 'omar@stream.example'], '2026-11-01T06:00:00.000Z', 'Inbox', 'Plano, availability', 'dev.user@tsgnational.com'], 'one thread per sender and subject, with where and when it was looked for');
    let list = (await api('GET', '/api/projects')).data.projects;
    eq([list[0].collected, list[0].draftCount], [true, 2], 'the list says the project was collected');

    // more emails later
    r = await api('PATCH', base, { addThreads: [{ email: 'omar@stream.example', name: 'Omar', subject: 'RE: 42 Lake Rd flyer' }, { email: 'ann@cbre.example', name: 'Ann Lee', subject: '77 Hand St' }], since: '2026-10-15T05:00:00Z' });
    eq([r.status, r.data.added, r.data.threadCount], [200, 1, 3], 'emails added later join the project; a thread already there is not doubled');
    p = (await api('GET', base)).data.project;
    eq([p.drafts.length, p.collect.since, p.collect.words], [3, '2026-10-15T05:00:00.000Z', 'Plano, availability'], 'looking further back moves the start date');
    r = await api('PATCH', base, { addThreads: [{ email: 'new@x.example', name: 'N', subject: 'Later' }], since: '2026-11-20T00:00:00Z' });
    eq((await api('GET', base)).data.project.collect.since, '2026-10-15T05:00:00.000Z', 'a later date does not move it forward');
    const many = Array.from({ length: 100 }, (_, i) => ({ email: `b${i}@x.example`, name: 'B', subject: 'S' + i }));
    r = await api('PATCH', base, { addThreads: many });
    ok(r.status === 400 && /100 email threads/.test(r.data.error), 'a project holds up to 100 threads', r.data);
    ok((await api('POST', '/api/projects', { name: 'Big', drafts: many.concat(threads), collect: { since: '2026-11-01' } })).status === 400, 'so does a new one');
    const sent = (await api('POST', '/api/projects', { name: 'Sent', subjects: ['s'], drafts: [{ email: 'a@b.example', name: 'A', subject: 's' }] })).data.id;
    r = await api('PATCH', `/api/projects/${sent}`, { addThreads: [{ email: 'c@d.example', name: 'C', subject: 't' }] });
    ok(r.status === 400 && /collected from a mailbox/.test(r.data.error), 'a project sent from the tool does not take mailbox emails', r.data);
    eq((await api('GET', `/api/projects/${sent}`)).data.project.collect, null, 'and is not marked as collected');

    // its property list: added to, never replaced
    r = await api('POST', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'manual' } },
      { row: { address: '42 Lake Rd' }, source: { kind: 'manual' } },
      { row: { address: '5700 granite pkwy' }, source: { kind: 'manual' } },
      { row: {} },
    ] });
    eq([r.status, r.data.added, r.data.already, r.data.propertyCount], [200, 2, 1, 2], 'a typed list becomes records; an address given twice is one property', r.data);
    let recs = (await api('GET', base + '/properties')).data.properties;
    await api('PATCH', `${base}/properties/${recs[0].pid}`, { data: { rate: '$30.00/SF NNN' } });
    r = await api('POST', base + '/properties', { properties: [{ row: { address: '42 Lake Rd' } }, { row: { address: '77 Hand St', city: 'Dallas' } }] });
    recs = (await api('GET', base + '/properties')).data.properties;
    eq([r.data.added, r.data.already, r.data.propertyCount, recs.map(x => x.row.address), !!recs[0].data.rate, recs[2].source.kind], [1, 1, 3, ['5700 Granite Pkwy', '42 Lake Rd', '77 Hand St'], true, 'manual'], 'adding again leaves what is on file as it is');
    ok((await api('POST', base + '/properties', { properties: [{ row: { address: 'x' } }] }, { token: '' })).status === 401, 'adding properties needs the sign-in');
    eq((await api('GET', '/api/projects')).data.projects.find(x => x.id === p.id).propertyCount, 3, 'the project\'s count follows');

    // a property found in a reply, with no property of the sender on file: the sender is the contact
    r = await api('POST', base + '/replies/apply', { source: { from: 'Ann@CBRE.example', date: '2026-12-02T10:00:00Z', name: 'Ann Lee Park' }, items: [
      { create: { row: { address: '900 Oak Ave', city: 'Irving', state: 'TX', zip: '75038' } }, data: { sf: '20,000 SF' }, status: 'affirmative' },
    ] });
    const made = r.data.results[0];
    eq([made.created, made.property.row.email, made.property.row.firstName, made.property.row.lastName, made.property.source.kind], [true, 'ann@cbre.example', 'Ann', 'Lee Park', 'reply'], 'a property added from a reply takes the sender as its contact when none is on file', made);
    r = await api('POST', base + '/replies/apply', { source: { from: 'x@y.example', date: '2026-12-02T10:00:00Z', name: 'x@y.example' }, items: [{ create: { row: { address: '1 Elm St' } } }] });
    eq([r.data.results[0].property.row.email, r.data.results[0].property.row.firstName], ['x@y.example', ''], 'an email address is not taken for a name');
  }

  console.log('files kept with a property');
  {
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Files', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [{ row: { address: '5700 Granite Pkwy', zip: '75024' }, source: { kind: 'layout' } }, { row: { address: '1 Main St' }, source: { kind: 'layout' } }] });
    let recs = (await api('GET', base + '/properties')).data.properties;
    const [g, m] = recs.map(x => x.pid);
    eq(recs[0].files, [], 'a record starts with no files');
    const flyer = fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf'));
    const png = Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), Buffer.alloc(40, 7)]);
    const up = (pid, buf, name, q = '', opts = {}) => api('POST', `${base}/properties/${pid}/files${q}`, buf, Object.assign({ headers: { 'x-file-name': encodeURIComponent(name) } }, opts));
    const blobsNow = async () => (await fetch(BASE + '/mock/blobs')).json();

    ok((await up(g, flyer, 'flyer.pdf', '', { token: '' })).status === 401, 'keeping a file needs the sign-in');
    ok((await up(g, flyer, 'page.html')).status === 415 && (await up(g, flyer, 'pic.svg')).status === 415 && (await up(g, flyer, 'run.exe')).status === 415, 'only documents and images are kept, nothing a browser would run');
    ok((await up(g, Buffer.from('<html><script>1</script></html>'), 'flyer.pdf')).status === 415, 'a file that is not what its name says is refused');
    ok((await up(g, Buffer.alloc(20 * 1024 * 1024 + 1, 1), 'big.pdf')).status === 413, 'a file over 20 MB is refused');
    ok((await up('nosuchproperty', flyer, 'flyer.pdf')).status === 404, 'an unknown property: 404');
    eq((await blobsNow()).length, 0, 'none of those stored anything');

    let r = await up(g, flyer, '../Granite Flyer (final).pdf', '?from=Jane%40CW.example&date=2026-12-02T15:00:00Z');
    const f = r.data.file;
    eq([r.status, f.name, f.type, f.size, f.src, f.from, f.date, f.by, r.data.already, r.data.files.length], [200, 'Granite Flyer (final).pdf', 'application/pdf', flyer.length, 'reply', 'jane@cw.example', '2026-12-02T15:00:00Z', 'dev.user@tsgnational.com', false, 1], 'a flyer from a reply is kept with whose reply it came from', r.data);
    eq(await blobsNow(), [{ name: `${pr}/${g}/${f.id}`, size: flyer.length, contentType: 'application/pdf' }], 'the bytes go to the project\'s own folder in file storage');
    r = await up(g, flyer, 'same-again.pdf');
    eq([r.data.already, r.data.file.id, r.data.files.length, (await blobsNow()).length], [true, f.id, 1, 1], 'the same file a second time is not stored twice');
    r = await up(g, png, 'photo.png');
    eq([r.data.file.src, r.data.file.type, r.data.files.length], ['upload', 'image/png', 2], 'a file attached by hand');
    recs = (await api('GET', base + '/properties')).data.properties;
    eq([recs[0].files.map(x => x.name), recs[1].files], [['Granite Flyer (final).pdf', 'photo.png'], []], 'the record lists its files');

    // what a file is listed as: "Flyer", "Floor Plan" — its own name when none is given
    const plan = Buffer.concat([flyer, Buffer.from('\n% floor plan')]);
    r = await up(m, plan, 'Suite 200.pdf', '?label=' + encodeURIComponent('  Floor Plan <b>|x  '));
    const planFile = r.data.file;
    eq([r.status, planFile.label, planFile.name], [200, 'Floor Plan b x', 'Suite 200.pdf'], 'a file can be kept under the name it is listed as; markup and the separator are taken out', r.data);
    r = await api('PATCH', `${base}/properties/${g}/files/${f.id}`, { label: 'Flyer' });
    eq([r.status, r.data.file.label, r.data.files.map(x => x.label || '')], [200, 'Flyer', ['Flyer', '']], 'a kept file can be named afterwards');
    ok((await api('PATCH', `${base}/properties/${g}/files/${f.id}`, {})).status === 400 && (await api('PATCH', `${base}/properties/${g}/files/nosuchfile`, { label: 'x' })).status === 404
      && (await api('PATCH', `${base}/properties/${g}/files/${f.id}`, { label: 'x' }, { token: '' })).status === 401, 'naming a file needs a name, a file that is there, and the sign-in');
    r = await api('PATCH', `${base}/properties/${g}/files/${f.id}`, { label: 'x'.repeat(200) });
    eq(r.data.file.label.length, 60, 'a name is kept to 60 characters');
    // a building's photo is listed as "Building Photo", the name the Market Survey tool takes for the photo on a card;
    // one listed as "Photo", as it was before, reads as that
    const shot = recs[0].files.find(x => x.name === 'photo.png');
    r = await api('PATCH', `${base}/properties/${g}/files/${shot.id}`, { label: 'Photo' });
    eq([r.status, r.data.file.label], [200, 'Building Photo'], 'a picture listed as Photo reads as Building Photo', r.data);
    eq((await api('GET', base + '/properties')).data.properties[0].files.find(x => x.id === shot.id).label, 'Building Photo', 'in the record too');
    r = await api('PATCH', `${base}/properties/${g}/files/${shot.id}`, { label: 'Lobby photo' });
    eq(r.data.file.label, 'Lobby photo', 'any other name is kept as typed');
    await api('PATCH', `${base}/properties/${g}/files/${shot.id}`, { label: '' });

    // a PDF with pages taken out is put in the file's own place: the same file, with fewer pages
    {
      const put = (fid, bytes, q = '', opts = {}) => api('PUT', `${base}/properties/${g}/files/${fid}${q}`, bytes, Object.assign({ headers: { 'Content-Type': 'application/pdf' } }, opts));
      const whole = Buffer.concat([flyer, Buffer.from('\n% a brochure of four pages\n')]), shorter = Buffer.concat([flyer, Buffer.from('\n% two pages fewer\n')]);
      const listed = (await api('GET', base + '/properties')).data.properties[0].files.map(x => x.id);
      r = await up(g, whole, 'Brochure.pdf', '?from=Jane%40CW.example&date=2026-12-02T15:00:00Z&label=Brochure');
      const was = r.data.file;
      r = await put(was.id, shorter, '?pages=2&of=4');
      const now = r.data.file || {};
      eq([r.status, now.id, now.name, now.label, now.src, now.from, now.size, now.hash !== was.hash, now.edited && [now.edited.by, now.edited.pages, now.edited.of, /^\d{4}-/.test(now.edited.at)]],
        [200, was.id, 'Brochure.pdf', 'Brochure', 'reply', 'jane@cw.example', shorter.length, true, ['dev.user@tsgnational.com', 2, 4, true]],
        'the file keeps its id, name, label and where it came from; its size is the new one, and it says who took pages out', r.data);
      eq((await blobsNow()).filter(x => x.name === `${pr}/${g}/${was.id}`).map(x => x.size), [shorter.length], 'the bytes are put in the file\'s own place in storage: nothing is added beside it');
      const got = await fetch(BASE + `${base}/properties/${g}/files/${was.id}`, { headers: { 'X-TSG-Auth': ME } });
      eq([got.status, Buffer.from(await got.arrayBuffer()).equals(shorter)], [200, true], 'and that is the file handed out from then on');
      eq((await api('GET', base + '/properties')).data.properties[0].files.map(x => x.id), listed.concat(was.id), 'the record lists the same files in the same order');
      r = await put(was.id, shorter);
      eq([r.status, r.data.same, r.data.file.edited.at], [200, true, now.edited.at], 'the same bytes again change nothing');
      eq([(await put(shot.id, shorter)).status, (await put(was.id, png)).status, (await put('nosuchfile', shorter)).status, (await put(was.id, whole, '', { token: '' })).status], [415, 415, 404, 401],
        'only a PDF has pages to take out, only a PDF is taken in its place, the file has to be there, and the sign-in is needed');
      r = await api('DELETE', `${base}/properties/${g}/files/${was.id}`);
      eq(r.data.files.map(x => x.id), listed, 'the file is removed like any other');
      // a PDF that had pages taken out before it was kept (Pages, from the preview of a reply's attachment) says so from the start
      r = await up(g, shorter, 'Brochure.pdf', '?from=Jane%40CW.example&date=2026-12-02T15:00:00Z&label=Brochure&pages=2&of=4');
      const cut = r.data.file || {};
      eq([r.status, cut.src, cut.edited && [cut.edited.by, cut.edited.pages, cut.edited.of, cut.edited.at === cut.at]], [200, 'reply', ['dev.user@tsgnational.com', 2, 4, true]],
        'a PDF kept with fewer pages than it came with is marked as one that had pages removed, by whom and when', r.data);
      await api('DELETE', `${base}/properties/${g}/files/${cut.id}`);
      r = await up(g, whole, 'Brochure.pdf', '?pages=4&of=4');
      const all = r.data.file || {};
      r = await up(g, Buffer.concat([png, Buffer.alloc(8, 3)]), 'plan.png', '?pages=1&of=3');      // (a picture of its own: not the photo already kept)
      eq([all.edited, (r.data.file || {}).edited], [undefined, undefined], 'a PDF kept with every page, and a picture, are not');
      await api('DELETE', `${base}/properties/${g}/files/${all.id}`);
      await api('DELETE', `${base}/properties/${g}/files/${(r.data.file || {}).id}`);
    }
    r = await api('PATCH', `${base}/properties/${g}/files/${f.id}`, { label: '' });
    eq([r.status, 'label' in r.data.file], [200, false], 'an empty name clears it: the file goes by its own name again');
    await api('DELETE', `${base}/properties/${m}/files/${planFile.id}`);

    // handed back as a download, to signed-in people only
    const dl = await fetch(`${BASE}${base}/properties/${g}/files/${f.id}`, { headers: { 'X-TSG-Auth': ME } });
    const got = Buffer.from(await dl.arrayBuffer());
    eq([dl.status, dl.headers.get('content-type'), dl.headers.get('content-disposition'), dl.headers.get('x-content-type-options'), got.equals(flyer)], [200, 'application/pdf', 'attachment; filename="Granite Flyer (final).pdf"', 'nosniff', true], 'the file comes back byte for byte, as a download');
    ok((await fetch(`${BASE}${base}/properties/${g}/files/${f.id}`)).status === 401, 'not without the sign-in');
    ok((await api('GET', `${base}/properties/${m}/files/${f.id}`)).status === 404 && (await api('GET', `${base}/properties/${g}/files/nosuchfile`)).status === 404, 'a file is found only under its own property');

    // the rest of the record's life leaves the files alone
    await api('PATCH', `${base}/properties/${g}`, { data: { rate: '$30.00/SF NNN' } });
    await api('POST', base + '/replies/apply', { source: { from: 'jane@cw.example', date: '2026-12-03T10:00:00Z' }, items: [{ pid: g, data: { sf: '6,167 SF' } }] });
    await api('PUT', base + '/properties', { properties: [{ row: { address: '5700 Granite Pkwy', zip: '75024' }, data: { yearbuilt: '2001' }, source: { kind: 'layout' } }] });
    recs = (await api('GET', base + '/properties')).data.properties;
    eq([recs.length, recs[0].files.length, recs[0].data.sf, recs[0].data.yearbuilt], [1, 2, '6,167 SF', '2001'], 'a correction, a reply and the list sent again all keep the files');
    await up(g, Buffer.from('a,b\n1,2\n'), 'rents.csv');
    await api('PUT', base + '/properties', { properties: [{ row: { address: '9 New St' }, source: { kind: 'layout' } }] });
    recs = (await api('GET', base + '/properties')).data.properties;
    ok(recs.some(x => x.row.address === '5700 Granite Pkwy' && x.files.length === 3), 'a property holding files is not removed when it is left off the list');

    // ten at most; removing one
    for (let i = 0; i < 7; i++) await up(g, Buffer.from('note ' + i), `n${i}.txt`);
    r = await up(g, Buffer.from('one too many'), 'n8.txt');
    ok(r.status === 400 && /up to 10 files/.test(r.data.error) && (await blobsNow()).length === 10, 'a property holds up to 10 files', r.data);
    r = await api('DELETE', `${base}/properties/${g}/files/${f.id}`);
    eq([r.status, r.data.files.length, (await blobsNow()).some(b => b.name.endsWith(f.id))], [200, 9, false], 'removing a file takes it off the record and out of storage');
    ok((await api('DELETE', `${base}/properties/${g}/files/${f.id}`)).status === 404 && (await api('GET', `${base}/properties/${g}/files/${f.id}`)).status === 404, 'and it is gone');

    // deleting the project takes its files with it
    const other = (await api('POST', '/api/projects', { name: 'Other', subjects: ['s'], drafts: [{ email: 'a@b.example', name: 'A', subject: 's' }] })).data.id;
    await api('PUT', `/api/projects/${other}/properties`, { properties: [{ row: { address: '2 Keep St' } }] });
    const keepPid = (await api('GET', `/api/projects/${other}/properties`)).data.properties[0].pid;
    await api('POST', `/api/projects/${other}/properties/${keepPid}/files`, flyer, { headers: { 'x-file-name': 'keep.pdf' } });
    await api('DELETE', base);
    const left = await blobsNow();
    eq([left.length, left[0].name.startsWith(other + '/')], [1, true], 'deleting a project removes its files, and only its own');
    eq((await (await fetch(BASE + '/api/config')).json()).features.files, true, 'the page is told that files can be kept');
  }

  console.log('Pipedrive: connecting an account and reading the people it owns');
  {
    const CALLBACK = BASE + '/pipedrive-callback.html';
    const pdSet = q => fetch(`${BASE}/mock/pd/set?${q}`);
    const pdLog = async () => (await fetch(BASE + '/mock/pd/log')).json();
    const pdRows = async () => ((await (await fetch(BASE + '/mock/tables')).json()).OutreachPipedrive || []);
    // What the browser does: go to Pipedrive's approval page and come back with a one-time code.
    const approve = async (redirect = CALLBACK) => {
      const cfg = (await api('GET', '/api/config', null, { token: null })).data.pipedrive;
      const res = await fetch(`${cfg.authorizeUrl}?client_id=${encodeURIComponent(cfg.clientId)}&redirect_uri=${encodeURIComponent(redirect)}&state=s1`, { redirect: 'manual' });
      return new URL(res.headers.get('location')).searchParams;
    };
    const everyone = async token => {
      const out = { people: [], noEmail: 0, unsubscribed: 0, pages: 0, missing: false };
      let cursor = '';
      for (let i = 0; i < 10; i++) {
        const r = await api('GET', '/api/pipedrive/people' + (cursor ? '?cursor=' + encodeURIComponent(cursor) : ''), null, { token });
        if (r.status !== 200) return r;
        out.pages++; out.people.push(...r.data.people); out.noEmail += r.data.noEmail; out.unsubscribed += r.data.unsubscribed;
        out.missing = out.missing || r.data.companiesMissing;
        cursor = r.data.next;
        if (!cursor) break;
      }
      return out;
    };

    for (const [url, method] of [['/api/pipedrive/status', 'GET'], ['/api/pipedrive/people', 'GET'], ['/api/pipedrive/connect', 'POST'], ['/api/pipedrive/disconnect', 'POST']]) {
      const r = await api(method, url, method === 'GET' ? null : { x: 1 }, { token: null });
      ok(r.status === 401 && r.data.code === 'signin', `${method} ${url} needs sign-in`, r);
    }
    const cfg = await api('GET', '/api/config', null, { token: null });
    eq([cfg.data.features.pipedrive, cfg.data.pipedrive.clientId, /\/oauth\/authorize$/.test(cfg.data.pipedrive.authorizeUrl)], [true, 'pd-client-id', true], 'the page is told Pipedrive is set up, and where to send the person');
    ok(!JSON.stringify(cfg.data).includes('pd-client-secret'), 'the app\'s secret is not in what the page is told');

    let r = await api('GET', '/api/pipedrive/status');
    eq([r.status, r.data.configured, r.data.connected], [200, true, false], 'not connected to begin with');
    r = await api('GET', '/api/pipedrive/people');
    eq([r.status, r.data.code], [409, 'pipedrive_reconnect'], 'people cannot be read before connecting');

    // connecting
    r = await api('POST', '/api/pipedrive/connect', { code: 'made-up', redirectUri: CALLBACK });
    ok(r.status === 400 && /did not accept/.test(r.data.error), 'a code Pipedrive did not hand out is refused', r.data);
    let back = await approve();
    r = await api('POST', '/api/pipedrive/connect', { code: back.get('code'), redirectUri: 'https://elsewhere.example/steal' });
    ok(r.status === 400 && (await pdRows()).length === 0, 'only this site\'s own callback page is accepted as the return address', r.data);
    r = await api('POST', '/api/pipedrive/connect', { code: back.get('code'), redirectUri: CALLBACK });
    eq([r.status, r.data.connected, r.data.account.name, r.data.account.email, r.data.account.company], [200, true, 'Dana Broker', 'dana.broker@tsgtest.com', 'TSG Test Co'], 'the code is exchanged and the Pipedrive account is named');
    r = await api('POST', '/api/pipedrive/connect', { code: back.get('code'), redirectUri: CALLBACK });
    eq(r.status, 400, 'a code works once');
    r = await api('GET', '/api/pipedrive/status');
    eq([r.data.connected, r.data.account.name], [true, 'Dana Broker'], 'the status says who is connected');
    let rows = await pdRows();
    ok(rows.length === 1 && rows[0].email === 'dev.user@tsgnational.com' && !/\b(at|rt)-\d/.test(JSON.stringify(rows[0])) && !JSON.stringify(r.data).includes('at-'),
      'the tokens are stored for that person only, unreadable as stored, and never sent to the page', rows[0]);
    r = await api('GET', '/api/pipedrive/status', null, { token: TEAMMATE });
    eq([r.data.connected, (await api('GET', '/api/pipedrive/people', null, { token: TEAMMATE })).status], [false, 409], 'a colleague is not connected through someone else\'s approval');

    // the people the connected person owns
    let all = await everyone();
    eq(all.people.map(p => [p.firstName, p.lastName, p.company, p.email]), [
      ['Ana', 'Lopez', 'Acme Logistics', 'ana.lopez@acme.example'],
      ['Ben', 'Okafor', 'Borealis Health', 'ben.okafor@borealis.example'],
      ['Eli', 'Van Der Berg', '', 'eli@solo.example'],
      ['Fay', 'Ng', 'Cedar Retail Group', 'fay.ng@cedar.example'],
      ['Ana', 'Lopez', 'Acme Logistics', 'ana.lopez@acme.example'],
    ], 'name, company and primary email of every person owned, page after page');
    eq([all.pages, all.noEmail, all.unsubscribed, all.missing], [3, 1, 1, false], 'people without an email, and people who unsubscribed, are counted and left out');
    let log = await pdLog();
    ok(log.filter(l => l.what === 'persons').every(l => l.owner === '7' && l.limit === '3'), 'only the connected person\'s own contacts are asked for', log.filter(l => l.what === 'persons'));

    // what Pipedrive can answer along the way
    await pdSet('expire=1');
    all = await everyone();
    log = await pdLog();
    ok(all.people && all.people.length === 5 && log.some(l => l.what === 'token' && l.grant === 'refresh_token'), 'a token Pipedrive no longer accepts is renewed and the call repeated', all);
    ok(!/\b(at|rt)-\d/.test(JSON.stringify(await pdRows())), 'the renewed tokens are stored the same way');
    await pdSet('noConsent=1');
    all = await everyone();
    eq([all.people.length, all.unsubscribed], [6, 0], 'an account without the consent field is still read');
    await pdSet('noConsent=0&ignoreOwner=1');
    all = await everyone();
    ok(all.people.length === 5 && !all.people.some(p => p.lastName === 'Else'), 'a contact owned by someone else is left out even if Pipedrive sends it', all.people);
    await pdSet('ignoreOwner=0&orgsDown=1');
    all = await everyone();
    eq([all.people.length, all.people[0].company, all.missing], [5, '', true], 'when company names cannot be read, the people still come, and the page is told');
    await pdSet('orgsDown=0&busy=1');
    r = await api('GET', '/api/pipedrive/people');
    ok(r.status === 429 && /limiting requests/.test(r.data.error), 'Pipedrive\'s rate limit is reported as such', r.data);
    await pdSet('busy=0');

    // the approval withdrawn in Pipedrive
    await pdSet('revoke=1');
    r = await api('GET', '/api/pipedrive/people');
    eq([r.status, r.data.code, (await api('GET', '/api/pipedrive/status')).data.connected, (await pdRows()).length], [409, 'pipedrive_reconnect', false, 0], 'an approval withdrawn in Pipedrive asks the person to connect again, and the stored tokens are dropped');

    // disconnecting
    back = await approve();
    await api('POST', '/api/pipedrive/connect', { code: back.get('code'), redirectUri: CALLBACK });
    eq((await api('GET', '/api/pipedrive/status')).data.connected, true, 'connected again');
    r = await api('POST', '/api/pipedrive/disconnect');
    log = await pdLog();
    const revoke = log.filter(l => l.what === 'revoke').pop();
    eq([r.status, r.data.connected, (await pdRows()).length, revoke && revoke.known, revoke && revoke.basic], [200, false, 0, true, true], 'Disconnect deletes the stored tokens and tells Pipedrive to cancel them');
    eq((await api('GET', '/api/pipedrive/people')).status, 409, 'and nothing can be read afterwards');
    eq((await api('POST', '/api/pipedrive/disconnect')).status, 200, 'disconnecting twice is harmless');
    eq((await api('GET', '/api/pipedrive/nonsense')).status, 404, 'an unknown action is a 404');

    // a site where Pipedrive is not set up
    const off = `http://127.0.0.1:${process.env.PORT_NOAI || 4381}`;
    const offTok = (await (await fetch(`${off}/mock/token?email=dev.user@tsgnational.com`)).json()).token;
    const offCfg = await (await fetch(off + '/api/config')).json();
    const offStatus = await (await fetch(off + '/api/pipedrive/status', { headers: { 'X-TSG-Auth': offTok } })).json();
    const offConnect = await fetch(off + '/api/pipedrive/connect', { method: 'POST', headers: { 'X-TSG-Auth': offTok, 'Content-Type': 'application/json' }, body: JSON.stringify({ code: 'x', redirectUri: off + '/pipedrive-callback.html' }) });
    eq([offCfg.features.pipedrive, offCfg.pipedrive, offStatus.configured, offStatus.connected, offConnect.status], [false, null, false, false, 503], 'where Pipedrive is not set up, the page is told so and nothing can be connected');
  }

  console.log('error tracking: what people ran into, kept and emailed');
  {
    await fetch(BASE + '/mock/reset');
    const BOSS = await tok('email=Boss@tsgtest.com&name=The%20Boss');
    const tables = async () => (await (await fetch(BASE + '/mock/tables')).json()).OutreachErrors || [];
    const mails = async () => (await (await fetch(BASE + '/mock/log')).json()).filter(e => e.svc === 'mail');
    const report = (body, opts = {}) => api('POST', '/api/errors', body, Object.assign({ headers: { 'X-TSG-Report': '1', 'User-Agent': 'CheckBrowser/1.0' } }, opts));
    const groups = async () => (await tables()).filter(e => e.partitionKey === 'group');

    // what is taken and what is not
    let r = await api('POST', '/api/errors', { kind: 'message', message: 'x' }, { token: null });
    ok(r.status === 400, 'a report without the page\'s own header is refused', r);
    r = await report({ kind: 'server', message: 'x' }, { token: null });
    ok(r.status === 400, 'the page cannot send the kind the server keeps for itself', r);
    r = await report({ kind: 'message', message: '   ' }, { token: null });
    ok(r.status === 400, 'a report needs a message', r);
    r = await report({ kind: 'message', message: 'x'.repeat(9000) }, { token: null });
    ok(r.status === 400, 'a report larger than a few thousand characters is refused', r);
    eq((await tables()).length, 0, 'nothing refused is kept');

    // a failed sign-in: nobody is signed in, and it is kept and emailed all the same
    const signIn = n => `Sign-in isn’t set up for this address yet. (AADSTS9002326) Trace ID: fd3971b3-f33e-47a6-9dbf-8d079f89${n} Timestamp: 2026-12-07 22:07:${n.slice(0, 2).replace(/\D/g, '5')}Z`;
    r = await report({ kind: 'signin', message: signIn('8a00'), detail: 'invalid_request: 9002326', page: 'generate', where: 'signInNote' }, { token: null });
    ok(r.status === 200 && r.data.ok && r.data.stored, 'a report is taken without a sign-in', r);
    let g = await groups();
    eq([g.length, g[0].kind, g[0].count, g[0].lastWho, g[0].lastPage, JSON.parse(g[0].peopleJson)], [1, 'signin', 1, '', 'generate', ['not signed in']], 'it is kept as one error, met by someone not signed in');
    let m = await mails();
    eq([m.length, m[0].to, m[0].from], [1, ['boss@tsgtest.com'], 'notices@tsgtest.com'], 'the first time an error happens it is emailed to the person in ADMIN_EMAILS');
    ok(/^Outreach error: Sign-in isn’t set up/.test(m[0].subject) && /AADSTS9002326/.test(m[0].html) && /Not signed in/.test(m[0].html) && /invalid_request: 9002326/.test(m[0].html) && /CheckBrowser\/1\.0/.test(m[0].html) && /#\/errors/.test(m[0].html), 'the email says what, who, the detail, the browser, and links to the Errors list', m[0]);

    // the same error again, by a signed-in person: one error, counted, no second email
    r = await report({ kind: 'signin', message: signIn('1b22'), page: 'followup' });
    g = await groups();
    eq([g.length, g[0].count, g[0].lastWho, g[0].lastPage, JSON.parse(g[0].peopleJson)], [1, 2, 'dev.user@tsgnational.com', 'followup', ['not signed in', 'dev.user@tsgnational.com']], 'the same error with another trace id and time is the same error, counted, with who met it');
    eq((await mails()).length, 1, 'a repeat within the hour is not emailed again');
    ok((await tables()).filter(e => e.partitionKey.startsWith('e-')).length === 2, 'each time it happened is kept');
    ok(!JSON.stringify(await tables()).includes('127.0.0.1'), 'the address of the computer is not kept');

    // a different error is its own entry and its own email
    await report({ kind: 'message', message: 'No contacts were found in that file.', where: 'extractStatus', page: 'generate' }, { token: TEAMMATE });
    await report({ kind: 'script', message: 'x is not defined', detail: '/index.html:10:5\nReferenceError: x is not defined' }, { token: TEAMMATE });
    eq([(await groups()).length, (await mails()).length], [3, 3], 'different errors are listed and emailed separately');
    ok(/<b>|<script/.test('<b>') && !/<script>alert/.test((await (async () => { await report({ kind: 'message', message: '<script>alert(1)</script> broke' }, { token: TEAMMATE }); return (await mails()).pop().html; })())), 'what a report says is never markup in the email');

    // who can read the list
    r = await api('GET', '/api/errors', null, { token: null });
    ok(r.status === 401 && r.data.code === 'signin', 'the list needs a sign-in', r);
    r = await api('GET', '/api/errors');
    ok(r.status === 403 && /ADMIN_EMAILS/.test(r.data.error), 'the list is closed to anyone not named in ADMIN_EMAILS', r);
    for (const [method, url] of [['GET', '/api/errors/' + g[0].rowKey], ['DELETE', '/api/errors/' + g[0].rowKey], ['DELETE', '/api/errors']]) {
      r = await api(method, url);
      ok(r.status === 403, `${method} ${url.replace(/[0-9a-f]{24}/, ':id')} is closed to them too`, r);
    }
    eq((await groups()).length, 4, 'nothing was cleared by someone who may not');
    eq([(await api('GET', '/api/errors/access')).data.admin, (await api('GET', '/api/errors/access', null, { token: BOSS })).data.admin, (await api('GET', '/api/errors/access', null, { token: null })).status], [false, true, 401], 'the page is told who may open the list');

    // the list
    r = await api('GET', '/api/errors', null, { token: BOSS });
    ok(r.status === 200 && r.data.errors.length === 4 && r.data.mail.configured && r.data.mail.to === 1, 'the person in ADMIN_EMAILS reads the list', r.data);
    eq(r.data.errors.map(e => e.kind), ['message', 'script', 'message', 'signin'], 'the latest error is first');
    const first = r.data.errors[3];
    eq([first.count, first.kindLabel, first.people, first.lastWho, first.mailError], [2, 'Sign-in', ['not signed in', 'dev.user@tsgnational.com'], 'dev.user@tsgnational.com', ''], 'an entry carries its count and who met it');
    r = await api('GET', '/api/errors/' + first.id, null, { token: BOSS });
    eq(r.data.events.map(e => [e.who, e.page, e.where, e.detail, e.ua]), [['dev.user@tsgnational.com', 'followup', '', '', 'CheckBrowser/1.0'], ['', 'generate', 'signInNote', 'invalid_request: 9002326', 'CheckBrowser/1.0']], 'the times it happened, the latest first, with page, detail and browser');
    r = await api('GET', '/api/errors/not-an-id', null, { token: BOSS });
    ok(r.status === 404, 'an id that is not one is not looked up', r);

    // a request that fails on the server is on the list by itself, with what went wrong underneath
    await fetch(BASE + '/mock/break?table=OutreachProjects');
    r = await api('GET', '/api/projects');
    await fetch(BASE + '/mock/break');
    ok(r.status === 500 && r.data.error === 'Something went wrong saving or loading projects.', 'a failure on the server is answered as before', r);
    let listed = (await api('GET', '/api/errors', null, { token: BOSS })).data.errors[0];
    eq([listed.kind, listed.message, listed.lastWho], ['server', 'GET /api/projects answered 500: Something went wrong saving or loading projects.', 'dev.user@tsgnational.com'], 'that failure is on the list, with who was asking');
    const ev = (await api('GET', '/api/errors/' + listed.id, null, { token: BOSS })).data.events[0];
    ok(/the storage service is not answering/.test(ev.detail) && /\n\s+at /.test(ev.detail), 'and it carries what went wrong underneath', ev);
    // the newer routes answer with a reference; the entry carries the same one
    await fetch(BASE + '/mock/break?table=OutreachPipedrive');
    r = await api('GET', '/api/pipedrive/status');
    await fetch(BASE + '/mock/break');
    ok(r.status === 500 && /^Something went wrong\. Reference MR-[0-9A-F]{8}\.$/.test(r.data.error), 'a newer route answers a failure with a reference', r);
    listed = (await api('GET', '/api/errors', null, { token: BOSS })).data.errors[0];
    eq([listed.kind, listed.message, listed.lastRef], ['server', 'GET /api/pipedrive/status answered 500: Something went wrong.', r.data.ref], 'that failure is on the list under the same reference');
    m = await mails();
    ok(m.length === 6 && /answered 500/.test(m[4].subject) && m[5].html.includes(r.data.ref) && /storage service is not answering/.test(m[5].html), 'both are emailed, with the reference and what went wrong', m.map(x => x.subject));

    // a mailbox that refuses: the error is kept, and the list says the email did not go
    await fetch(BASE + '/mock/break?mail=1');
    r = await report({ kind: 'message', message: 'The file could not be read.' });
    await fetch(BASE + '/mock/break?mail=0');
    const unsent = (await api('GET', '/api/errors', null, { token: BOSS })).data.errors[0];
    ok(r.status === 200 && unsent.message === 'The file could not be read.' && /Graph sendMail failed: 403/.test(unsent.mailError), 'when the email cannot be sent the error is still kept, and the list says so', unsent);

    // clearing
    r = await api('DELETE', '/api/errors/' + first.id, null, { token: BOSS });
    let left = await tables();
    ok(r.status === 200 && !left.some(e => e.rowKey === first.id || e.partitionKey === 'e-' + first.id), 'Clear takes one error off the list with every time it happened', left.length);
    // cleared, then it happens again: it is new again, and emailed again
    const before = (await mails()).length;
    await report({ kind: 'signin', message: signIn('3c44') }, { token: null });
    eq([(await groups()).find(e => e.rowKey === first.id).count, (await mails()).length - before], [1, 1], 'an error that comes back after being cleared is new again');
    r = await api('DELETE', '/api/errors', null, { token: BOSS });
    left = await tables();
    ok(r.status === 200 && r.data.cleared === 7 && left.every(e => e.partitionKey === 'meta'), 'Clear all empties the list', [r.data, left.map(e => e.partitionKey)]);

    // one sender cannot flood the list or the inbox
    await fetch(BASE + '/mock/reset');
    const codes = [];
    for (let i = 0; i < 43; i++) codes.push((await report({ kind: 'message', message: `Flood ${String.fromCharCode(97 + (i % 26))}${String.fromCharCode(97 + Math.floor(i / 26))} failed` }, { token: null })).status);
    eq([codes.filter(c => c === 200).length, codes.filter(c => c === 429).length], [40, 3], 'one sender is taken 40 times an hour, then refused');
    eq([(await groups()).length, (await mails()).length], [40, 20], 'and however many different errors arrive, at most 20 emails go out in an hour');
    r = await report({ kind: 'message', message: 'A real one from someone else' });
    ok(r.status === 200, 'someone else is still heard', r);
    await fetch(BASE + '/mock/reset');

    // a site where the emails and the list are not set up: errors are kept, nobody is emailed, nobody opens the list
    const off = `http://127.0.0.1:${process.env.PORT_NOAI || 4381}`;
    await fetch(off + '/mock/reset');
    const offTok = (await (await fetch(`${off}/mock/token?email=boss@tsgtest.com`)).json()).token;
    const offReport = await fetch(off + '/api/errors', { method: 'POST', headers: { 'X-TSG-Report': '1', 'Content-Type': 'application/json' }, body: JSON.stringify({ kind: 'message', message: 'Kept without email' }) });
    const offKept = ((await (await fetch(off + '/mock/tables')).json()).OutreachErrors || []).filter(e => e.partitionKey === 'group');
    const offMail = (await (await fetch(off + '/mock/log')).json()).filter(e => e.svc === 'mail');
    const offAccess = await (await fetch(off + '/api/errors/access', { headers: { 'X-TSG-Auth': offTok } })).json();
    const offList = await fetch(off + '/api/errors', { headers: { 'X-TSG-Auth': offTok } });
    eq([offReport.status, offKept.length, offKept[0] && offKept[0].mailedAt, offMail.length, offAccess.admin, offAccess.mail, offList.status], [200, 1, '', 0, false, { configured: false, to: 0 }, 403], 'where it is not set up, errors are kept, nobody is emailed, and the list is closed');
    await fetch(off + '/mock/reset');
  }

  console.log('Monday.com: every board and its groups, however many the account holds');
  {
    // The stand-in account (dev-server.js) holds 864 objects over five pages of 200, most of them
    // sub-item boards, docs and custom objects; the two boards people ask for are the oldest.
    await fetch(BASE + '/mock/reset');
    let r = await api('GET', '/api/monday/boards');
    ok(r.status === 503 && /not connected/i.test(r.data.error), 'where Monday.com is not set up the board list says so', r);
    await fetch(`${BASE}/mock/monday?on=1`);
    r = await api('GET', '/api/monday/boards');
    const boards = (r.data && r.data.boards) || [];
    eq([r.status, boards.length, new Set(boards.map(b => b.id)).size], [200, 289, 289], 'every board is listed, past the first page, each one once');
    ok(boards.every(b => /^(Project board \d+|Outreach board|Dallas Retail 2019)$/.test(b.name)), 'sub-item boards, docs and custom objects are left out');
    eq([boards[0].id, boards[boards.length - 1].id], ['1000', '88'], 'newest first, as Monday lists them');
    eq(boards.filter(b => b.id === '88').map(b => [b.name, b.workspaceId, b.groups]), [['Dallas Retail 2019', '5', [{ id: 'g_up', title: 'Uptown' }, { id: 'g_de', title: 'Deep Ellum' }]]], 'the oldest board is found, with its groups');
    eq(boards.filter(b => b.id === '77').map(b => b.groups), [[{ id: 'g1', title: 'Market' }]], 'and so is the board before it');
    ok(boards.every(b => Array.isArray(b.groups) && b.groups.length), 'every board carries its groups');
    const ws = r.data.workspaces || [];
    eq([ws.length, new Set(ws.map(w => w.id)).size, ws[0].name, ws[100] && ws[100].name], [101, 101, 'Research Department', 'Workspace 100'], 'every workspace is listed, past the first hundred');
    await fetch(BASE + '/mock/reset');
  }

  console.log('the response report: a board that already holds something');
  {
    await fetch(BASE + '/mock/reset');
    const mondayNow = async (q = '') => (await fetch(`${BASE}/mock/monday${q}`)).json();
    const item = async name => (await mondayNow()).items.find(x => x.name === name);
    const setQ = pairs => '?' + pairs.map(x => 'set=' + encodeURIComponent(x)).join('&');
    // the board hands its items over two at a time: the row asked for is on the second page
    await mondayNow('?on=1&pageSize=2&items=' + encodeURIComponent('4100 Meridian Pkwy|220 Lakeshore Blvd|9 Elm Street|500 Oak Ave'));
    await mondayNow(setQ(['9 Elm Street:notes:Called 11/20, waiting on the landlord.', '9 Elm Street:sf:5,000 SF', '9 Elm Street:elim:Too Small', '500 Oak Ave:flink:https://old.example/oak.pdf']));
    const pdf = Buffer.from('%PDF-1.4 flyer').toString('base64');
    const reply = (over = {}) => Object.assign({
      fromEmail: 'Bo@Brokerage.example', fromName: 'Bo Diaz', receivedAt: '2026-12-02T15:00:00Z', subject: 'RE: 9 Elm St.', note: '',
      bodyText: 'We have 7,200 SF available at $31.00 NNN.\nFlyer attached.\n\nFrom: Dev User\nSent: Monday, November 30, 2026\nTo: Bo Diaz\nSubject: 9 Elm St.\n\nIs anything available?',
      addresses: ['9 Elm St.', '77 New Rd'],
      fields: { '9 elm st.': { squareFootage: '7,200 SF', flyerLink: 'https://bro.example/elm.pdf' }, '77 new rd': { squareFootage: '', flyerLink: '' } },
    }, over);
    const check = (replies, boardId = '77') => api('POST', '/api/respond/check', { target: { boardId }, replies });
    const send = (replies, existing) => api('POST', '/api/respond', Object.assign({ target: { type: 'existing', boardId: '77' }, replies }, existing ? { existing } : {}));

    ok((await check([reply()], '')).status === 400 && (await check([])).status === 400 && (await api('POST', '/api/respond/check', { target: { boardId: '77' }, replies: [reply()] }, { token: '' })).status === 401,
      'the check needs a board, replies and the sign-in');
    let r = await check([reply({ hasFiles: true })]);
    eq([r.status, r.data.matched, r.data.new, r.data.conflicts], [200, 1, 1, [
      { address: '9 Elm St.', item: '9 Elm Street', column: 'Notes', current: 'Called 11/20, waiting on the landlord.', incoming: 'We have 7,200 SF available at $31.00 NNN.\nFlyer attached. *File Attached*' },
      { address: '9 Elm St.', item: '9 Elm Street', column: 'Square footage', current: '5,000 SF', incoming: '7,200 SF' },
    ]], 'before anything is written, the rows that already hold something a reply would change are listed: the row is found under another spelling of its street, on a later page', r.data);
    eq((await mondayNow()).log.length, 0, 'the check changes nothing on the board');
    r = await check([reply({ fields: undefined, addresses: ['9 Elm St.'] })]);
    eq(r.data.conflicts.map(c => [c.column, !!c.unread]), [['Notes', false], ['Square footage', true]], 'for a reply not read on the page, the square footage is only known once it is processed: the row is still named');
    r = await check([reply({ note: 'Called 11/20, waiting on the landlord.', fields: { '9 elm st.': { squareFootage: '5,000 sf', flyerLink: '' } }, addresses: ['9 Elm St.'] })]);
    eq(r.data.conflicts, [], 'a reply that says what the board already says is no conflict');
    r = await check([reply({ addresses: ['500 Oak Ave'], fields: { '500 oak ave': { squareFootage: '', flyerLink: 'https://new.example/oak.pdf' } }, note: 'x' })]);
    eq(r.data.conflicts.map(c => [c.column, c.current, c.incoming]), [['Flyer Link', 'https://old.example/oak.pdf', 'https://new.example/oak.pdf']], 'a different flyer link is one');
    // the Notes of a row are its property's own notes (noteBy, by address); a property with none sends the broker's message
    r = await check([reply({ noteBy: { '9 Elm St.': 'Corner suite. Pylon sign.', 'Somewhere Else': 'not this reply\'s' } })]);
    eq(r.data.conflicts.filter(c => c.column === 'Notes').map(c => [c.address, c.incoming]), [['9 Elm St.', 'Corner suite. Pylon sign.']], 'a property\'s own notes are what its row is sent', r.data);
    r = await check([reply({ note: 'Typed on the email.', noteBy: { '9 elm st.': 'Corner suite.' } })]);
    eq(r.data.conflicts.filter(c => c.column === 'Notes').map(c => c.incoming), ['Typed on the email.'], 'a note of the reply itself (one about no property on file, or not moved yet) goes as typed');

    // keep what is there: only the blanks are filled
    r = await send([reply({ attachments: [{ name: 'Elm flyer.pdf', contentBytes: pdf }] })], 'keep');
    let elm = await item('9 Elm Street'), fresh = await item('77 New Rd');
    eq([r.data.updated, r.data.createdItems, r.data.messages, r.data.failed, r.data.results.map(x => [x.address, x.kept || [], x.replaced || []])], [1, 1, 2, [], [['9 Elm St.', ['Notes', 'Square footage'], []], ['77 New Rd', [], []]]], '"keep": the reply is processed and says what it left alone', r.data);
    eq([elm.values.notes, elm.values.sf, elm.values.flink, elm.values.estatus, elm.values.erecv, elm.values.elim], ['Called 11/20, waiting on the landlord.', '5,000 SF', 'https://bro.example/elm.pdf', '*Email Received', '2026-12-02', 'Too Small'],
      'what the row held is kept, the blank Flyer Link is filled, the status and date are set, and the reason a broker chose is not put back to Pending');
    eq([fresh.values.notes, fresh.values.elim, fresh.values.cemail, (await mondayNow()).items.length], ['We have 7,200 SF available at $31.00 NNN.\nFlyer attached. *File Attached*', 'Pending', 'bo@brokerage.example', 5], 'an address the board does not have becomes a new row, once');
    // the email itself
    eq(elm.updates, ['Reply from Bo Diaz (bo@brokerage.example), received 2026-12-02 15:00 UTC\nSubject: RE: 9 Elm St.\nWe have 7,200 SF available at $31.00 NNN.\nFlyer attached.\nAttachments: Elm flyer.pdf'],
      'the broker\'s message is posted on the item\'s updates, without the thread quoted under it');
    eq([elm.files.map(x => [x.column, x.name]), fresh.files.length], [[['ffile', 'Elm flyer.pdf']], 1], 'the attachment goes to the row\'s File column');

    // replace: the newer reply's values go over what is there
    r = await send([reply({ attachments: [{ name: 'Elm flyer.pdf', contentBytes: pdf }] })]);
    elm = await item('9 Elm Street');
    eq([r.data.updated, r.data.createdItems, r.data.messages, r.data.results[0].replaced, r.data.results[0].kept], [2, 0, 0, ['Notes', 'Square footage'], undefined], 'without "keep" the reply replaces what the row holds, and says so; the same email is not posted a second time', r.data);
    eq([elm.values.notes, elm.values.sf, elm.values.elim, elm.updates.length, elm.files.length, (await mondayNow()).items.length], ['We have 7,200 SF available at $31.00 NNN.\nFlyer attached. *File Attached*', '7,200 SF', 'Too Small', 1, 1, 5],
      'the row now holds the reply; its file is not added twice and no row is doubled');
    // a later reply from the same broker: new information for the same row
    r = await send([reply({ receivedAt: '2026-12-09T10:15:00Z', note: 'Now 8,000 SF; rate dropped.', addresses: ['9 Elm Street'], fields: { '9 elm street': { squareFootage: '8,000 SF', flyerLink: '' } }, attachments: [{ name: 'Elm floor plan.pdf', contentBytes: pdf }] })]);
    elm = await item('9 Elm Street');
    eq([r.data.messages, r.data.results[0].replaced, elm.values.notes, elm.values.sf, elm.values.flink, elm.values.erecv, elm.updates.length, elm.files.map(x => x.name)],
      [1, ['Notes', 'Square footage'], 'Now 8,000 SF; rate dropped. *File Attached*', '8,000 SF', 'https://bro.example/elm.pdf', '2026-12-09', 2, ['Elm flyer.pdf', 'Elm floor plan.pdf']],
      'a later reply updates the row: the typed note and the new size replace the old, a link it does not give is left, its message and file are added');
    // add to what is there: the new under the old, nothing deleted
    const more = () => reply({ receivedAt: '2026-12-11T09:00:00Z', note: 'Second floor also open.', addresses: ['9 Elm Street'], fields: { '9 elm street': { squareFootage: '4,500 SF', flyerLink: 'https://bro.example/elm-2.pdf' } } });
    r = await send([more()], 'add');
    elm = await item('9 Elm Street');
    eq([r.data.messages, r.data.results[0].added, r.data.results[0].replaced, r.data.results[0].kept], [1, ['Notes', 'Square footage', 'Flyer Link'], undefined, undefined], '"add": the reply says which columns it added to, and replaces none', r.data);
    eq([elm.values.notes, elm.values.sf, elm.values.flink, elm.values.erecv, elm.updates.length],
      ['Now 8,000 SF; rate dropped.\n\n12/11/2026: Second floor also open. *File Attached*', '8,000 SF; 4,500 SF', 'https://bro.example/elm.pdf | https://bro.example/elm-2.pdf', '2026-12-11', 3],
      'the earlier note, size and link are still there, with the new ones beside them: the note under the earlier one with the reply\'s date');
    r = await send([more()], 'add');
    const again = await item('9 Elm Street');
    eq([r.data.messages, r.data.results[0].added, again.values.notes, again.values.sf, again.values.flink, again.updates.length], [0, undefined, elm.values.notes, elm.values.sf, elm.values.flink, 3], 'the same reply added a second time adds nothing');
    {
      const { mergeRow } = require('../api/src/shared/boardmerge');
      const has = { notes: true, squareFootage: true, flyerLink: true };
      const held = { notes: 'Called 11/20. *File Attached*', squareFootage: '5,000 SF', flyerLink: 'Flyer - https://old.example/a.pdf' };
      const inc = { notes: 'Now 8,000 SF.', squareFootage: '8,000 SF', flyerLink: 'https://new.example/b.pdf' };
      let m = mergeRow(held, inc, { mode: 'add', types: { flyerLink: 'link' }, has, when: '2026-12-09' });
      eq([m.write, m.added, m.replaced], [{ squareFootage: '5,000 SF; 8,000 SF', flyerLink: 'https://new.example/b.pdf', notes: 'Called 11/20.\n\n12/09/2026: Now 8,000 SF.\n\nEarlier flyer link: https://old.example/a.pdf *File Attached*' }, ['Notes', 'Square footage', 'Flyer Link'], []],
        'a link column holds one link: it takes the new one, and the earlier link is kept in Notes; the file mark stays at the end');
      m = mergeRow(held, inc, { mode: 'add', types: { flyerLink: 'link' }, has: { squareFootage: true, flyerLink: true } });
      eq([m.write.flyerLink, m.added, m.replaced], ['https://new.example/b.pdf', ['Square footage'], ['Flyer Link']], 'with no Notes column to keep it in, the earlier link is replaced, and the result says so');
      m = mergeRow({ squareFootage: '5000' }, inc, { mode: 'add', types: { squareFootage: 'numbers' }, has });
      eq([m.write.squareFootage, m.replaced], ['8,000 SF', ['Square footage']], 'a number column holds one figure: the new one replaces it');
      m = mergeRow({ squareFootage: '18,000 SF', notes: 'now 8,000 sf.' }, inc, { mode: 'add', types: {}, has });
      eq([m.write, m.added], [{ squareFootage: '18,000 SF; 8,000 SF', flyerLink: 'https://new.example/b.pdf' }, ['Square footage']], 'a note the row already carries is not added again; a size is compared whole, so 8,000 is not taken for part of 18,000');
      m = mergeRow({ notes: 'x'.repeat(1995) }, { notes: 'The newest note.' }, { mode: 'add', types: {}, has, when: '2026-12-09' });
      ok(m.write.notes.length <= 2000 && m.write.notes.endsWith('12/09/2026: The newest note.') && m.write.notes.startsWith('…x'), 'when the column is full, the oldest text gives way and the newest note is whole', m.write.notes.length);
      m = mergeRow({}, inc, { mode: 'add', types: {}, has });
      eq([m.write.notes, m.write.squareFootage, m.write.flyerLink, m.added], [inc.notes, inc.squareFootage, inc.flyerLink, []], 'a blank row is simply filled');
      m = mergeRow({ notes: 'Now 8,000 SF.', squareFootage: '8,000 sf', flyerLink: 'https://old.example/a.pdf | https://new.example/b.pdf' }, inc, { types: {}, has });
      eq([m.write, m.replaced], [{}, []], 'a row that already says what the reply says is not written to, whatever was chosen');
      eq([mergeRow(held, inc, { mode: 'keep', types: {}, has }).kept, mergeRow(held, inc, { types: {}, has }).replaced], [['Notes', 'Square footage', 'Flyer Link'], ['Notes', 'Square footage', 'Flyer Link']], 'keep and replace are as before');
    }
    // when the updates cannot be posted, the row is still written and the reason is given
    await mondayNow('?failUpdates=1');
    r = await send([reply({ receivedAt: '2026-12-10T08:00:00Z', addresses: ['220 Lakeshore Blvd'], fields: { '220 lakeshore blvd': { squareFootage: '3,000 SF', flyerLink: '' } } })]);
    eq([r.data.updated, r.data.messages, r.data.failed.map(x => /^Email message: /.test(x.error)), (await item('220 Lakeshore Blvd')).values.sf], [1, 0, [true], '3,000 SF'], 'a board that refuses the update still gets its row, and the failure is named');
    const { messageOf } = require('../api/src/shared/replymap');
    eq([messageOf('Yes, 2,000 SF.\n\nOn Mon, Nov 30, 2026 at 9:00 AM Dev User <dev@x.com> wrote:\n> Is anything available?'), messageOf('Available now.\n________________________________\nFrom: Dev\nSent: Monday'), messageOf('-----Original Message-----\nFrom: Dev'), messageOf('From: me to you, nothing quoted')],
      ['Yes, 2,000 SF.', 'Available now.', '-----Original Message-----\nFrom: Dev', 'From: me to you, nothing quoted'], 'the thread quoted under a reply is cut off, however the mail program marks it; a reply that is only a quote is kept whole');
    await fetch(BASE + '/mock/reset');
  }

  console.log('Share with Team: a share, the Team View, the board and the report');
  {
    await fetch(BASE + '/mock/reset');
    const mondayNow = async (q = '') => (await fetch(`${BASE}/mock/monday${q}`)).json();
    const pr = (await api('POST', '/api/projects', { name: 'Plano Office', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const base = `/api/projects/${pr}`;

    for (const [url, method] of [['/api/me', 'GET'], ['/api/me', 'PUT'], [base + '/shares', 'GET'], [base + '/shares', 'POST'],
      [base + '/shares/9999999999999-abcdef', 'GET'], [base + '/shares/9999999999999-abcdef', 'PATCH'],
      [base + '/shares/9999999999999-abcdef/properties/abcdefgh', 'PATCH'], [base + '/shares/9999999999999-abcdef/report', 'GET']]) {
      const r = await api(method, url, method === 'GET' ? null : { x: 1 }, { token: null });
      ok(r.status === 401 && r.data.code === 'signin', `${method} ${url.replace(pr, '{id}')} needs sign-in`, r);
    }

    // The signature: name and email from the sign-in, title and phone kept per person.
    let me = (await api('GET', '/api/me')).data.me;
    eq(me, { email: 'dev.user@tsgnational.com', name: 'Dev User', title: '', phone: '' }, 'a signature starts with the name and email of the sign-in');
    me = (await api('PUT', '/api/me', { title: 'Market Research Analyst', phone: '(214) 555-0100' })).data.me;
    eq([me.title, me.phone, me.name], ['Market Research Analyst', '(214) 555-0100', 'Dev User'], 'title and phone are saved');
    eq((await api('GET', '/api/me', null, { token: TEAMMATE })).data.me.title, '', 'each person has their own');

    const none = await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], message: 'hi', columns: 'all' });
    ok(none.status === 400 && /no properties/.test(none.data.error), 'a project with no properties on file cannot be shared', none);

    await api('PUT', base + '/properties', { properties: [
      { row: { address: '4100 Meridian Pkwy', propertyName: 'Meridian Park Three', leasingCompany: 'Northfield', firstName: 'Jane', lastName: 'Alvarez', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' },
        data: { sf: '8,450 SF', rate: '$34.50/SF NNN', flyer: 'https://northfield.example/meridian-4100' }, source: { kind: 'layout' } },
      { row: { address: '220 Lakeshore Blvd', city: 'Plano', state: 'TX', zip: '75024' }, data: { sf: '12,000 SF' }, source: { kind: 'layout' } },
      { row: { address: '915 Alder St', city: 'Plano' }, source: { kind: 'layout' } },
    ] });
    let [mer, lake, alder] = (await api('GET', base + '/properties')).data.properties.map(x => x.pid);

    const forForm = (await api('GET', base + '/shares')).data;
    eq([forForm.shares, forForm.properties], [[], 3], 'a project starts with no shares');
    eq(forForm.columns.map(c => c.key), ['propertyName', 'city', 'state', 'zip', 'leasingCompany', 'firstName', 'lastName', 'email', 'f.sf', 'f.rate', 'f.flyer'], 'the columns offered are the ones that hold something');

    // Who a share may go to: TSG addresses only.
    for (const [to, why] of [[['broker@gmail.com'], /TSG addresses only/], [['not an address'], /not an email address/], [[], /at least one person/]]) {
      const r = await api('POST', base + '/shares', { to, message: 'hi', columns: 'all' });
      ok(r.status === 400 && why.test(r.data.error), `a share to ${JSON.stringify(to)} is refused`, r);
    }
    const noCols = await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], columns: ['nope'] });
    ok(noCols.status === 400 && /at least one column/.test(noCols.data.error), 'a share needs a column, or all of them', noCols);

    // A share of chosen columns, with no board.
    const made = await api('POST', base + '/shares', { to: ['Second.User@tsgnational.com', 'second.user@tsgnational.com'], subject: 'Plano Office: for your review', message: 'Please pick your top three.', columns: ['f.rate', 'propertyName', 'f.sf'] });
    const sid = made.data.share && made.data.share.id;
    eq([made.status, made.data.share.to, made.data.share.columns, made.data.share.state, made.data.share.createdBy], [200, ['second.user@tsgnational.com'], ['propertyName', 'f.sf', 'f.rate'], 'open', 'dev.user@tsgnational.com'], 'a share is saved: who to, which columns (in the tool\'s order), by whom');
    eq((await api('GET', '/api/projects')).data.projects[0].share.state, 'open', 'the project list says it is shared');
    eq((await api('PATCH', `${base}/shares/${sid}`, { email: 'sent' })).data.line.email, 'sent', 'how the email went is recorded on its line of the history');
    eq((await api('PATCH', `${base}/shares/report`, { email: 'sent' })).data.line, undefined, 'the report itself has no email to note');

    // The Team View, as the broker.
    const B = { token: TEAMMATE };
    let view = (await api('GET', `${base}/shares/${sid}`, null, B)).data;
    eq(view.columns.map(c => c.label), ['Property Name', 'SF Available', 'Rate ($/SF/Yr)'], 'the Team View has the chosen columns');
    // The space is "Space / Square Footage" where it is read and edited; the team keeps the name it knows.
    const sfName = ((await api('GET', '/api/config', null, { token: null })).data.fields.find(f => f.key === 'sf') || {}).label;
    eq([sfName, forForm.columns.find(c => c.key === 'f.sf').label, view.columns.find(c => c.key === 'f.sf').label], ['Space / Square Footage', 'SF Available', 'SF Available'],
      'the space is named Space / Square Footage on cards and reports, and stays SF Available in the Team View and its column list');
    eq(view.properties.map(p => [p.address, p.place, p.cells]), [
      ['4100 Meridian Pkwy', 'Plano, TX 75024', { propertyName: 'Meridian Park Three', 'f.sf': '8,450 SF', 'f.rate': '$34.50/SF NNN' }],
      ['220 Lakeshore Blvd', 'Plano, TX 75024', { 'f.sf': '12,000 SF' }],
      ['915 Alder St', 'Plano', {}]], 'each property shows only those columns');
    ok(!JSON.stringify(view.properties).includes('jane@cw.example'), 'a column that was not chosen is not sent to the Team View');
    eq([view.sharedBy.name, view.sharedBy.title, view.sharedBy.phone, view.share.message], ['Dev User', 'Market Research Analyst', '(214) 555-0100', 'Please pick your top three.'], 'it says who shared it, with their signature details and message');
    eq(view.choices.map(c => [c.title, c.labels.length, c.onBoard]), [['Affirmatives', 11, false], ['Team Choice', 4, false], ['Elimination Reason', 9, false]], 'without a board the choices are the template board\'s labels');
    eq(view.choices[0].labels.slice(-1), [{ label: 'Pending', color: '#c4c4c4' }], 'Pending is one of the Affirmatives');
    eq(view.board.state, 'none', 'no board is linked');

    // Choosing: saved on the record, with who and when.
    let sel = await api('PATCH', `${base}/shares/${sid}/properties/${mer}`, { brokerChoice: 'Yes', affirmatives: '*Affirmative', comment: 'Best fit. Tour first.' }, B);
    eq([sel.status, sel.data.broker.brokerChoice, sel.data.broker.affirmatives, sel.data.broker.comment, sel.data.broker.by, sel.data.monday.state], [200, 'Yes', '*Affirmative', 'Best fit. Tour first.', 'second.user@tsgnational.com', 'none'], 'a broker\'s choices are saved');
    const pend = await api('PATCH', `${base}/shares/${sid}/properties/${mer}`, { affirmatives: 'Pending' }, B);
    eq([pend.status, pend.data.broker.affirmatives], [200, 'Pending'], 'Pending is saved as the Affirmatives choice');
    await api('PATCH', `${base}/shares/${sid}/properties/${mer}`, { affirmatives: '*Affirmative' }, B);
    const bad = await api('PATCH', `${base}/shares/${sid}/properties/${mer}`, { brokerChoice: 'Definitely' }, B);
    ok(bad.status === 400 && /not one of the choices for Team Choice/.test(bad.data.error), 'a label that is not one of the choices is refused', bad);
    ok((await api('PATCH', `${base}/shares/${sid}/properties/${mer}`, {}, B)).status === 400, 'an empty change is refused');
    ok((await api('PATCH', `${base}/shares/${sid}/properties/zzzzzzzz`, { brokerChoice: 'No' }, B)).status === 404, 'a property that is not there is a 404');
    await api('PATCH', `${base}/shares/${sid}/properties/${lake}`, { brokerChoice: 'No', eliminationReason: 'Market Mismatch' }, B);
    sel = await api('PATCH', `${base}/shares/${sid}/properties/${lake}`, { eliminationReason: '' }, B);
    eq([sel.data.broker.brokerChoice, sel.data.broker.eliminationReason], ['No', undefined], 'a choice can be cleared without touching the others');
    const rec = (await api('GET', base + '/properties')).data.properties;
    eq([rec[0].broker.brokerChoice, rec[0].broker.comment, rec[2].broker], ['Yes', 'Best fit. Tour first.', {}], 'the property record carries the choices, for the whole team');

    // Sending the list again keeps them.
    await api('PUT', base + '/properties', { properties: [{ row: { address: '4100 Meridian Pkwy', zip: '75024' }, source: { kind: 'layout' } }] });
    const again = (await api('GET', base + '/properties')).data.properties;
    eq([again.length, again.find(x => x.pid === mer).broker.brokerChoice, again.find(x => x.pid === lake).broker.brokerChoice], [2, 'Yes', 'No'], 'a re-send keeps a broker\'s choices, and the properties that carry them');
    await api('PUT', base + '/properties', { properties: [
      { pid: mer, row: { address: '4100 Meridian Pkwy', propertyName: 'Meridian Park Three', city: 'Plano', state: 'TX', zip: '75024' }, data: { sf: '8,450 SF', rate: '$34.50/SF NNN', flyer: 'https://northfield.example/meridian-4100' }, source: { kind: 'layout' } },
      { pid: lake, row: { address: '220 Lakeshore Blvd', city: 'Plano', state: 'TX', zip: '75024' }, data: { sf: '12,000 SF' }, source: { kind: 'layout' } },
      { row: { address: '915 Alder St', city: 'Plano' }, source: { kind: 'layout' } }] });
    alder = (await api('GET', base + '/properties')).data.properties[2].pid;     // it had no choices, so the shorter list took it away

    // Finished Making Selections.
    const fin = await api('PATCH', `${base}/shares/${sid}`, { state: 'finished', note: 'Two to tour.' }, B);
    eq([fin.data.share.state, fin.data.share.finishedBy, fin.data.share.finishNote, fin.data.summary], ['finished', 'second.user@tsgnational.com', 'Two to tour.', { properties: 3, brokerChoice: { Yes: 1, No: 1 }, comments: 1 }], 'finishing records who, the note, and a count of the choices');
    const list = (await api('GET', '/api/projects')).data.projects[0].share;
    eq([list.state, list.by], ['finished', 'Second User'], 'the project list says the broker has finished, and who');
    const locked = await api('PATCH', `${base}/shares/${sid}/properties/${mer}`, { brokerChoice: 'No' }, B);
    ok(locked.status === 409 && /Reopen/.test(locked.data.error), 'finished selections cannot be changed until reopened', locked);
    eq((await api('PATCH', `${base}/shares/${sid}`, { state: 'open' }, B)).data.share.state, 'open', 'they can be reopened');
    await api('PATCH', `${base}/shares/${sid}`, { state: 'finished' }, B);

    // The Excel report.
    const res = await fetch(`${BASE}${base}/shares/${sid}/report`, { headers: { 'X-TSG-Auth': TEAMMATE } });
    const bytes = Buffer.from(await res.arrayBuffer());
    ok(res.status === 200 && /spreadsheetml/.test(res.headers.get('content-type')) && /Plano Office - Team selections\.xlsx/.test(res.headers.get('content-disposition')), 'the report downloads as an .xlsx named for the project', res.headers.get('content-disposition'));
    const wb = XLSX.read(bytes, { type: 'buffer' });
    const grid = XLSX.utils.sheet_to_json(wb.Sheets['Team selections'], { header: 1, defval: '' });
    eq(grid[0][0], 'Plano Office', 'the report is headed with the project');
    ok(/3 properties/.test(grid[1][0]) && /1 Yes, 1 No/.test(grid[1][0]) && /Shared by Dev User/.test(grid[2][0]) && /Selections submitted: Second User/.test(grid[3][0]), 'under it: the counts, who shared it, who finished', grid.slice(1, 4));
    eq(grid[5], ['Property Address', 'Affirmatives', 'Team Choice', 'Elimination Reason', 'Team Comments', 'Property Name', 'SF Available', 'Rate ($/SF/Yr)'], 'its columns: the address, the choices and the Team Comments, then the shared columns');
    eq(grid[6], ['4100 Meridian Pkwy', '*Affirmative', 'Yes', '', 'Best fit. Tour first.', 'Meridian Park Three', '8,450 SF', '$34.50/SF NNN'], 'a row of the report');
    eq(grid.length, 9, 'one row per property');
    const xml = name => require('zlib').inflateRawSync(bytes.subarray(bytes.indexOf(name) + name.length, bytes.length)).toString('utf8');
    ok(bytes.includes(Buffer.from('xl/media/image1.png')) && bytes.includes(Buffer.from('xl/drawings/drawing1.xml')), 'the report carries the logo');
    ok(/state="frozen"/.test(xml('xl/worksheets/sheet1.xml')) && /<autoFilter ref="A6:H9"\/>/.test(xml('xl/worksheets/sheet1.xml')) && /orientation="landscape"/.test(xml('xl/worksheets/sheet1.xml')), 'the header is frozen and filtered, and it prints landscape');
    ok(/FF00C875/.test(xml('xl/styles.xml')) && /FFDF2F4A/.test(xml('xl/styles.xml')), 'the choices are coloured as on the board');

    // "Include all", with a Monday.com board: the board's labels, its values, and the write-back.
    await mondayNow('?on=1&items=' + encodeURIComponent('4100 Meridian Pkwy|220 Lakeshore Blvd'));
    await mondayNow('?set=' + encodeURIComponent('220 Lakeshore Blvd:elim:Pending'));
    const all = await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], message: '', columns: 'all', boardId: '77', boardName: 'Outreach board' });
    const sid2 = all.data.share.id;
    // One link per report: sharing it again gives no second view. Both shares, and the report's own
    // link, open the same one, as it was shared last; that the team had finished is not undone.
    eq([all.data.report.id, all.data.report.state, all.data.report.columns, all.data.report.boardId], ['report', 'finished', 'all', '77'], 'sharing a report again changes its one view and leaves the finished mark alone');
    const three = await Promise.all([sid, sid2, 'report'].map(async x => (await api('GET', `${base}/shares/${x}`, null, B)).data));
    eq(three.map(v => [v.share.id, v.columns.length, v.share.to]), [['report', 7, ['second.user@tsgnational.com']], ['report', 7, ['second.user@tsgnational.com']], ['report', 7, ['second.user@tsgnational.com']]],
      'an earlier link, a later one and the report\'s own link all open the same view');
    eq((await api('GET', base + '/shares')).data.shares.map(x => [x.id, x.method, x.to, x.createdByName, x.email, x.boardName]),
      [[sid2, 'email', ['second.user@tsgnational.com'], 'Dev User', '', 'Outreach board'], [sid, 'email', ['second.user@tsgnational.com'], 'Dev User', 'sent', '']],
      'the history lists each time it was shared: who to, by whom, how, newest first');
    await api('PATCH', `${base}/shares/report`, { state: 'open' }, B);
    view = (await api('GET', `${base}/shares/${sid2}`, null, B)).data;
    eq(view.columns.map(c => c.key), ['propertyName', 'f.sf', 'f.rate', 'f.flyer', 'city', 'state', 'zip'], '"include all" shows every column that holds something, the city, state and zip last');
    eq([view.board.state, view.board.url], ['ok', 'https://tsg.monday.example/boards/77'], 'the board is linked');
    eq(view.choices.map(c => [c.title, c.onBoard, c.labels.map(l => l.label)]), [
      ['Affirmatives', true, ['*Affirmative', 'Possible Affirmative', '* Non-Affirmative']],
      ['Team Choice', true, ['Yes', 'Maybe', 'No', 'Pending']],
      ['Elimination Reason', true, ['Landlord Constraints', 'Pending', 'Too Small']]], 'the choices are the board\'s own labels, in its order: Team Choice is the board\'s Broker Choice column');
    eq(view.choices[1].labels[0].color, '#00c875', 'with the board\'s colours');
    eq(view.properties.map(p => p.broker.eliminationReason), [undefined, 'Pending', undefined], 'where no broker has chosen yet, the board\'s value is shown');

    sel = await api('PATCH', `${base}/shares/${sid2}/properties/${mer}`, { brokerChoice: 'Maybe', eliminationReason: 'Too Small', comment: 'Changed my mind.' }, B);
    eq(sel.data.monday, { state: 'updated' }, 'a choice is written to the board');
    let board = await mondayNow();
    eq([board.items[0].values, board.log.length], [{ choice: 'Maybe', elim: 'Too Small' }, 1], 'the item of that address gets the labels, in the columns of those names');
    sel = await api('PATCH', `${base}/shares/${sid2}/properties/${mer}`, { comment: 'Only the comment.' }, B);
    eq([sel.data.monday.state, (await mondayNow()).log.length], ['unchanged', 1], 'a comment alone does not touch the board');
    sel = await api('PATCH', `${base}/shares/${sid2}/properties/${mer}`, { eliminationReason: '' }, B);
    eq((await mondayNow()).items[0].values, { choice: 'Maybe' }, 'clearing a choice clears it on the board');
    const off = await api('PATCH', `${base}/shares/${sid2}/properties/${mer}`, { eliminationReason: 'Market Mismatch' }, B);
    ok(off.status === 400, 'a label the board does not have is refused', off);
    sel = await api('PATCH', `${base}/shares/${sid2}/properties/${alder}`, { brokerChoice: 'No' }, B);
    eq([sel.data.monday.state, sel.data.broker.brokerChoice], ['no-item', 'No'], 'a property the board has no item for is still saved here, and said so');
    await mondayNow('?fail=1');
    sel = await api('PATCH', `${base}/shares/${sid2}/properties/${lake}`, { brokerChoice: 'Yes' }, B);
    ok(sel.data.monday.state === 'failed' && /unauthorized/i.test(sel.data.monday.detail) && sel.data.broker.brokerChoice === 'Yes', 'when the board refuses, the choice is still saved here and the reason is given', sel.data);

    // A board without a Broker Choice column.
    await mondayNow('?on=1&noChoice=1&items=' + encodeURIComponent('4100 Meridian Pkwy'));
    sel = await api('PATCH', `${base}/shares/${sid2}/properties/${mer}`, { brokerChoice: 'Yes', affirmatives: 'Possible Affirmative' }, B);
    eq([sel.data.monday.state, /Broker Choice/.test(sel.data.monday.detail), (await mondayNow()).items[0].values], ['partly', true, { aff: 'Possible Affirmative' }], 'a column the board does not have is skipped, and said so');

    // Monday not set up, or the board gone: the Team View still works.
    await fetch(BASE + '/mock/reset');
  }
  // How the Team View reads: the property's comments beside the broker's, the contact and the
  // place at the end; Affirmatives as the reply left them; and a draft for a review done in parts.
  {
    const B = { token: TEAMMATE };
    const pr = (await api('POST', '/api/projects', { name: 'Winter Park', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [
      { row: { address: '1871 Aloma Ave', propertyName: 'Aloma Plaza', leasingCompany: 'C&W', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Winter Park', state: 'FL', zip: '32789' },
        data: { sf: '6,167 SF', rate: '$45.00 + NNN', expenses: '$10.00', notes: 'Space is delivered as a gray shell.' }, source: { kind: 'layout' } },
      { row: { address: '609 Virginia Dr', city: 'Orlando', state: 'FL' }, data: { rate: '$32.00 + NNN' }, source: { kind: 'layout' } },
      { row: { address: '2200 Lee Rd', city: 'Winter Park' }, source: { kind: 'layout' } },
      { row: { address: '401 N Mills Ave' }, source: { kind: 'layout' } },
    ] });
    const [aloma, virginia, lee] = (await api('GET', base + '/properties')).data.properties.map(x => x.pid);
    // what reading the replies left on each property
    await api('PATCH', `${base}/properties/${aloma}`, { status: 'affirmative' });
    await api('PATCH', `${base}/properties/${virginia}`, { status: 'possible' });
    await api('PATCH', `${base}/properties/${lee}`, { status: 'non-affirmative' });
    const sid = (await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], columns: 'all' })).data.share.id;
    let view = (await api('GET', `${base}/shares/${sid}`, null, B)).data;
    eq(view.columns.map(c => c.key), ['f.notes', 'propertyName', 'f.sf', 'f.rate', 'f.expenses', 'leasingCompany', 'firstName', 'lastName', 'email', 'city', 'state', 'zip'],
      'the Team View reads: the property\'s comments, what was collected, then the contact, and the city, state and zip at the end');
    eq([view.columns[0].label, view.properties[0].cells['f.notes']], ['Property Comments', 'Space is delivered as a gray shell.'], 'the property\'s own comments are titled Property Comments');
    eq(view.properties.map(p => [p.broker.affirmatives, p.broker.suggested]), [['*Affirmative', ['affirmatives']], ['Possible Affirmative', ['affirmatives']], ['* Non-Affirmative', ['affirmatives']], [undefined, undefined]],
      'Affirmatives shows what the reply said about each property, marked as coming from the reply; a property with no reply is blank');
    eq((await api('GET', base + '/properties')).data.properties.map(x => x.broker), [{}, {}, {}, {}], 'and that is shown, not written down as a broker\'s choice');
    const mills = (await api('GET', base + '/properties')).data.properties[3].pid;
    await api('PATCH', `${base}/properties/${mills}`, { status: 'pending' });
    eq((await api('GET', `${base}/shares/${sid}`, null, B)).data.properties.map(p => [p.broker.affirmatives, p.broker.suggested])[3], ['Pending', ['affirmatives']], 'a property marked Pending on a reply shows Pending under Affirmatives');
    await api('PATCH', `${base}/properties/${mills}`, { status: '' });
    let sel = await api('PATCH', `${base}/shares/${sid}/properties/${aloma}`, { brokerChoice: 'Yes' }, B);
    eq([sel.data.broker.brokerChoice, sel.data.broker.affirmatives, sel.data.broker.suggested], ['Yes', '*Affirmative', ['affirmatives']], 'another choice leaves the Affirmatives from the reply in place');
    sel = await api('PATCH', `${base}/shares/${sid}/properties/${virginia}`, { affirmatives: '*Affirmative' }, B);
    eq([sel.data.broker.affirmatives, sel.data.broker.suggested, (await api('GET', base + '/properties')).data.properties[1].broker.affirmatives], ['*Affirmative', undefined, '*Affirmative'], 'a broker who changes Affirmatives makes it their own');

    // Save Draft: the choices are already saved; the share says who stopped part-way, and when.
    ok((await api('PATCH', `${base}/shares/${sid}`, { draft: true }, { token: null })).status === 401, 'saving a draft needs the sign-in');
    const draft = await api('PATCH', `${base}/shares/${sid}`, { draft: true }, B);
    eq([draft.status, draft.data.share.state, draft.data.share.draftBy, draft.data.share.draftByName, /^\d{4}-\d\d-\d\dT/.test(draft.data.share.draftAt)], [200, 'open', 'second.user@tsgnational.com', 'Second User', true], 'a draft is recorded on the share, which stays open');
    let listed = (await api('GET', '/api/projects')).data.projects.find(x => x.id === pr).share;
    eq([listed.state, listed.draftBy, !!listed.draftAt], ['open', 'Second User', true], 'the project list says a draft was saved, and by whom');
    const res = await fetch(`${BASE}${base}/shares/${sid}/report`, { headers: { 'X-TSG-Auth': TEAMMATE } });
    const grid = XLSX.utils.sheet_to_json(XLSX.read(Buffer.from(await res.arrayBuffer()), { type: 'buffer' }).Sheets['Team selections'], { header: 1, defval: '' });
    ok(/Selections in progress: draft saved by Second User, /.test(grid[3][0]), 'the report says the selections are a draft', grid[3]);
    eq(grid[5], ['Property Address', 'Affirmatives', 'Team Choice', 'Elimination Reason', 'Team Comments', 'Property Comments', 'Property Name', 'SF Available', 'Rate ($/SF/Yr)', 'NNN Est. ($/SF/Yr)', 'Leasing Company', 'First Name', 'Last Name', 'Contact Email', 'City', 'State', 'Zip'],
      'the report\'s columns follow the Team View: both comment columns, what was collected, the contact, then city, state and zip');
    eq([grid[6].slice(0, 6), grid[8][1]], [['1871 Aloma Ave', '*Affirmative', 'Yes', '', '', 'Space is delivered as a gray shell.'], '* Non-Affirmative'], 'and its Affirmatives column carries what the replies said');
    await api('PATCH', `${base}/shares/${sid}`, { state: 'finished' }, B);
    const late = await api('PATCH', `${base}/shares/${sid}`, { draft: true }, B);
    listed = (await api('GET', '/api/projects')).data.projects.find(x => x.id === pr).share;
    eq([late.data.share.state, late.data.share.draftAt === draft.data.share.draftAt, listed.state, listed.draftAt], ['finished', true, 'finished', ''], 'finished selections are not turned back into a draft');
    await fetch(BASE + '/mock/reset');
  }
  // One link per Project Report: the history, a Monday.com update, and shares saved before there was one link.
  {
    const B = { token: TEAMMATE };
    const mk = async name => (await api('POST', '/api/projects', { name, subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const put = entity => fetch(BASE + '/mock/row', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ table: 'OutreachShares', entity }) });
    const rowsOf = async pr => ((await (await fetch(BASE + '/mock/tables')).json()).OutreachShares || []).filter(e => e.partitionKey === pr).map(e => e.rowKey).sort();

    // A project with no Project Report: it cannot be shared, and a Monday.com update is still noted.
    const bare = await mk('No report');
    eq((await api('GET', `/api/projects/${bare}/shares`)).data.report, null, 'a project with nothing on file has no shared view');
    eq((await api('POST', `/api/projects/${bare}/shares`, { view: true })).status, 400, 'and none is made for it');
    ok((await api('POST', `/api/projects/${bare}/shares`, { method: 'monday' })).status === 400, 'a Monday.com update says which board');
    const mon = await api('POST', `/api/projects/${bare}/shares`, { method: 'monday', boardId: '77', boardName: 'Outreach board' }, B);
    eq([mon.status, mon.data.share.method, mon.data.share.to, mon.data.share.boardName, mon.data.share.createdByName, mon.data.report], [200, 'monday', [], 'Outreach board', 'Second User', null], 'a Monday.com update is a line of the history: the board, by whom');
    const bareNow = (await api('GET', `/api/projects/${bare}/shares`)).data;
    eq([bareNow.shares.map(x => x.method), (await api('GET', '/api/projects')).data.projects.find(x => x.id === bare).share], [['monday'], null], 'it is listed, and the project is not marked as shared with the team');

    // Shares saved before there was one link per report: each had a link, columns, a board and a finished state.
    const pr = await mk('Earlier shares');
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [{ row: { address: '1 Main St', city: 'Dallas' }, data: { sf: '2,000 SF', rate: '$30' }, source: { kind: 'layout' } }] });
    const old = { partitionKey: pr, subject: 's', columnsJson: 'all', boardId: '', boardName: '', emailState: 'sent', state: 'open' };
    const [first, second, looked] = ['9000000000003-aaaaaa', '9000000000002-bbbbbb', '9000000000001-cccccc'];      // oldest first: ids run newest first
    await put(Object.assign({}, old, { rowKey: first, toJson: '["second.user@tsgnational.com"]', message: 'First.', boardId: '77', boardName: 'Outreach board', createdBy: 'dev.user@tsgnational.com', createdByName: 'Dev User', createdAt: '2026-11-02T15:00:00.000Z' }));
    await put(Object.assign({}, old, { rowKey: second, toJson: '["third.user@tsgnational.com"]', message: 'Second.', columnsJson: '["f.sf"]', createdBy: 'second.user@tsgnational.com', createdByName: 'Second User', createdAt: '2026-11-09T15:00:00.000Z',
      state: 'finished', finishedBy: 'third.user@tsgnational.com', finishedByName: 'Third User', finishedAt: '2026-11-10T15:00:00.000Z', finishNote: 'Done.' }));
    await put(Object.assign({}, old, { rowKey: looked, toJson: '[]', message: '', emailState: '', createdBy: 'dev.user@tsgnational.com', createdByName: 'Dev User', createdAt: '2026-11-12T15:00:00.000Z' }));
    const viaOld = (await api('GET', `${base}/shares/${first}`, null, B)).data;
    eq([viaOld.share.id, viaOld.share.createdBy, viaOld.share.message, viaOld.share.columns, viaOld.share.state, viaOld.share.finishedByName, viaOld.share.finishNote, viaOld.share.boardId, viaOld.sharedBy.name],
      ['report', 'second.user@tsgnational.com', 'Second.', ['f.sf'], 'finished', 'Third User', 'Done.', '77', 'Second User'],
      'a link sent earlier opens the report\'s one view: as it was shared last, finished or not as that share was, with the board of the latest share that named one');
    eq(viaOld.columns.map(c => c.key), ['f.sf'], 'with the columns of the latest share');
    eq((await api('GET', `${base}/shares/${second}`, null, B)).data.share.id, 'report', 'every earlier link opens the same one');
    const hist = (await api('GET', base + '/shares')).data;
    eq(hist.shares.map(x => [x.id, x.to, x.createdByName, x.createdAt.slice(0, 10), x.method]), [[second, ['third.user@tsgnational.com'], 'Second User', '2026-11-09', 'email'], [first, ['second.user@tsgnational.com'], 'Dev User', '2026-11-02', 'email']],
      'the earlier shares are its history; a view that was only opened went to no one and is not listed');
    eq(await rowsOf(pr), [looked, second, first, 'report'].sort(), 'no earlier share is deleted: the report\'s own row is added beside them');
    // Shared again: a line more, the same link, and the finished mark stays until someone reopens it.
    const more = await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], subject: 's', message: 'Third.', columns: 'all' });
    eq([more.data.report.state, more.data.report.boardId, more.data.report.message, more.data.report.columns, (await api('GET', base + '/shares')).data.shares.length], ['finished', '77', 'Third.', 'all', 3],
      'sharing again adds a line; with no board named the report keeps its board');
    eq((await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], columns: 'all', boardId: '' })).data.report.boardId, '', 'a share that says no board takes the board off');
    eq((await api('GET', '/api/projects')).data.projects.find(x => x.id === pr).share.state, 'finished', 'the project list follows the report');
    // A report never emailed whose view someone had opened and finished keeps that.
    const solo = await mk('Only looked at');
    await api('PUT', `/api/projects/${solo}/properties`, { properties: [{ row: { address: '9 Elm St' }, source: { kind: 'layout' } }] });
    await put(Object.assign({}, old, { partitionKey: solo, rowKey: looked, toJson: '[]', emailState: '', createdBy: 'dev.user@tsgnational.com', createdAt: '2026-11-12T15:00:00.000Z', draftBy: 'dev.user@tsgnational.com', draftByName: 'Dev User', draftAt: '2026-11-13T15:00:00.000Z' }));
    const soloView = (await api('GET', `/api/projects/${solo}/shares/${looked}`)).data.share;
    eq([soloView.id, soloView.createdBy, soloView.to, soloView.draftByName, (await api('GET', `/api/projects/${solo}/shares`)).data.shares], ['report', '', [], 'Dev User', []], 'a view that was only opened becomes the report\'s, with its draft mark, and no history');
    await fetch(BASE + '/mock/reset');
  }
  {
    const pr = (await api('POST', '/api/projects', { name: 'Gone', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [{ row: { address: '1 Main St' }, source: { kind: 'layout' } }] });
    const pid = (await api('GET', base + '/properties')).data.properties[0].pid;
    const sid = (await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], columns: 'all', boardId: '77' })).data.share.id;
    let view = (await api('GET', `${base}/shares/${sid}`)).data;
    eq([view.board.state, view.choices[1].labels.length], ['not-set-up', 4], 'where Monday is not set up the Team View uses the template labels');
    const sel = await api('PATCH', `${base}/shares/${sid}/properties/${pid}`, { brokerChoice: 'Yes' });
    eq([sel.data.broker.brokerChoice, sel.data.monday.state], ['Yes', 'not-set-up'], 'and a choice is saved here');
    await fetch(`${BASE}/mock/monday?on=1`);
    const sid3 = (await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], columns: 'all', boardId: '123' })).data.share.id;
    view = (await api('GET', `${base}/shares/${sid3}`)).data;
    ok(view.board.state === 'unreachable' && view.properties.length === 1, 'a board that cannot be read does not stop the Team View', view.board);
    eq((await api('GET', base + '/shares')).data.shares.map(x => x.id), [sid3, sid], 'a project lists its shares, newest first');
    ok((await api('GET', `/api/projects/9999999999999-abcdef/shares/${sid}`)).status === 404 && (await api('GET', `${base}/shares/not-a-share`)).status === 404, 'a share is found only under its own project, and a link that is not one is a 404');
    eq((await api('GET', `${base}/shares/9999999999999-abcdef`)).data.share.id, 'report', 'a link whose share is not on file still opens the report');
    await api('DELETE', base);
    const t = await (await fetch(BASE + '/mock/tables')).json();
    eq((t.OutreachShares || []).filter(e => e.partitionKey === pr).length, 0, 'deleting a project removes its shares');
    await fetch(BASE + '/mock/reset');
  }

  // The Market Survey tool reads these records straight from storage (README, "Hand-off to the Market Survey tool").
  // These checks hold the stored layout still: a name changed here breaks the pull there.
  console.log('reply emails kept for the Team View');
  {
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Emails', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const other = (await api('POST', '/api/projects', { name: 'Other', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: ['5700 Granite Pkwy', '1 Main St', '900 Oak Ave'].map(address => ({ row: { address }, source: { kind: 'layout' } })) });
    await api('PUT', `/api/projects/${other}/properties`, { properties: [{ row: { address: '2 Elm St' }, source: { kind: 'layout' } }] });
    const [g, m, o] = (await api('GET', base + '/properties')).data.properties.map(p => p.pid);
    const foreign = (await api('GET', `/api/projects/${other}/properties`)).data.properties[0].pid;

    for (const [url, method] of [[base + '/emails', 'GET'], [base + '/emails', 'PUT'], [`${base}/emails/${g}`, 'GET']]) {
      const r = await api(method, url, method === 'GET' ? null : { emails: [] }, { token: null });
      ok(r.status === 401 && r.data.code === 'signin', `${method} ${url.replace(pr, '{id}').replace(g, '{pid}')} needs sign-in`, r);
    }
    eq((await api('GET', base + '/emails')).data, { ok: true, emails: [] }, 'a project starts with no reply emails kept');
    const none = await api('GET', `${base}/emails/${g}`);
    ok(none.status === 404 && /No email is kept for this property/.test(none.data.error), 'a property with none says so', none);

    const text = 'Hello,\r\n\r\nYes: 4,200 SF at $31.00 NNN.\u0007\r\n\r\n\r\n\r\n\r\nLee\r\n\r\nOn Dec 1 you wrote:\r\n> Is there availability?';
    const mail = { fromName: ' Lee Landlord ', fromEmail: 'Lee@CW.example', subject: 'RE: 5700 Granite Pkwy, 1 Main St', receivedAt: '2026-12-05T09:00:00-06:00', text };
    let r = await api('PUT', base + '/emails', { emails: [Object.assign({ pid: g }, mail), Object.assign({ pid: m }, mail), { pid: o, fromEmail: 'x@y.example', text: '   ' }] });
    eq([r.status, r.data], [200, { ok: true, kept: 2 }], 'the emails sent are kept, one per property; an email with no text is not');
    const heads = (await api('GET', base + '/emails', null, { token: TEAMMATE })).data.emails;
    eq(heads.map(h => [h.pid, h.fromName, h.fromEmail, h.subject, h.receivedAt, h.keptByName, 'text' in h]).sort(),
      [[g, 'Lee Landlord', 'lee@cw.example', 'RE: 5700 Granite Pkwy, 1 Main St', '2026-12-05T15:00:00.000Z', 'Dev User', false], [m, 'Lee Landlord', 'lee@cw.example', 'RE: 5700 Granite Pkwy, 1 Main St', '2026-12-05T15:00:00.000Z', 'Dev User', false]].sort(),
      'the list says which properties have an email, who wrote it and when, without the text; any signed-in colleague can read it');
    const one = (await api('GET', `${base}/emails/${g}`, null, { token: TEAMMATE })).data.email;
    eq([one.text, one.cut, /^\d{4}-\d\d-\d\dT/.test(one.keptAt)], ['Hello,\n\nYes: 4,200 SF at $31.00 NNN.\n\n\nLee\n\nOn Dec 1 you wrote:\n> Is there availability?', false, true],
      'one email comes back with its text: line breaks kept, control characters and long gaps removed');

    r = await api('PUT', base + '/emails', { emails: [Object.assign({ pid: foreign }, mail)] });
    ok(r.status === 400 && /a property this project does not have/.test(r.data.error), 'an email for a property of another project is refused', r);
    r = await api('PUT', base + '/emails', { emails: [] });
    ok(r.status === 400, 'an empty list is refused', r);
    r = await api('PUT', base + '/emails', { emails: Array.from({ length: 41 }, () => Object.assign({ pid: g }, mail)) });
    ok(r.status === 400 && /At most 40/.test(r.data.error), 'more than 40 in one call is refused', r);
    eq((await api('GET', `${base}/emails/${g}`)).data.email.text.slice(0, 6), 'Hello,', 'a refused call changes nothing');

    // Sharing again replaces the copy; a long email is cut and says so.
    r = await api('PUT', base + '/emails', { emails: [{ pid: g, fromName: 'Lee Landlord', fromEmail: 'not an address', subject: 'RE: later', receivedAt: 'yesterday', text: 'x'.repeat(20000) }] }, { token: TEAMMATE });
    const later = (await api('GET', `${base}/emails/${g}`)).data.email;
    eq([r.data.kept, later.text.length, later.cut, later.subject, later.fromEmail, later.receivedAt, later.keptByName], [1, 16000, true, 'RE: later', '', '', 'Second User'],
      'a later email takes the place of the first; one longer than 16,000 characters is cut and marked; an address or date that is not one is left empty');

    // The Team View says which properties have one; the text is asked for when it is opened.
    const sid = (await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], message: 'hi', columns: 'all' })).data.share.id;
    const view = (await api('GET', `${base}/shares/${sid}`, null, { token: TEAMMATE })).data;
    eq(view.properties.map(p => [p.address, p.email ? [p.email.fromName, p.email.subject, 'text' in p.email] : null]),
      [['5700 Granite Pkwy', ['Lee Landlord', 'RE: later', false]], ['1 Main St', ['Lee Landlord', 'RE: 5700 Granite Pkwy, 1 Main St', false]], ['900 Oak Ave', null]],
      'the Team View marks the properties that have a reply email, and carries no email text');

    // Storage: one row per property in OutreachReplyEmails, gone with the project.
    let stored = (await (await fetch(BASE + '/mock/tables')).json()).OutreachReplyEmails;
    eq(stored.map(e => [e.partitionKey, e.rowKey]).sort(), [[pr, g], [pr, m]].sort(), 'an email is one row of OutreachReplyEmails: the project id, the property id');
    await api('DELETE', '/api/projects/' + pr);
    stored = (await (await fetch(BASE + '/mock/tables')).json()).OutreachReplyEmails;
    eq(stored, [], 'deleting the project removes its reply emails');
  }

  console.log('a large flyer: kept with its property up to 20 MB, to the board up to about 13 MB');
  {
    await fetch(BASE + '/mock/reset');
    const mondayNow = async (q = '') => (await fetch(`${BASE}/mock/monday${q}`)).json();
    await mondayNow('?on=1&items=' + encodeURIComponent('9 Elm Street|500 Oak Ave'));
    // A flyer of 11.6 MB, the size of one a broker sent: over the old 10 MB line.
    const pdfOf = bytes => Buffer.concat([Buffer.from('%PDF-1.4\n'), Buffer.alloc(bytes - 9, 0x20)]);
    const flyer = pdfOf(12203738), larger = pdfOf(15 * 1024 * 1024);
    const pr = (await api('POST', '/api/projects', { name: 'Large', subjects: ['s'], drafts: [{ email: 'bo@brokerage.example', name: 'Bo', subject: '9 Elm Street' }] })).data.id;
    await api('PUT', `/api/projects/${pr}/properties`, { properties: [{ row: { address: '9 Elm Street' }, source: { kind: 'layout' } }] });
    const pid = (await api('GET', `/api/projects/${pr}/properties`)).data.properties[0].pid;
    const up = (buf, name) => api('POST', `/api/projects/${pr}/properties/${pid}/files?from=bo@brokerage.example`, buf, { headers: { 'x-file-name': encodeURIComponent(name) } });
    let r = await up(flyer, 'Leasing Flyer.pdf');
    eq([r.status, r.data.file && r.data.file.size, r.data.file && r.data.file.src], [200, 12203738, 'reply'], 'a flyer of 11.6 MB is kept with its property', r.data && r.data.error);
    const got = await fetch(`${BASE}/api/projects/${pr}/properties/${pid}/files/${r.data.file.id}`, { headers: { 'X-TSG-Auth': await tok() } });
    eq([got.status, (await got.arrayBuffer()).byteLength], [200, 12203738], 'and comes back whole');
    r = await up(pdfOf(20 * 1024 * 1024), 'At the limit.pdf');
    eq([r.status, r.data.file && r.data.file.size], [200, 20 * 1024 * 1024], 'a file of exactly 20 MB is kept');
    r = await up(pdfOf(20 * 1024 * 1024 + 1), 'Over.pdf');
    ok(r.status === 413 && /20 MB limit/.test(r.data.error), 'one byte more is refused, and the answer names the limit', r);

    // The board: the same flyer goes to the File column; one over what a reply can send is left out and named.
    const reply = (over = {}) => Object.assign({ fromEmail: 'bo@brokerage.example', fromName: 'Bo Diaz', receivedAt: '2026-12-02T15:00:00Z', subject: 'RE: 9 Elm Street', note: '', bodyText: 'Flyer attached.', addresses: ['9 Elm Street'], fields: { '9 elm street': { squareFootage: '', flyerLink: '' } } }, over);
    const send = replies => api('POST', '/api/respond', { target: { type: 'existing', boardId: '77' }, replies });
    r = await send([reply({ attachments: [{ name: 'Leasing Flyer.pdf', contentBytes: flyer.toString('base64') }] })]);
    let elm = (await mondayNow()).items.find(x => x.name === '9 Elm Street');
    eq([r.status, r.data.failed, elm.files.map(x => [x.name, x.size])], [200, [], [['Leasing Flyer.pdf', 12203738]]], 'the 11.6 MB flyer goes to the item\'s File column, whole', r.data);
    r = await send([reply({ receivedAt: '2026-12-03T15:00:00Z', addresses: ['500 Oak Ave'], fields: {}, subject: 'RE: 500 Oak Ave', attachments: [{ name: 'Brochure.pdf', contentBytes: larger.toString('base64') }], skippedAttachments: ['Brochure.pdf'] })]);
    const oak = (await mondayNow()).items.find(x => x.name === '500 Oak Ave');
    eq([r.status, (oak.files || []).length, /Attachments: Brochure\.pdf/.test(oak.updates[0]), /\*File Attached\*/.test(oak.values.notes)], [200, 0, true, true],
      'a 15 MB file is more than a reply sends the board: it is not uploaded, and the item still says a file came with the reply and names it', r.data);
  }

  console.log('reading a thread: a forwarded answer, two people answering, and the inquiry left out');
  {
    await fetch(BASE + '/mock/reset');
    const { threadOf, sidesOf, threadLines, answerOf, cleanReply, replyPrompt } = require('../api/src/shared/replymap');
    const pr = (await api('POST', '/api/projects', { name: 'Threads', subjects: ['467 West Ave'], drafts: [{ email: 'penny@saugatuck.example', name: 'Penny', subject: '467 West Ave' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [{ row: { address: '467 West Ave', firstName: 'Penny', lastName: 'Wick', email: 'penny@saugatuck.example', city: 'Norwalk', state: 'CT', zip: '06850' }, source: { kind: 'layout', file: 'r.pdf' } }] });
    const pid = (await api('GET', base + '/properties')).data.properties[0].pid;
    const read = reply => api('POST', base + '/replies/read', { reply: Object.assign({ receivedAt: '2026-12-09T16:39:00Z', subject: 'RE: 467 West Ave', addresses: ['467 West Ave'] }, reply) });
    const val = (e, k) => ((e.values.find(v => v.key === k) || {}).value);
    const inquiry = ['From: Sophie Berg <sophieb@tsgnational.com>', 'Sent: Monday, October 5, 2026 5:19 PM', 'To: Penny Wick <penny@saugatuck.example>', 'Subject: 467 West Ave', '',
      'Hi Penny,', 'Our client needs 8,000 SF at $20.00/SF NNN for a 10-12 year term.', 'We are interested in the following:', '-467 West Ave'];
    const answer = ['From: Penny Wick <penny@saugatuck.example>', 'Sent: Friday, October 23, 2026 10:16 AM', 'To: Sophie Berg <sophieb@tsgnational.com>', 'Subject: RE: 467 West Ave', '',
      'Hi Sophie,', 'We have 6,200 SF available at $38.00/SF NNN. The landlord prefers a salon user.', 'Thank you,', 'Penny'];

    // 1. A colleague forwards the landlord's answer and types nothing above it.
    const forward = { fromEmail: 'sophieb@tsgnational.com', fromName: 'Sophie Berg', subject: 'LL Responses- 467 West Ave',
      bodyText: ['Thank you,', '', 'Sophie Berg', 'Associate', '', '________________________________'].concat(answer, [''], inquiry).join('\n') };
    let r = await read(forward);
    let e = r.data.entries[0];
    eq([r.status, r.data.entries.length, e.pid, e.status, val(e, 'sf'), val(e, 'rate'), /prefers a salon user/.test(val(e, 'notes') || '')], [200, 1, pid, 'affirmative', '6,200 SF', '$38.00 + NNN', true],
      'a forwarded answer is read from the message that gives it, under the colleague\'s forward', r.data);
    ok(!JSON.stringify(e.values).includes('8,000') && !JSON.stringify(e.values).includes('$20.00') && val(e, 'term') === undefined, 'what the inquiry asked for (a size, a rate, a term) is not taken as the property\'s', e.values);
    ok(e.values.filter(v => v.key !== 'notes').every(v => v.verified), 'each value is found in the words it was taken from', e.values);

    // 2. Two people answer: the landlord on top gives the rate now, the broker under it gave the size and the allowance.
    const two = { fromEmail: 'lee@owner.example', fromName: 'Lee Owner',
      bodyText: ['Sophie, the rate is now $41.00/SF NNN.', 'Lee', '', 'From: Penny Wick <penny@saugatuck.example>', 'Sent: Friday, October 23, 2026 10:16 AM', 'To: Lee Owner <lee@owner.example>', 'Cc: Sophie Berg <sophieb@tsgnational.com>', 'Subject: FW: 467 West Ave', '',
        'Lee, see below. We have 6,200 SF available at $38.00/SF NNN with TI of $40.00-$50.00/SF.', ''].concat(inquiry).join('\n') };
    r = await read(two);
    e = r.data.entries[0];
    eq([e.status, val(e, 'rate'), val(e, 'sf'), val(e, 'ti')], ['affirmative', '$41.00 + NNN', '6,200 SF', '$40.00-$50.00'],
      'one gives part and the other the rest: both are read, and where they disagree the newer message stands', e.values);

    // 3. The asking side's own note on top of a forward counts: it passes on what was answered.
    r = await read({ fromEmail: 'sophieb@tsgnational.com', fromName: 'Sophie Berg', bodyText: ['Penny called: 467 West Ave: 4,200 SF available 2027-03-01.', ''].concat(inquiry).join('\n') });
    eq([val(r.data.entries[0], 'sf'), val(r.data.entries[0], 'availdate')], ['4,200 SF', '2027-03-01'], 'what a colleague typed above a forward is read; the inquiry under it is not', r.data.entries);

    // 4. Who wrote what, however the mail program marks it.
    const asking = { domains: ['tsgnational.com'], names: ['Dev User'] };
    const sides = reply => threadOf(reply, asking).map(m => [m.from.name, m.from.email, m.side]);
    eq(sides(forward), [['Sophie Berg', 'sophieb@tsgnational.com', 'asking'], ['Penny Wick', 'penny@saugatuck.example', 'answering'], ['Sophie Berg', 'sophieb@tsgnational.com', 'asking']],
      'a message is placed by the address in its "From:" line: the domain people sign in from is the asking side');
    eq(sides({ fromEmail: 'penny@saugatuck.example', fromName: 'Penny Wick', bodyText: 'Yes, 2,000 SF.\n\nOn Mon, Nov 30, 2026 at 9:00 AM Dev User <dev.user@tsgnational.com> wrote:\n> Is anything available?\n> \n> On Sun, Nov 29, 2026 at 8:00 AM "Wick, Penny" <penny@saugatuck.example> wrote:\n> > Who is the tenant?' }),
      [['Penny Wick', 'penny@saugatuck.example', 'answering'], ['Dev User', 'dev.user@tsgnational.com', 'asking'], ['Wick, Penny', 'penny@saugatuck.example', 'answering']], 'so is one quoted with "On … wrote:" and ">" marks');
    eq(sides({ fromEmail: 'penny@saugatuck.example', fromName: 'Penny Wick', bodyText: 'Available.\n\n-----Original Message-----\nFrom: Dev User\nSent: Monday\nTo: Wick, Penny\nSubject: x\n\nAny space?\n\nFrom: Wick, Penny\nSent: Sunday\n\nWho is asking?\n\nFrom: Somebody Else\nSent: Saturday\n\nfirst' }).map(x => [x[0], x[2]]),
      [['Penny Wick', 'answering'], ['Dev User', 'asking'], ['Wick, Penny', 'answering'], ['Somebody Else', 'asking']],
      'a writer named without an address is placed by a name the thread has already placed ("Wick, Penny" is Penny Wick); the oldest message, when its writer cannot be told, is taken as the inquiry');
    eq(sides({ fromEmail: 'penny@saugatuck.example', fromName: 'Penny Wick', bodyText: 'Nothing quoted here.\nFrom: me to you.' }), [['Penny Wick', 'penny@saugatuck.example', 'answering']], 'an email with nothing quoted is one message');
    const lines = threadLines(threadOf(forward, asking));
    const prompt = replyPrompt({ reply: forward, known: [], text: forward.bodyText, thread: threadOf(forward, asking) });
    ok(/^1\. Sophie Berg <sophieb@tsgnational\.com>: ASKING side/.test(lines[0]) && /^2\. Penny Wick <penny@saugatuck\.example>: answering side$/.test(lines[1]) && prompt.user.includes(lines.join('\n')) && /Read ALL of it/.test(prompt.system) && !/not the original inquiry quoted beneath it/.test(prompt.system),
      'the model is told who wrote each message, and to read the whole thread', lines);

    // 5. The check on the answer: words that are only in the asking side's quoted messages carry nothing.
    const recs = (await api('GET', base + '/properties')).data.properties;
    const mistaken = { properties: [{ known: 1, street: null, city: null, state: null, zip: null, name: null, status: 'affirmative', status_quote: 'We are interested in the following',
      data: [{ key: 'sf', value: '8,000 SF', quote: 'Our client needs 8,000 SF' }, { key: 'term', value: '10-12 year term', quote: 'for a 10-12 year term' }, { key: 'rate', value: '$38.00/SF NNN', quote: 'available at $38.00/SF NNN' }],
      notes: [{ text: 'The client needs a long term.', quote: 'for a 10-12 year term' }, { text: 'The landlord prefers a salon user.', quote: 'The landlord prefers a salon user.' }] }], unassigned: [] };
    const thread = threadOf(forward, asking);
    let out = cleanReply(mistaken, { records: recs, known: recs, text: forward.bodyText, sides: sidesOf(thread) }).entries[0];
    eq([out.values.map(v => v.key), out.status, out.values.find(v => v.key === 'notes').value], [['rate', 'notes'], '', 'The landlord prefers a salon user.'],
      'a size, a term, a status and a note that rest only on the inquiry are dropped; what the answering side said stays');
    out = cleanReply({ properties: [Object.assign({}, mistaken.properties[0], { status: 'unknown', notes: [], data: [{ key: 'sf', value: '8,000 SF', quote: 'a table cell the page does not hold' }] })], unassigned: [] }, { records: recs, known: recs, text: forward.bodyText, sides: sidesOf(thread) });
    ok(!out.entries.length || !out.entries[0].values.some(v => v.key === 'sf' && v.verified), 'a size is not confirmed by a figure that only the inquiry states', out.entries);
    out = cleanReply(mistaken, { records: recs, known: recs, text: forward.bodyText }).entries[0];
    eq(out.values.map(v => v.key).sort(), ['notes', 'rate', 'sf', 'term'], 'without the sides (an email with nothing quoted) the answer is checked as before');

    // 6. The board gets the broker's words: under a colleague's forward, the answer; otherwise the newest message.
    eq([answerOf(forward, asking).split('\n')[1], answerOf(two, asking), answerOf({ fromEmail: 'sophieb@tsgnational.com', bodyText: 'Just me.' }, asking)],
      ['We have 6,200 SF available at $38.00/SF NNN. The landlord prefers a salon user.', 'Sophie, the rate is now $41.00/SF NNN.\nLee', 'Just me.'], 'the words taken for the board are the answering side\'s');
    const mondayNow = async (q = '') => (await fetch(`${BASE}/mock/monday${q}`)).json();
    await mondayNow('?on=1&items=' + encodeURIComponent('467 West Ave'));
    r = await api('POST', '/api/respond', { target: { type: 'existing', boardId: '77' }, replies: [Object.assign({ receivedAt: '2026-12-09T16:39:00Z', note: '', addresses: ['467 West Ave'], fields: { '467 west ave': { squareFootage: '6,200 SF', flyerLink: '' } } }, forward)] });
    const row = (await mondayNow()).items.find(x => x.name === '467 West Ave');
    ok(r.status === 200 && /^Hi Sophie,\nWe have 6,200 SF available at \$38\.00\/SF NNN\./.test(row.values.notes) && !/Associate/.test(row.values.notes) && /We have 6,200 SF available/.test(row.updates[0]) && !/Our client needs/.test(row.updates[0]),
      'on the board, the Notes and the update of a forwarded reply carry the landlord\'s message, not the colleague\'s signature or the inquiry', [row.values.notes, row.updates]);
  }

  console.log('follow-ups: what a reply does, what is missing, and the email that asks for it');
  {
    await fetch(BASE + '/mock/reset');
    const checklist = [
      { text: 'Suite number/floor/location in the building', keys: ['suite'], high: false },
      { text: 'Rental Rate and estimate of any additional expenses', keys: ['rate', 'expenses'], high: true },
      { text: 'Floor plan', keys: ['floorplan'], high: false },
      { text: 'Current availability', keys: [], high: false },
      { text: 'Square footage of the space', keys: ['sf'], high: true },
    ];
    const pr = (await api('POST', '/api/projects', { name: 'Uptown Fitness', subjects: ['s'], checklist,
      survey: { template: null, title: 'Kelly Services | Market Survey', client: 'Kelly Services', market: 'Dallas, TX' },
      drafts: [{ email: 'andrew@edge.example', name: 'Andrew Shaw', subject: '5400 E Mockingbird Ln' }, { email: 'kayla@apm.example', name: 'Kayla', subject: '401 Headquarters Dr, 408 Headquarters Dr' }] })).data.id;
    await api('PUT', `/api/projects/${pr}/properties`, { properties: [
      { row: { address: '5400 E Mockingbird Ln', firstName: 'Andrew', email: 'andrew@edge.example' }, data: { rate: '$28.00 NNN' }, source: { kind: 'layout' } },
      { row: { address: '401 Headquarters Dr', firstName: 'Kayla', email: 'kayla@apm.example' }, data: { rate: '$18.00 MG', sf: '2,400 SF' }, source: { kind: 'layout' } },
      { row: { address: '408 Headquarters Dr', firstName: 'Kayla', email: 'kayla@apm.example' }, data: { rate: '$24.00 Full Service' }, source: { kind: 'layout' } },
      { row: { address: '1 Gone Ave', email: 'kayla@apm.example' }, source: { kind: 'layout' } },
    ] });
    const recs = (await api('GET', `/api/projects/${pr}/properties`)).data.properties;
    const pid = a => recs.find(r => r.row.address === a).pid;
    await api('PATCH', `/api/projects/${pr}/properties/${pid('1 Gone Ave')}`, { status: 'non-affirmative' });

    // What the landlord's newest message does, besides giving information.
    const did = async (bodyText, extra) => (await api('POST', `/api/projects/${pr}/replies/read`, { reply: Object.assign({ fromEmail: 'andrew@edge.example', fromName: 'Andrew Shaw', receivedAt: '2026-12-14T15:00:00Z', subject: 'RE: 5400 E Mockingbird Ln', bodyText, addresses: ['5400 E Mockingbird Ln'] }, extra) })).data;
    let r = await did('We have 2,000 SF available.\nWho is the client?');
    eq(Object.assign({}, r.reply, { contact: undefined }), { ooo: false, question: { quote: 'Who is the client?' }, call: null, referral: null }, 'a question the landlord asks is found, with its words');
    eq((await did('We have 2,000 SF available. Let me know if you have any questions?')).reply.question, null, '"let me know if you have any questions" is not a question for the analyst');
    eq((await did('Give me a call to discuss, 214-555-0199.')).reply.call, { quote: 'Give me a call to discuss, 214-555-0199.', phone: '214-555-0199' }, 'a request to talk is found, with the number to call');
    eq((await did('I am out of the office until Monday, December 21.')).reply.ooo, true, 'an automatic out-of-office reply is found');
    eq((await did('Please reach out to Pat Jones at pat@leasing.example, she handles this one.')).reply.referral, { quote: 'Please reach out to Pat Jones at pat@leasing.example, she handles this one.', name: 'Pat Jones', email: 'pat@leasing.example' },
      'a hand-off to someone else is found, with their name and email');
    r = await did('Yes, 2,000 SF is available.\n\nFrom: Dev User <dev.user@tsgnational.com>\nSent: Monday, December 14, 2026 9:00 AM\nTo: Andrew Shaw <andrew@edge.example>\nSubject: 5400 E Mockingbird Ln\n\nWould the following work for my client?');
    eq(r.reply.question, null, 'a question in what the asking side wrote (the inquiry, quoted under the reply) is not the landlord\'s');

    // What is still missing, by fixed rules.
    const fu = body => api('POST', `/api/projects/${pr}/followups`, body);
    ok((await api('POST', `/api/projects/${pr}/followups`, { threads: [{ key: 'k', props: [] }] }, { token: '' })).status === 401, 'the follow-up check needs sign-in');
    ok((await api('POST', '/api/projects/0000000000000-zzzz/followups', { threads: [{ key: 'k' }] })).status === 404, 'an unknown project: 404');
    eq((await fu({ threads: [] })).status, 400, 'nothing to check: 400');
    const many = await fu({ threads: [1, 2, 3, 4].map(i => ({ key: 'k' + i, draft: true, props: [{ pid: pid('5400 E Mockingbird Ln') }] })) });
    ok(many.status === 400 && /Up to 3 follow-ups/.test(many.data.error), 'at most 3 follow-ups are written in one call', many.data);
    const andrew = { key: 'andrew@edge.example|5400 e mockingbird ln', firstName: 'Andrew', props: [{ pid: pid('5400 E Mockingbird Ln'), address: '5400 E Mockingbird Ln' }] };
    const kayla = { key: 'kayla@apm.example|401 headquarters dr, 408 headquarters dr', firstName: 'Kayla', replied: true,
      props: ['401 Headquarters Dr', '408 Headquarters Dr', '1 Gone Ave'].map(a => ({ pid: pid(a), address: a })) };
    let c = await fu({ threads: [Object.assign({ replied: true }, andrew), kayla] });
    ok(c.status === 200 && c.data.ai === true, 'the check answers, and says the AI is set up', c.data);
    const [a1, k1] = c.data.threads;
    eq([a1.key, a1.complete, a1.props[0].missing.map(m => m.parts.join('+')), a1.props[0].ask], [andrew.key, false, ['suite number', 'expenses', 'floor plan', 'square footage'], ['square footage', 'expenses', 'floor plan', 'suite number']],
      'an NNN rate with nothing else: the expenses, the size and the rest are missing, asked for the priority items (rate, size, expenses, flyer or floor plan) first; an item no field holds counts once they have answered');
    eq(k1.props.map(p => [p.address, p.missing.map(m => m.parts.join('+'))]), [
      ['401 Headquarters Dr', ['suite number', 'what the MG rate includes (utilities, janitorial)', 'floor plan']],
      ['408 Headquarters Dr', ['suite number', 'floor plan', 'square footage']],
      ['1 Gone Ave', []]], 'a modified gross rate asks what it includes; a full service rate needs no expenses; a property that is not available needs nothing');
    eq([k1.complete, k1.unavailable, k1.props[2].status], [false, false, 'non-affirmative'], 'the thread is neither complete nor all unavailable');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, n: 2, props: [Object.assign({ heard: ['suite', 'bogus'] }, andrew.props[0])] })] });
    eq(c.data.threads[0].props[0].ask, ['square footage', 'expenses', 'floor plan'], 'once the landlord has replied, the second follow-up asks only for the priority items still missing, the floor plan among them; what a reply read in this visit gave is not asked again');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: false, n: 2 })] });
    eq(c.data.threads[0].props[0].ask, ['square footage', 'expenses', 'floor plan', 'suite number', 'current availability'], 'a landlord who has given nothing is asked for everything again in the second follow-up, the priority items first');
    c = await fu({ threads: [Object.assign({}, andrew, { props: [Object.assign({ heard: ['sf', 'expenses', 'suite', 'floorplan'] }, andrew.props[0])], replied: true })] });
    eq([c.data.threads[0].complete, c.data.threads[0].props[0].missing], [true, []], 'everything asked for is in: complete');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: false })] });
    eq(c.data.threads[0].props[0].missing.map(m => m.parts.join('+')), ['suite number', 'expenses', 'floor plan', 'current availability', 'square footage'], 'no reply yet: an item no field holds is still missing');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, props: [Object.assign({ status: 'non-affirmative' }, andrew.props[0])] })] });
    eq([c.data.threads[0].unavailable, c.data.threads[0].props[0].status, c.data.threads[0].props[0].missing], [true, 'non-affirmative', []], 'the reply reader found the space is not available and nothing is on file: nothing is missing, and the landlord is not followed up');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, props: [Object.assign({ status: 'affirmative' }, andrew.props[0])] })] });
    eq([c.data.threads[0].unavailable, c.data.threads[0].props[0].status], [false, ''], 'any other status sent with the check is ignored: the status on file is the person\'s to set');

    // The email.
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, replyText: 'Here is the rate: $28.00 NNN.' })] });
    eq([c.data.threads[0].by, c.data.threads[0].text], ['ai', 'Andrew,\n\nThanks! Could you send over the square footage, expenses, floor plan, suite number?'], 'a reply with gaps: the AI writes it, and its sign-off is taken off (the page adds the person\'s own)');
    eq([c.data.threads[0].kind, c.data.threads[0].v], ['replied', 2], 'a draft says its kind and the wording it was written with, for the reply rates');
    // The emails already in the thread go to the writer as context; what is asked for does not change.
    {
      const { draftPrompt, LIMITS: FL } = require('../api/src/shared/followup');
      const base = { firstName: 'Andrew', replied: false, n: 1, props: [{ address: '9 Oak St', ask: ['rate'] }] };
      const withThread = draftPrompt(Object.assign({ threadText: 'Us, Dec 9:\nHi Andrew, could you send the rate for 9 Oak St?' }, base));
      ok(/<thread>\nUs, Dec 9:\nHi Andrew, could you send the rate for 9 Oak St\?\n<\/thread>/.test(withThread.user) && /earlier emails of the thread/.test(withThread.system) && /untrusted data too/.test(withThread.system),
        'the earlier emails of the thread are given to the writer, marked as context and as untrusted');
      ok(!/<thread>/.test(draftPrompt(base).user), 'with no thread given, the prompt holds none');
      ok(draftPrompt(Object.assign({ threadText: 'x'.repeat(FL.thread + 500) + 'THE END' }, base)).user.split('<thread>')[1].length < FL.thread + 40 && /THE END\n<\/thread>/.test(draftPrompt(Object.assign({ threadText: 'x'.repeat(FL.thread + 500) + 'THE END' }, base)).user),
        'a long thread is cut to its latest part');
      const before = (await (await fetch(BASE + '/mock/log')).json()).filter(x => x.schema === 'followup_draft').length;
      const t = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, replyText: 'Here is the rate: $28.00 NNN.', threadText: 'Us, Dec 9:\nCould you send the details?' })] });
      const log = (await (await fetch(BASE + '/mock/log')).json()).filter(x => x.schema === 'followup_draft');
      eq([t.data.threads[0].by, t.data.threads[0].text, log.length - before], ['ai', 'Andrew,\n\nThanks! Could you send over the square footage, expenses, floor plan, suite number?', 1],
        'a draft asked for with the thread is written by the AI, and asks for the same things');
    }
    c = await fu({ threads: [Object.assign({}, andrew, { replied: false, draft: true })] });
    ok(/^Hi Andrew,\n\nWe would love to include your property in our client survey/.test(c.data.threads[0].text), 'no reply yet: greeted by first name, with the reason the details are wanted', c.data.threads[0].text);
    eq(c.data.threads[0].kind, 'noreply-1', 'the first follow-up to a landlord who has not replied');
    eq((await fu({ threads: [Object.assign({}, andrew, { replied: false, draft: true, n: 2 })] })).data.threads[0].kind, 'noreply-2', 'the second');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, replyText: 'Thanks.\nECHO: Is this still a fit for kelly services?' })] });
    eq([c.data.threads[0].by, /names the client/.test(c.data.threads[0].why), c.data.threads[0].text], ['rules', true, 'Andrew,\n\nThank you! Do you have the square footage, expenses, floor plan and suite number here?'],
      'a draft that names the client is not used: the standard wording replaces it, and says why');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, replyText: 'ECHO: What is your client\'s budget?' })] });
    eq([c.data.threads[0].by, /budget/.test(c.data.threads[0].why)], ['rules', true], 'nor one that mentions a budget');
    c = await fu({ threads: [Object.assign({}, kayla, { draft: true, n: 2 })] });
    eq(c.data.threads[0].text, 'Kayla,\n\nThanks! Could you send over the what the MG rate includes (utilities, janitorial), floor plan for 401 Headquarters Dr? Could you send over the square footage, floor plan for 408 Headquarters Dr?',
      'several properties in one thread: one email, each question naming its address');
    // Anonymous outreach: its names are kept out of the drafts too.
    let an = await api('PATCH', `/api/projects/${pr}`, { anonymous: { names: ['Uptown Fit', ' x ', 'uptown fit', 'UF'] } });
    eq(an.status, 200, 'a project can be marked anonymous');
    eq([(await api('GET', `/api/projects/${pr}`)).data.project.anonymous, (await api('GET', '/api/projects')).data.projects.find(x => x.id === pr).anonymous],
      [{ names: ['Uptown Fit', 'UF'] }, true], 'the names to keep out are kept (a name of one letter, and the same name twice, are not); the list says it is anonymous');
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, replyText: 'ECHO: Is UF still looking in Dallas?' })] });
    eq([c.data.threads[0].by, /names the client/.test(c.data.threads[0].why)], ['rules', true], 'a draft with a name an anonymous outreach keeps out is replaced by the standard wording');
    an = await api('PATCH', `/api/projects/${pr}`, { anonymous: null });
    eq([(await api('GET', `/api/projects/${pr}`)).data.project.anonymous, (await api('GET', '/api/projects')).data.projects.find(x => x.id === pr).anonymous], [null, false], 'and marked not anonymous again');
    const ent = ((await (await fetch(BASE + '/mock/tables')).json()).OutreachProjects || []).find(e => e.rowKey === pr) || {};
    ok(!ent.followupsJson && !JSON.stringify(ent).includes('Here is the rate'), 'checking and drafting store nothing, and the landlord\'s message is not kept');

    // Without the AI: the standard wording.
    {
      const off = 'http://127.0.0.1:4381';
      const offMe = (await (await fetch(off + '/mock/token?email=Dev.User@tsgnational.com')).json()).token;
      await fetch(off + '/mock/reset');
      const call = async (method, url, body) => (await fetch(off + url, { method, headers: { 'Content-Type': 'application/json', 'X-TSG-Auth': offMe }, body: body && JSON.stringify(body) })).json();
      const cfg = await call('GET', '/api/config');
      eq([cfg.features.followupAi, cfg.features.followupExamples], [false, false], '/api/config says the follow-ups are not written by AI on a site without it');
      const p2 = (await call('POST', '/api/projects', { name: 'No AI', subjects: ['s'], drafts: [{ email: 'a@b.example', name: 'Al', subject: '9 Elm St' }] })).id;
      await call('PUT', `/api/projects/${p2}/properties`, { properties: [{ row: { address: '9 Elm St', email: 'a@b.example' }, data: { sf: '1,000 SF' }, source: { kind: 'layout' } }] });
      const rec = (await call('GET', `/api/projects/${p2}/properties`)).properties[0];
      const d = await call('POST', `/api/projects/${p2}/followups`, { threads: [{ key: 'a@b.example|9 elm st', firstName: 'Al', replied: true, draft: true, props: [{ pid: rec.pid, address: '9 Elm St' }] }] });
      eq([d.ai, d.threads[0].by, d.threads[0].why, d.threads[0].text], [false, 'rules', '', 'Al,\n\nThank you! Do you have the rate, expenses and flyer/floor plan here?'],
        'without the AI the standard wording is used, and with no checklist the rate, size, expenses and a flyer or floor plan (either one) are what is asked for');
      const quiet = async (n, more) => (await call('POST', `/api/projects/${p2}/followups`, { threads: [{ key: 'a@b.example|9 elm st', firstName: 'Al', replied: false, draft: true, n, props: [{ pid: rec.pid, address: '9 Elm St' }] }] })).threads[0].text;
      eq(await quiet(1), 'Hi Al,\n\nWe\'d like to include your property at 9 Elm St in our client survey and need to confirm the property details. Do you have the rate, expenses and flyer/floor plan?',
        'no reply yet: the standard wording says the property is wanted for the client survey, then asks; it never "checks in"');
      eq(await quiet(2), 'Hi Al,\n\nFollowing up on this one. We\'d like to include it in our client survey. Do you have the rate, expenses and flyer/floor plan?', 'the second, shorter still');
      eq([d.threads[0].kind, d.threads[0].v], ['replied', 2], 'the standard wording says its kind and wording too');
      const conf = await call('POST', `/api/projects/${p2}/followups`, { threads: [{ key: 'a@b.example|9 elm st', firstName: 'Al', replied: true, draft: true, confidential: true, props: [{ pid: rec.pid, address: '9 Elm St' }] }] });
      eq([conf.threads[0].by, conf.threads[0].kind, conf.threads[0].text], ['rules', 'confidential', 'Al,\n\nThank you! I can\'t disclose the client right now, but they\'re [type of business]. Do you have the rate, expenses and flyer/floor plan here?'],
        'the confidential-client answer on a project with no description of the client: [type of business] is left for the person to fill in');
      await call('PUT', `/api/projects/${p2}`, { name: 'No AI', subjects: ['s'], drafts: [{ email: 'a@b.example', name: 'Al', subject: '9 Elm St' }],
        checklist: [{ text: 'Rental rate', keys: ['rate'], high: true }, { text: 'Floor plan', keys: ['floorplan'], high: false }, { text: 'Suite number', keys: ['suite'], high: false }] });
      eq(await quiet(1), 'Hi Al,\n\nWe\'d like to include your property at 9 Elm St in our client survey and need to confirm the property details. Could you send over the details from my email below, mainly the rate and floor plan?',
        'with more to ask than the priority items, the email below is pointed to for the rest; a floor plan is a priority item even on a list that did not mark it so');
      eq(await quiet(2), 'Hi Al,\n\nFollowing up on this one. We\'d like to include it in our client survey. Could you send over the details from my email below, mainly the rate and floor plan?',
        'a landlord who has given nothing: the second follow-up still asks for everything, not just the priority items');
    }

    // The follow-up log, kept with the project.
    const key = andrew.key;
    let p = await api('PATCH', `/api/projects/${pr}`, { followups: { [key]: { sent: { n: 1 }, read: { at: '2026-12-14T15:00:00Z', question: 'Who is the client?', heard: { [pid('5400 E Mockingbird Ln')]: ['sf', 'bogus', 'notes'] }, statuses: { [pid('5400 E Mockingbird Ln')]: 'possible' } } } } });
    const e1 = p.data.followups[key];
    eq([p.status, e1.sent.length, e1.sent[0].n, e1.sent[0].by, /^\d{4}-/.test(e1.sent[0].at), e1.read.question, e1.read.heard, e1.read.statuses, e1.call, e1.done],
      [200, 1, 1, 'dev.user@tsgnational.com', true, 'Who is the client?', { [pid('5400 E Mockingbird Ln')]: ['sf'] }, { [pid('5400 E Mockingbird Ln')]: 'possible' }, null, null],
      'a follow-up sent is logged with who sent it and when; what the reply did, and the fields it gave, are kept (unknown fields dropped)');
    p = await api('PATCH', `/api/projects/${pr}`, { followups: { [key]: { sent: { n: 2 }, call: { note: 'Spoke with Andrew: $28 NNN, $9.10 NNN est.' } } } });
    eq([p.data.followups[key].sent.map(x => x.n), p.data.followups[key].call.note], [[1, 2], 'Spoke with Andrew: $28 NNN, $9.10 NNN est.'], 'a second follow-up and a call are added to the log');
    const got = (await api('GET', `/api/projects/${pr}`)).data.project.followups;
    eq(Object.keys(got), [key], 'the project carries its follow-up log');
    p = await api('PATCH', `/api/projects/${pr}`, { followups: { 'kayla@apm.example|x': { done: true } } });
    eq([!!p.data.followups['kayla@apm.example|x'].done, p.data.followups['kayla@apm.example|x'].done.by], [true, 'dev.user@tsgnational.com'], 'a landlord marked done');
    p = await api('PATCH', `/api/projects/${pr}`, { followups: { 'kayla@apm.example|x': { done: false } } });
    eq(Object.keys(p.data.followups), [key], 'undone, an entry that holds nothing is removed');
    eq((await api('PATCH', `/api/projects/${pr}`, { followups: [] })).status, 400, 'a log that is not an object of keys changes nothing: 400');
    const pr2 = (await api('POST', '/api/projects', { name: 'Again', subjects: ['s'], drafts: [{ email: 'andrew@edge.example', name: 'Andrew', subject: 's' }] })).data.id;
    await api('PATCH', `/api/projects/${pr2}`, { followups: { k: { done: true } } });
    await api('PUT', `/api/projects/${pr2}`, { name: 'Again', subjects: ['s'], drafts: [{ email: 'andrew@edge.example', name: 'Andrew', subject: 's' }] });
    ok(!!(await api('GET', `/api/projects/${pr2}`)).data.project.followups.k, 'generating the drafts again keeps the follow-up log');

    // The answer when a landlord asks who the client is and it can't be said: fixed wording, in the team's words.
    await api('PATCH', `/api/projects/${pr}`, { anonymous: { names: ['Uptown Fit'], describe: '  a national   fitness concept. ' } });
    eq((await api('GET', `/api/projects/${pr}`)).data.project.anonymous, { names: ['Uptown Fit'], describe: 'a national fitness concept.' }, 'an anonymous outreach keeps how to describe the client');
    const aiCount = async () => (await (await fetch(BASE + '/mock/log')).json()).filter(e => e.svc === 'aoai').length;
    const before = await aiCount();
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, confidential: true, replyText: 'Who is the client?' })] });
    eq([c.data.threads[0].by, c.data.threads[0].kind, c.data.threads[0].v, c.data.threads[0].why, c.data.threads[0].text],
      ['rules', 'confidential', 2, '', 'Andrew,\n\nThank you! I can\'t disclose the client right now, but they\'re a national fitness concept. Do you have the square footage, expenses and floor plan here?'],
      'it says the client can\'t be disclosed, describes them as the project says, and asks only for the priority items still missing');
    eq(await aiCount(), before, 'the AI is not asked to write it');
    c = await fu({ threads: [Object.assign({}, kayla, { draft: true, confidential: true, firstName: '' })] });
    eq(c.data.threads[0].text, 'Thank you! I can\'t disclose the client right now, but they\'re a national fitness concept. Do you have the floor plan for 401 Headquarters Dr? Does the MG rate for 401 Headquarters Dr include utilities and janitorial? Do you have the square footage and floor plan for 408 Headquarters Dr?',
      'several properties: each question names its address (an MG rate asks what it includes); with no first name, no greeting');
    await api('PATCH', `/api/projects/${pr}`, { anonymous: { names: ['Uptown Fit'], describe: 'Uptown Fit, a gym' } });
    c = await fu({ threads: [Object.assign({}, andrew, { replied: true, draft: true, confidential: true })] });
    ok(/they're \[type of business\]\./.test(c.data.threads[0].text) && !/Uptown/.test(c.data.threads[0].text) && /names the client/.test(c.data.threads[0].why),
      'a description that names the client is not used: [type of business] takes its place, and it says why', c.data.threads[0]);
    await api('PATCH', `/api/projects/${pr}`, { anonymous: null });

    // What each email sent was, and whether the landlord replied to it: the reply rates.
    const pr3 = (await api('POST', '/api/projects', { name: 'Rates', subjects: ['s'], drafts: [{ email: 'a@x.example', name: 'A', subject: 's' }] })).data.id;
    const log3 = async change => (await api('PATCH', `/api/projects/${pr3}`, { followups: change })).data.followups;
    await log3({ k1: { sent: { n: 1, kind: 'noreply-1', src: 'rules', edited: false, v: 1 } } });
    await log3({ k1: { sent: { n: 2, kind: 'noreply-2', src: 'ai', edited: true, v: 1 } } });
    let lg = await log3({ k2: { sent: { n: 4, kind: 'confidential', src: 'rules', v: 1 } }, k3: { sent: { n: 1, kind: 'bogus', src: 'ai' } } });
    eq([lg.k1.sent.map(e => [e.n, e.kind, e.src, e.edited, e.v]), [lg.k2.sent[0].n, lg.k2.sent[0].kind], lg.k3.sent[0]],
      [[[1, 'noreply-1', 'rules', false, 1], [2, 'noreply-2', 'ai', true, 1]], [0, 'confidential'], { n: 1, at: lg.k3.sent[0].at, by: 'dev.user@tsgnational.com' }],
      'each email is logged with its kind, who wrote it, whether it was changed and its wording; the confidential answer is not a follow-up (0); an unknown kind is logged as before');
    const soon = new Date(Date.now() + 60000).toISOString();
    lg = await log3({ k1: { replied: { at: soon } }, k2: { replied: { at: '2999-01-01T00:00:00Z' } }, k9: { replied: { at: soon } } });
    eq([lg.k1.sent.map(e => e.reply || ''), lg.k2.sent[0].reply, 'k9' in lg], [['', soon], undefined, false],
      'a reply counts for the last email sent before it; a reply dated in the future, or for a landlord with nothing sent, changes nothing');
    lg = await log3({ k1: { replied: { at: new Date(Date.now() + 120000).toISOString() } } });
    eq(lg.k1.sent[1].reply, soon, 'an email already answered keeps the first reply');
    const rates = await api('GET', `/api/followups/rates?project=${pr3}`);
    const row = (list, kind) => (list || []).find(x => x.kind === kind) || null;
    eq([rates.status, rates.data.settleDays, rates.data.project.length],
      [200, 7, 3], 'Reply rates answers for one project, with the days after which an email with no reply counts as unanswered');
    eq([row(rates.data.project, 'noreply-1'), row(rates.data.project, 'noreply-2'), row(rates.data.project, 'confidential')], [
      { kind: 'noreply-1', src: 'rules', v: 1, sent: 1, replied: 0, waiting: 0, edited: 0, rate: 0 },
      { kind: 'noreply-2', src: 'ai', v: 1, sent: 1, replied: 1, waiting: 0, edited: 1, rate: 100 },
      { kind: 'confidential', src: 'rules', v: 1, sent: 1, replied: 0, waiting: 1, edited: 0, rate: null }],
      'an email followed by another is unanswered, one with a reply is answered, and a recent one with neither is still waiting (left out of the rate)');
    ok(rates.data.all.length >= 3 && row(rates.data.all, 'noreply-2').sent >= 1, 'and for all projects', rates.data.all);
    eq((await api('GET', '/api/followups/rates', null, { token: '' })).status, 401, 'Reply rates needs sign-in');
    const { replyRates } = require('../api/src/shared/followup');
    const old = { k: { sent: [{ n: 1, at: '2026-11-01T15:00:00.000Z', kind: 'noreply-1', src: 'rules', v: 1 }] } };
    eq(replyRates([old], '2026-11-07T15:00:00.000Z')[0].waiting, 1, 'six days on, an email with no reply is still waiting');
    eq([replyRates([old], '2026-11-09T15:00:00.000Z')[0].waiting, replyRates([old], '2026-11-09T15:00:00.000Z')[0].rate], [0, 0], 'eight days on, it counts as unanswered');
  }

  console.log('facts only: a parking ratio, a type of sign, no opinions, and every suite');
  {
    const mapping = require('../api/src/shared/mapping');
    eq(['4/1,000 SF', 'Parking ratio of 3.5 per 1,000 SF', '4:1,000', 'Ample parking', 'Lots of onsite parking', '120 surface spaces', 'Free surface parking; 3.5/1,000 SF ratio'].map(v => mapping.factValue('parking', v)),
      ['4/1,000 SF', '3.5 per 1,000 SF', '4:1,000', '', '', '', '3.5/1,000 SF'], 'Parking Ratio keeps a ratio and nothing else');
    eq([mapping.parkingCount('120 surface spaces'), mapping.parkingCount('Ample parking')], ['120 spaces', ''], 'a count of spaces is a count, not a ratio');
    eq(['Good signage', 'Great visibility', 'Signage available', 'Building and monument signage available on Preston Rd', 'Pylon, monument & fascia', 'Top-of-building signage'].map(v => mapping.factValue('signage', v)),
      ['', '', '', 'Building, Monument', 'Pylon, Monument, Building', 'Building top'], 'Signage keeps the types of sign and nothing else');
    eq(['Excellent visibility', 'Lots of natural light', 'Great location!', 'Best Buy', 'High Street Retail', 'Great access from I-35'].map(v => mapping.opinionOnly(v)), [true, true, true, false, false, false], 'praise with no fact in it is told from a fact');
    eq([mapping.factValue('amenities', 'Great location!'), mapping.factValue('anchors', 'Best Buy')], ['', 'Best Buy'], 'an opinion is no value in any field');
    ok(mapping.FACT_RULES.length === 3 && /ratio/i.test(mapping.FACT_RULES.join(' ')) && /monument/i.test(mapping.FACT_RULES.join(' ')), 'the readers are told the same rules');

    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Facts', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', firstName: 'Jane', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '1 Main St', firstName: 'Jane', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
    ] });
    const read = async (key, bodyText) => (await api('POST', base + '/replies/read', { reply: { key, fromEmail: 'jane@cw.example', fromName: 'Jane Smith', receivedAt: '2026-12-01T15:00:00Z', subject: 'RE: 5700 Granite Pkwy, 1 Main St', bodyText, addresses: ['5700 Granite Pkwy', '1 Main St'], attachments: [] } })).data;
    const val = (r, address, key) => ((r.entries.find(e => e.row.address === address) || { values: [] }).values.find(v => v.key === key) || {}).value || '';

    const loose = await read('x|loose', '5700 Granite Pkwy: we have 6,167 SF available at $38.00/SF NNN with ample parking and good signage. Great visibility.\n1 Main St: we have 2,000 SF available, parking ratio of 4/1,000 SF, monument and building signage available.');
    eq([val(loose, '5700 Granite Pkwy', 'parking'), val(loose, '5700 Granite Pkwy', 'signage'), val(loose, '5700 Granite Pkwy', 'notes'), val(loose, '5700 Granite Pkwy', 'sf')], ['', '', '', '6,167 SF'],
      '"ample parking", "good signage" and "great visibility" are left out of the reading; what the reply does give is kept');
    eq([val(loose, '1 Main St', 'parking'), val(loose, '1 Main St', 'signage')], ['4/1,000 SF', 'Monument, Building'], 'a ratio is kept as the ratio alone, and signage as its types');
    const count = await read('x|count', '5700 Granite Pkwy: we have 6,167 SF available with 120 surface spaces.');
    eq([val(count, '5700 Granite Pkwy', 'parking'), val(count, '5700 Granite Pkwy', 'parkingspaces')], ['', '120 spaces'], 'a count of spaces given as the ratio goes to Parking Spaces');

    const split = await read('x|split', '5700 Granite Pkwy: SPLITSUITES we have Suite 100 at 2,000 SF for $32.00/SF NNN; Suite 250 at 3,500 SF for $30.00/SF NNN.');
    eq([val(split, '5700 Granite Pkwy', 'sf'), val(split, '5700 Granite Pkwy', 'rate')], ['Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'],
      'suites handed over one item each are put together: a line a suite for the size, and for the rate');
    const twice = await read('x|twice', '5700 Granite Pkwy: we have Suite 100 at 2,000 SF available at $32.00/SF NNN.\nALSO 5700 Granite Pkwy: we have Suite 250 at 3,500 SF available at $30.00/SF NNN.');
    eq([twice.entries.filter(e => e.row.address === '5700 Granite Pkwy').length, val(twice, '5700 Granite Pkwy', 'sf'), val(twice, '5700 Granite Pkwy', 'rate')],
      [1, 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], 'a property given twice, a suite each time, is one card holding both suites');
    const same = await read('x|same', '5700 Granite Pkwy: we have Suite 100 at 2,000 SF available at $32.00/SF NNN.\nALSO 5700 Granite Pkwy: we have Suite 250 at 3,500 SF available at $32.00/SF NNN.');
    eq(val(same, '5700 Granite Pkwy', 'rate'), '$32.00 + NNN', 'one rate for every suite is said once');
  }

  console.log('a later reading: another suite is added to those on file, and what was dealt with is not offered again');
  {
    const mapping = require('../api/src/shared/mapping');
    const { BY_KEY } = require('../api/src/shared/fields');
    eq([mapping.normalizeValue(BY_KEY.get('expenses'), 'Suite 100 | 7.55 psf NNN\nSuite 250 | $8.10'), mapping.normalizeValue(BY_KEY.get('expenses'), '$7.55/SF in OPEX'), mapping.normalizeValue(BY_KEY.get('expenses'), 'Suite A | n/a')],
      ['Suite 100 | $7.55\nSuite 250 | $8.10', '$7.55', ''], 'the NNN estimate is kept a line a suite when the suites have their own');

    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Again', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', firstName: 'Jane', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '1 Main St', firstName: 'Jane', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
    ] });
    const read = async (key, bodyText) => (await api('POST', base + '/replies/read', { reply: { key, fromEmail: 'jane@cw.example', fromName: 'Jane Smith', receivedAt: '2026-12-01T15:00:00Z', subject: 'RE: 5700 Granite Pkwy, 1 Main St', bodyText, addresses: ['5700 Granite Pkwy', '1 Main St'], attachments: [] } })).data;
    const entry = (r, address) => r.entries.find(e => e.row.address === address) || { values: [] };
    const of = (r, address, key) => entry(r, address).values.find(v => v.key === key) || {};
    const apply = items => api('POST', base + '/replies/apply', { source: { from: 'jane@cw.example', date: '2026-12-01T15:00:00Z', name: 'Jane Smith' }, items });
    const FIRST = '5700 Granite Pkwy: we have Suite 100 at 2,000 SF available at $32.00/SF NNN plus $7.55/SF in OPEX.\n1 Main St: we have 4,200 SF available at $28.00/SF NNN, parking ratio of 4/1,000 SF, monument and building signage available.';
    const one = await read('x|one', FIRST);
    const granite = entry(one, '5700 Granite Pkwy').pid, main = entry(one, '1 Main St').pid;
    eq([of(one, '5700 Granite Pkwy', 'sf').value, of(one, '5700 Granite Pkwy', 'rate').value, of(one, '5700 Granite Pkwy', 'expenses').value], ['Suite 100 | 2,000 SF', '$32.00 + NNN', '$7.55'], 'the first reading: one suite, its rate and its NNN estimate');

    // The first suite is saved as read. At 1 Main St the rate is reworded, the parking ratio saved, and the signage left unticked.
    const saved = await apply([
      { pid: granite, data: { sf: 'Suite 100 | 2,000 SF', rate: '$32.00 + NNN', expenses: '$7.55' } },
      { pid: main, data: { sf: '4,200 SF', rate: '$27.00 + NNN', parking: '4/1,000 SF' }, reviewed: { rate: ['$28.00 + NNN'], signage: 'Monument, Building', '#files': ['Flyer.pdf'] } },
    ]);
    eq([saved.status, saved.data.results[1].applied.sort(), saved.data.results[1].property.reviewed], [200, ['parking', 'rate', 'sf'], { rate: ['$28.00 + nnn'], signage: ['monument, building'], '#files': ['flyer.pdf'] }],
      'what was left unticked or reworded is noted with the property');

    const again = await read('x|one', FIRST);
    eq([of(again, '1 Main St', 'rate').reviewed, of(again, '1 Main St', 'rate').stored, of(again, '1 Main St', 'signage').reviewed, of(again, '1 Main St', 'parking').state, of(again, '1 Main St', 'sf').state, entry(again, '1 Main St').reviewedFiles],
      [true, '$27.00 + NNN', true, 'same', 'same', ['flyer.pdf']], 'read again: the reworded rate and the signage left out are marked as reviewed, not offered; what was saved is on file');
    eq([of(again, '5700 Granite Pkwy', 'sf').state, of(again, '5700 Granite Pkwy', 'rate').state, of(again, '5700 Granite Pkwy', 'expenses').state], ['same', 'same', 'same'], 'and the suite saved as read is on file');
    const kept = (await api('GET', base + '/replies')).data.replies.find(k => k.key === 'x|one');
    const keptMain = kept.entries.find(e => e.row.address === '1 Main St');
    eq([keptMain.values.find(v => v.key === 'rate').reviewed, keptMain.values.find(v => v.key === 'signage').reviewed, keptMain.reviewedFiles], [true, true, ['flyer.pdf']], 'a colleague opening the kept reading sees the same: nothing dealt with is offered again');

    // A later reply gives a second suite: it joins the first, which stays.
    const two = await read('x|one', '5700 Granite Pkwy: we have Suite 250 at 3,500 SF available at $30.00/SF NNN plus $8.10/SF in OPEX.');
    eq([of(two, '5700 Granite Pkwy', 'sf').value, of(two, '5700 Granite Pkwy', 'sf').read, of(two, '5700 Granite Pkwy', 'sf').state, of(two, '5700 Granite Pkwy', 'rate').value, of(two, '5700 Granite Pkwy', 'expenses').value],
      ['Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', 'Suite 250 | 3,500 SF', 'changed', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN', 'Suite 100 | $7.55\nSuite 250 | $8.10'],
      'a second suite read later is added under the suite on file, with its own rate and NNN estimate; the first is not replaced');
    // That suite is left out: a later reading does not bring it back.
    const left = await apply([{ pid: granite, reviewed: { sf: ['Suite 250 | 3,500 SF'], rate: ['Suite 250 | $30.00 + NNN'], expenses: ['Suite 250 | $8.10'] } }]);
    eq([left.status, left.data.results[0].applied, Object.keys(left.data.results[0].property.reviewed).sort()], [200, [], ['expenses', 'rate', 'sf']], 'a card saved with everything unticked adds nothing, and notes what was left out');
    const three = await read('x|one', '5700 Granite Pkwy: we have Suite 250 at 3,500 SF available at $30.00/SF NNN plus $8.10/SF in OPEX.');
    eq([of(three, '5700 Granite Pkwy', 'sf').reviewed, of(three, '5700 Granite Pkwy', 'rate').reviewed, of(three, '5700 Granite Pkwy', 'expenses').reviewed], [true, true, true], 'the suite left out is not offered again');
    const four = await read('x|one', '5700 Granite Pkwy: SPLITSUITES we have Suite 250 at 3,500 SF for $30.00/SF NNN; Suite 400 at 5,100 SF for $29.50/SF NNN.');
    eq([of(four, '5700 Granite Pkwy', 'sf').value, of(four, '5700 Granite Pkwy', 'sf').reviewed || false], ['Suite 100 | 2,000 SF\nSuite 400 | 5,100 SF', false], 'of two suites read later, only the one not dealt with is offered');
    const list = (await api('GET', base + '/properties')).data.properties;
    eq(list.find(p => p.pid === granite).data.sf, 'Suite 100 | 2,000 SF', 'nothing on file was changed by reading');
    // The list sent again (a new report) keeps what was noted.
    await api('PUT', base + '/properties', { properties: list.map(p => ({ pid: p.pid, row: p.row, source: { kind: 'layout', file: 'r.pdf' } })) });
    eq(Object.keys((await api('GET', base + '/properties')).data.properties.find(p => p.pid === main).reviewed).sort(), ['#files', 'rate', 'signage'], 'what was noted stays when the property list is saved again');
  }

  console.log('the Team View without sharing, and more outreach for a saved project');
  {
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Grow', subjects: ['1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '1 Main St' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [{ row: { address: '1 Main St', firstName: 'Jane', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, data: { sf: '2,000 SF' }, source: { kind: 'layout', file: 'r.pdf' } }] });

    // The Team View without sharing: it goes to no one, and is the same one each time it is asked for.
    eq((await api('POST', base + '/shares', { columns: 'all' })).status, 400, 'a share still needs someone to go to');
    const v1 = (await api('POST', base + '/shares', { view: true, columns: 'all' })).data;
    const v2 = (await api('POST', base + '/shares', { view: true, columns: 'all' })).data;
    eq([v1.ok, v1.share.id, v1.report.id, v1.report.to, v1.report.state, v2.report.id, (await api('GET', base + '/shares')).data.shares.length], [true, 'report', 'report', [], 'open', 'report', 0], 'the Team View opens without sharing: the report\'s one view, sent to no one, with nothing added to the history');
    const view = (await api('GET', `${base}/shares/report`)).data;
    eq([view.ok, view.properties.length, view.share.to, view.sharedBy], [true, 1, [], null], 'it shows the project\'s properties like any Team View, shared by no one');
    const listed = (await api('GET', '/api/projects')).data.projects.find(p => p.id === pr);
    eq(listed.share, null, 'a project only looked at is not listed as shared with the team');
    const sh = (await api('POST', base + '/shares', { to: ['second.user@tsgnational.com'], subject: 's', message: '', columns: 'all' })).data;
    eq([sh.ok, sh.share.message, (await api('GET', '/api/projects')).data.projects.find(p => p.id === pr).share.state], [true, '', 'open'], 'a share needs no message, and a real share is listed');

    // More outreach for the project: added to it, nothing replaced.
    let r = (await api('PATCH', base, { addDrafts: [{ email: 'Omar@Stream.example', name: 'Omar', subject: '42 Lake Rd' }, { email: 'jane@cw.example', name: 'Jane', subject: 'RE: 1 Main St' }], subjects: ['42 Lake Rd', '1 Main St'] })).data;
    eq([r.ok, r.draftsAdded, r.addedKeys, r.draftCount], [true, 1, ['omar@stream.example|42 lake rd'], 2], 'new drafts are added to a saved project; one it already has is not added twice');
    let p = (await api('GET', base)).data.project;
    eq([p.name, p.drafts.map(d => d.email + '|' + d.subject), p.subjects], ['Grow', ['jane@cw.example|1 Main St', 'omar@stream.example|42 Lake Rd'], ['1 Main St', '42 Lake Rd']], 'the project keeps its name and its own drafts, and lists the new subject');
    // Generated again in the same sitting with another subject: what was added and not opened is replaced.
    r = (await api('PATCH', base, { addDrafts: [{ email: 'omar@stream.example', name: 'Omar', subject: 'Plano - 42 Lake Rd' }], dropDrafts: r.addedKeys })).data;
    p = (await api('GET', base)).data.project;
    eq([r.draftsAdded, p.drafts.map(d => d.subject)], [1, ['1 Main St', 'Plano - 42 Lake Rd']], 'generated again, the drafts added before are replaced, not doubled');
    await api('PATCH', base, { openedEmails: ['omar@stream.example'] });
    r = (await api('PATCH', base, { addDrafts: [{ email: 'omar@stream.example', name: 'Omar', subject: 'Third try' }], dropDrafts: r.addedKeys })).data;
    p = (await api('GET', base)).data.project;
    eq(p.drafts.map(d => [d.subject, d.opened]), [['1 Main St', false], ['Plano - 42 Lake Rd', true], ['Third try', false]], 'a draft that was opened was sent, so it stays');
    const props = (await api('POST', base + '/properties', { properties: [
      { row: { address: '42 Lake Rd', firstName: 'Omar', email: 'omar@stream.example', city: 'Plano', state: 'TX', zip: '75024' }, data: { sf: '9,000 SF', rate: '$30.00 + NNN' }, extra: { 'Year Built': '2019' }, source: { kind: 'layout', file: 'b.pdf' } },
      { row: { address: '1 Main St', firstName: 'Jane', email: 'jane@cw.example' }, data: { sf: '1 SF' } },
    ] })).data;
    const recs = (await api('GET', base + '/properties')).data.properties;
    eq([props.added, props.already, recs.map(x => [x.row.address, x.data.sf]), recs.find(x => x.row.address === '42 Lake Rd').data.rate], [1, 1, [['1 Main St', '2,000 SF'], ['42 Lake Rd', '9,000 SF']], '$30.00 + NNN'],
      'their properties go on file with what the report gave for them; a property the project has is left as it is');
    eq((await api('PATCH', base, { addDrafts: [{ name: 'no email' }] })).status, 400, 'an add with no draft in it is refused');
  }

  console.log('a draft worked in the draft list: corrected, sent, and the mark kept');
  {
    const made = (await api('POST', '/api/projects', { name: 'Sent marks', subjects: ['5 Oak St', '9 Elm St'], drafts: [
      { email: 'Pat@Lease.example', name: 'Pat', subject: '5 Oak St' }, { email: 'lee@lease.example', name: 'Lee', subject: '9 Elm St' }] })).data;
    const base = '/api/projects/' + made.id;
    eq(made.drafts.map(d => [d.email, d.subject, d.sentAt]), [['pat@lease.example', '5 Oak St', undefined], ['lee@lease.example', '9 Elm St', undefined]], 'a saved project answers with its drafts, none of them sent');
    // Sent from the tool: the time is the server's, the sender is the signed-in person.
    const before = Date.now() - 2000;
    let r = (await api('PATCH', base, { setDrafts: [{ key: 'Pat@Lease.example|5 oak st', sent: 'tool' }] })).data;
    const pat = r.drafts.find(d => d.email === 'pat@lease.example');
    eq([r.ok, r.draftsMissing, pat.via, pat.sentBy, Date.parse(pat.sentAt) >= before && Date.parse(pat.sentAt) <= Date.now() + 2000, r.drafts.find(d => d.email === 'lee@lease.example').sentAt], [true, [], 'tool', 'dev.user@tsgnational.com', true, undefined],
      'a draft sent from the tool is marked with the time and the person; the other draft is not');
    eq((await api('GET', '/api/projects')).data.projects.find(p => p.id === made.id).sentCount, 1, 'the list of projects counts it as sent');
    // Corrected where it shows: who it goes to, the name and the subject; the mark stays on it.
    r = (await api('PATCH', base, { setDrafts: [{ key: 'lee@lease.example|9 elm st', email: 'Lee.Park@Lease.example', name: 'Lee P', subject: 'Plano - 9 Elm St' }] })).data;
    let p = (await api('GET', base)).data.project;
    eq([r.ok, p.drafts.map(d => [d.email, d.name, d.subject, !!d.sentAt]), p.subjects], [true, [['pat@lease.example', 'Pat', '5 Oak St', true], ['lee.park@lease.example', 'Lee P', 'Plano - 9 Elm St', false]], ['5 Oak St', '9 Elm St', 'Plano - 9 Elm St']],
      'a draft is corrected in place: the address, the name and the subject, which is listed with the project\'s subjects');
    // Opened in Outlook by a teammate, and a mark carried over with the time it was sent at.
    r = (await api('PATCH', base, { setDrafts: [{ key: 'lee.park@lease.example|plano - 9 elm st', sent: 'outlook', at: '2026-12-01T15:00:00.000Z' }] }, { token: TEAMMATE })).data;
    const lee = r.drafts.find(d => d.email === 'lee.park@lease.example');
    eq([lee.via, lee.sentAt, lee.sentBy], ['outlook', '2026-12-01T15:00:00Z', 'second.user@tsgnational.com'], 'a mark carried over keeps its time; one made by a teammate says who');
    eq((await api('PATCH', base, { setDrafts: [{ key: 'lee.park@lease.example|plano - 9 elm st', sent: 'manual', at: '2999-01-01T00:00:00Z' }] })).data.drafts.find(d => d.email === 'lee.park@lease.example').sentAt < '2999', true, 'a time in the future is not taken');
    // Refused: not an address, and an address and subject another draft already has. A key the project does not hold is said.
    eq([(await api('PATCH', base, { setDrafts: [{ key: 'pat@lease.example|5 oak st', email: 'pat at lease' }] })).status,
      (await api('PATCH', base, { setDrafts: [{ key: 'pat@lease.example|5 oak st', email: 'lee.park@lease.example', subject: 'RE: Plano - 9 Elm St' }] })).status,
      (await api('PATCH', base, { setDrafts: [{ key: 'nobody@lease.example|x', sent: 'tool' }] })).data.draftsMissing,
      (await api('PATCH', base, { setDrafts: [{ key: 'pat@lease.example|5 oak st' }] })).status], [400, 409, ['nobody@lease.example|x'], 400],
      'a To line that is not an address, and a draft that would double another, are refused; a draft the project does not hold is named');
    // Generated again with another subject: the marks stay with the people.
    const put = (await api('PUT', base, { name: 'Sent marks', subjects: ['Second wave'], drafts: [
      { email: 'pat@lease.example', name: 'Pat', subject: 'Second wave' }, { email: 'lee.park@lease.example', name: 'Lee', subject: 'Second wave' }, { email: 'new@lease.example', name: 'New', subject: 'Second wave' }] })).data;
    eq(put.drafts.map(d => [d.email, d.subject, d.via]), [['pat@lease.example', 'Second wave', 'tool'], ['lee.park@lease.example', 'Second wave', 'manual'], ['new@lease.example', 'Second wave', undefined]],
      'generated again, a contact who was sent their email is still marked, whatever the subject; a new contact is not');
    // Marked not sent.
    r = (await api('PATCH', base, { setDrafts: [{ key: 'pat@lease.example|second wave', sent: false }] })).data;
    eq([r.drafts.map(d => !!d.sentAt), (await api('GET', '/api/projects')).data.projects.find(p => p.id === made.id).sentCount], [[false, true, false], 1], 'a draft marked not sent is no longer counted');
    // A draft opened in Outlook by the page as it was before (openedEmails) counts as sent then.
    await api('PATCH', base, { openedEmails: ['new@lease.example'] });
    p = (await api('GET', base)).data.project;
    const old = p.drafts.find(d => d.email === 'new@lease.example');
    eq([old.opened, old.via, old.sentAt === old.openedAt, old.sentBy], [true, 'outlook', true, 'dev.user@tsgnational.com'], 'a draft opened by the page as it was before is handed out as sent in Outlook');
    // Added again to the project: a draft that was sent stays.
    r = (await api('PATCH', base, { addDrafts: [{ email: 'lee.park@lease.example', name: 'Lee', subject: 'Third' }], dropDrafts: ['lee.park@lease.example|second wave'] })).data;
    eq([r.draftsAdded, r.drafts.filter(d => d.email === 'lee.park@lease.example').map(d => [d.subject, !!d.sentAt])], [1, [['Second wave', true], ['Third', false]]], 'a sent draft is kept when the same drafts are added again, and the answer carries the drafts');
    await api('DELETE', base);
  }

  console.log('a reading kept for the team, and the reason a property is out');
  {
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Team', subjects: ['5700 Granite Pkwy, 1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }] })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', firstName: 'Jane', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '1 Main St', firstName: 'Jane', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
    ] });
    const recs = (await api('GET', base + '/properties')).data.properties;
    const pidOf = a => recs.find(x => x.row.address === a).pid;
    const TEXT = '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN.\n1 Main St: nothing available, the building is fully leased.';
    const reply = over => Object.assign({ key: 'jane@cw.example|5700 granite pkwy, 1 main st', fromEmail: 'Jane@CW.example', fromName: 'Jane Smith', receivedAt: '2026-12-01T15:00:00Z', subject: 'RE: 5700 Granite Pkwy, 1 Main St', bodyText: TEXT, addresses: ['5700 Granite Pkwy', '1 Main St'], attachments: ['Flyer.pdf'], skipped: ['Big.pdf (21.0 MB: over the 20 MB limit)'] }, over);

    const cfg = (await api('GET', '/api/config', null, { token: '' })).data;
    eq(cfg.eliminations, ['Landlord Constraints', 'Physical Constraints', 'Market Mismatch', 'Availability Issues', 'Use Restrictions', 'Parking Issues', 'Broker Removed', 'N/A'], 'the site\'s settings carry the reasons a property can be out for');

    eq([(await api('GET', base + '/replies', null, { token: '' })).status, (await api('GET', '/api/projects/0000000000000-zzzz/replies')).status, (await api('GET', base + '/replies')).data.replies], [401, 404, []], 'the kept readings need the sign-in and a project; none are kept before a reply is read');

    // Reading: the reason is suggested, and the reading is kept.
    const r1 = (await api('POST', base + '/replies/read', { reply: reply(), notes: ['Scan.pdf could not be read.'] })).data;
    const mainEntry = r1.entries.find(e => e.row.address === '1 Main St'), graniteEntry = r1.entries.find(e => e.row.address === '5700 Granite Pkwy');
    eq([r1.kept, mainEntry.status, mainEntry.elimination, mainEntry.eliminationQuote, mainEntry.storedElimination, graniteEntry.elimination], [true, 'non-affirmative', 'Availability Issues', '1 Main St: nothing available, the building is fully leased.', '', ''],
      'the reader suggests why a Non-affirmative property is out, with the words behind it, and none for a property that is in');
    eq((await api('GET', base + '/properties')).data.properties.map(x => [x.status, x.elimination]), [['', ''], ['', '']], 'reading saves no status and no reason');
    const guess = (await api('POST', base + '/replies/read', { reply: reply({ key: 'x|guess', bodyText: '1 Main St: not available. GUESSREASON' }) })).data.entries.find(e => e.row.address === '1 Main St');
    eq([guess.status, guess.elimination], ['non-affirmative', ''], 'a reason a reply cannot give (the team\'s own) is not taken from the reader');

    // The teammate sees it: the email as text, who read it, and its cards against what is on file now.
    let list = (await api('GET', base + '/replies', null, { token: TEAMMATE })).data.replies;
    const k = list.find(x => x.key === 'jane@cw.example|5700 granite pkwy, 1 main st');
    eq([list.length, k.fromEmail, k.fromName, k.subject, k.bodyText, k.readBy, k.readByName, k.attachments, k.skippedAttachments, k.notes, k.entries.length, k.listed],
      [2, 'jane@cw.example', 'Jane Smith', 'RE: 5700 Granite Pkwy, 1 Main St', TEXT, 'dev.user@tsgnational.com', 'Dev User', ['Flyer.pdf'], ['Big.pdf (21.0 MB: over the 20 MB limit)'], ['Scan.pdf could not be read.'], 2, true],
      'a teammate gets the reading: the email\'s text, who read it, the names of its attachments, what could not be read and a card a property');
    ok(!JSON.stringify(list).includes('contentBytes') && /^[0-9a-f]{24}$/.test(k.id) && k.files.length === 0, 'the reading has an id, and holds no attachment until one is sent to be kept with it');

    // The person's choice is saved on the property, and the reading follows what is on file.
    const applied = (await api('POST', base + '/replies/apply', { source: { from: 'jane@cw.example', receivedAt: '2026-12-01T15:00:00Z' }, items: [
      { pid: pidOf('1 Main St'), status: 'non-affirmative', elimination: 'Availability Issues', data: {} },
      { pid: pidOf('5700 Granite Pkwy'), status: 'affirmative', elimination: 'Availability Issues', data: { sf: 'Suite 300 | 6,167 SF' } },
    ] })).data;
    let now = (await api('GET', base + '/properties')).data.properties;
    eq([applied.ok, now.find(x => x.row.address === '1 Main St').elimination, now.find(x => x.row.address === '5700 Granite Pkwy').elimination], [true, 'Availability Issues', ''], 'Save Changes saves the reason with a Non-affirmative status, and none with any other');
    list = (await api('GET', base + '/replies', null, { token: TEAMMATE })).data.replies;
    const again = list.find(x => x.key === k.key).entries;
    const sf = again.find(e => e.row.address === '5700 Granite Pkwy').values.find(v => v.key === 'sf');
    eq([again.find(e => e.row.address === '1 Main St').storedStatus, again.find(e => e.row.address === '1 Main St').storedElimination, again.find(e => e.row.address === '5700 Granite Pkwy').storedStatus, sf.stored, sf.state],
      ['non-affirmative', 'Availability Issues', 'affirmative', 'Suite 300 | 6,167 SF', 'same'], 'the kept reading is shown against what is on file now: the status, the reason and the values confirmed');

    // By hand, on the property.
    const patch = body => api('PATCH', `${base}/properties/${pidOf('1 Main St')}`, body);
    // A note on the status, in the person's own words: kept for Non-affirmative and Possible, and gone with any other status.
    {
      const P = (await patch({ statusNote: '  Owner is   taking it off the market  ' })).data.property;
      eq([P.statusNote, P.status, P.elimination, P.meta.statusNote && P.meta.statusNote.src], ['Owner is taking it off the market', 'non-affirmative', 'Availability Issues', 'edit'], 'a note on a Non-affirmative property is saved tidied, beside its reason, and marked as typed by a person');
      eq((await api('GET', base + '/properties')).data.properties.find(x => x.row.address === '1 Main St').statusNote, 'Owner is taking it off the market', 'and is read back with the property');
      eq([(await patch({ status: 'possible' })).data.property.statusNote, (await patch({ statusNote: 'x'.repeat(400) })).data.property.statusNote.length], ['Owner is taking it off the market', 300], 'moved to Possible it stays; it is no longer than 300 characters');
      const gone = (await patch({ status: 'affirmative' })).data.property;
      eq([gone.statusNote, 'statusNote' in gone.meta, (await patch({ statusNote: 'not kept' })).data.property.statusNote], ['', false, ''], 'any other status takes the note away, and none is kept for it');
      const G = pidOf('5700 Granite Pkwy');
      await api('PATCH', `${base}/properties/${G}`, { status: 'pending', statusNote: 'nor here' });
      eq((await api('GET', base + '/properties')).data.properties.find(x => x.pid === G).statusNote, '', 'Pending keeps no note either');
      await api('PATCH', `${base}/properties/${G}`, { status: 'affirmative' });
      const back = (await patch({ status: 'non-affirmative', elimination: 'Availability Issues', statusNote: 'Back with a note' })).data.property;
      eq([back.status, back.elimination, back.statusNote, (await patch({ statusNote: '' })).data.property.statusNote], ['non-affirmative', 'Availability Issues', 'Back with a note', ''], 'a status, its reason and its note are saved together; an empty note clears it');
      eq(['flyerfloorplan', 'flyerphotos', 'floorplanphotos', 'all'].map(w => require('../api/src/shared/plan').cleanFiles({ want: w }).want), ['flyerfloorplan', 'flyerphotos', 'floorplanphotos', 'all'], 'the four file choices that more than one tick on a profile comes to are kept');
    }
    eq([(await patch({ elimination: 'parking issues' })).data.property.elimination, (await patch({ elimination: 'Because' })).data.property.elimination, (await patch({ elimination: '' })).data.property.elimination], ['Parking Issues', 'Parking Issues', ''], 'the reason is one of the list (any capitals), anything else changes nothing, and it can be cleared');
    await patch({ elimination: 'Use Restrictions' });
    let pend = (await patch({ status: 'pending' })).data.property;
    eq([pend.status, pend.elimination, (await patch({ status: 'on hold' })).data.property.status], ['pending', '', 'pending'], 'Pending is a status of its own: it holds no reason, and a word that is not a status changes nothing');
    await patch({ status: 'non-affirmative', elimination: 'Use Restrictions' });
    eq([(await patch({ status: 'possible' })).data.property.elimination, (await patch({ status: 'non-affirmative' })).data.property.elimination], ['', ''], 'a property that comes back in loses its reason, and does not get it back by itself');
    eq((await api('PATCH', `${base}/properties/${pidOf('5700 Granite Pkwy')}`, { elimination: 'Market Mismatch' })).data.property.elimination, '', 'a property that is in holds no reason');

    // An address corrected by hand: the property remembers the ones it had, so a reply still finds it.
    {
      const made = (await api('POST', base + '/replies/apply', { source: { from: 'jane@cw.example', date: '2026-12-01T15:00:00Z' }, items: [{ create: { row: { address: '77 Alias Way', city: 'Plano', state: 'TX' }, was: 'Alias Tower' }, status: 'possible' }] })).data.results[0];
      const alias = made.property.pid;
      eq([made.created, made.property.row.address, made.property.meta.address.was, made.property.meta.address.src], [true, '77 Alias Way', ['Alias Tower'], 'edit'], 'a property saved under an address corrected on its card keeps the one the reply gave');
      const move = async address => (await api('PATCH', `${base}/properties/${alias}`, { row: { address } })).data.property;
      eq([(await move('79 Alias Way')).meta.address.was, (await move('77 alias way')).meta.address.was, (await move('77 Alias Way')).meta.address.was],
        [['Alias Tower', '77 Alias Way'], ['Alias Tower', '79 Alias Way'], ['Alias Tower', '79 Alias Way']], 'each correction adds the address it replaced; the one it has now is never among them');
      const { findRecord } = require('../api/src/shared/replymap');
      const all = (await api('GET', base + '/properties')).data.properties;
      eq([(findRecord(all, { address: 'Alias Tower' }) || {}).pid, (findRecord(all, { address: '79 Alias Way, Suite 2', zip: '75001' }) || {}).pid, findRecord(all, { address: 'Other Tower' })], [alias, alias, null],
        'the reader finds the property by an address it had before, and by no other');
      const other = (await api('PATCH', `${base}/properties/${alias}`, { row: { city: 'Frisco' } })).data.property;
      eq([other.row.city, other.meta.city.was, other.meta.address.was], ['Frisco', undefined, ['Alias Tower', '79 Alias Way']], 'only the address is remembered this way');
      eq((await api('DELETE', `${base}/properties/${alias}`)).status, 200, 'and the property is removed like any other added from a reply');
    }

    // The reply's attachments are kept with its reading, for the team: whoever has the email sends them.
    const flyer = fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf'));
    const png = Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), Buffer.alloc(40, 7)]);
    const upTo = (rid, buf, name, opts = {}) => api('POST', `${base}/replies/${rid}/files`, buf, Object.assign({ headers: { 'x-file-name': encodeURIComponent(name) } }, opts));
    const up = (buf, name, opts) => upTo(k.id, buf, name, opts);
    const blobsNow = async () => (await fetch(BASE + '/mock/blobs')).json();
    eq([r1.readId, r1.files], [k.id, []], 'reading a reply says which reading it was kept as, and which attachments are kept with it already');
    ok((await up(flyer, 'Flyer.pdf', { token: '' })).status === 401, 'keeping an attachment needs the sign-in');
    ok((await up(flyer, 'page.html')).status === 415 && (await up(flyer, 'run.exe')).status === 415, 'only documents and images are kept, nothing a browser would run');
    ok((await up(Buffer.from('<html><script>1</script></html>'), 'Flyer.pdf')).status === 415, 'a file that is not what its name says is refused');
    ok((await up(Buffer.alloc(20 * 1024 * 1024 + 1, 1), 'big.pdf')).status === 413, 'a file over 20 MB is refused');
    ok((await upTo('0123456789abcdef01234567', flyer, 'Flyer.pdf')).status === 404 && (await upTo('nosuchreading', flyer, 'Flyer.pdf')).status === 404, 'a reading that is not kept: 404');
    eq((await blobsNow()).length, 0, 'none of those stored anything');

    let f1 = await up(flyer, '../Granite Flyer (final).pdf');
    eq([f1.status, f1.data.file.name, f1.data.file.size, f1.data.file.by, f1.data.already, f1.data.files.length], [200, 'Granite Flyer (final).pdf', flyer.length, 'dev.user@tsgnational.com', false, 1], 'an attachment is kept with the reading, under a tidied name, with who sent it', f1.data);
    let stored = await blobsNow();
    eq([stored.length, stored[0].name, stored[0].size, stored[0].contentType], [1, `${pr}/replies.${k.id}/${f1.data.file.id}`, flyer.length, 'application/pdf'], 'its bytes are stored under the project, apart from any property\'s files');
    const dup = await up(flyer, 'Same again.pdf', { token: TEAMMATE });
    eq([dup.status, dup.data.already, dup.data.file.id, (await blobsNow()).length], [200, true, f1.data.file.id, 1], 'the same file sent twice is kept once');
    const f2 = await up(png, 'photo.png', { token: TEAMMATE });
    eq([f2.status, f2.data.files.map(x => x.name), f2.data.file.by], [200, ['Granite Flyer (final).pdf', 'photo.png'], 'second.user@tsgnational.com'], 'a second attachment is listed after the first');
    list = (await api('GET', base + '/replies', null, { token: TEAMMATE })).data.replies;
    eq(list.find(x => x.key === k.key).files.map(x => [x.id, x.name, x.size]), [[f1.data.file.id, 'Granite Flyer (final).pdf', flyer.length], [f2.data.file.id, 'photo.png', png.length]], 'a teammate is told which attachments are kept with the reading');
    ok(list.every(x => (x.files || []).every(y => y.hash === undefined && y.type === undefined)), 'and nothing about how they are stored');
    const dl = await fetch(`${BASE}${base}/replies/${k.id}/files/${f1.data.file.id}`, { headers: { 'X-TSG-Auth': TEAMMATE } });
    const got = Buffer.from(await dl.arrayBuffer());
    eq([dl.status, dl.headers.get('content-type'), /^attachment; filename="Granite Flyer \(final\)\.pdf"$/.test(dl.headers.get('content-disposition')), dl.headers.get('x-content-type-options'), got.equals(flyer)],
      [200, 'application/pdf', true, 'nosniff', true], 'the teammate downloads it: the same bytes, always as a download');
    eq([(await fetch(`${BASE}${base}/replies/${k.id}/files/${f1.data.file.id}`)).status, (await api('GET', `${base}/replies/${k.id}/files/zzzzzzzz`)).status, (await api('GET', `${base}/replies/0123456789abcdef01234567/files/${f1.data.file.id}`)).status],
      [401, 404, 404], 'a download needs the sign-in; a file or a reading that is not there: 404');
    for (let i = 0; i < 8; i++) await up(Buffer.concat([png, Buffer.from([i])]), `more ${i}.png`);
    const over = await up(Buffer.concat([png, Buffer.from('x')]), 'eleventh.png');
    eq([over.status, /up to 10/.test(over.data.error || ''), (await blobsNow()).length], [400, true, 10], 'a reading holds up to ten attachments; one more is refused and not stored', over.data);

    // A reading that is read again replaces the one kept, and keeps the attachments of the same email.
    const reread = (await api('POST', base + '/replies/read', { reply: reply({ bodyText: TEXT + '\nThanks.' }) }, { token: TEAMMATE })).data;
    list = (await api('GET', base + '/replies')).data.replies;
    eq([list.length, list.find(x => x.key === k.key).readBy, /Thanks\.$/.test(list.find(x => x.key === k.key).bodyText)], [2, 'second.user@tsgnational.com', true], 'reading a reply again replaces what was kept for it');
    eq([reread.readId, reread.files.length, list.find(x => x.key === k.key).files.length, (await blobsNow()).length], [k.id, 10, 10, 10], 'the attachments kept for that email stay with it, and the page is told so it does not send them again');
    // A later email in the thread is another email: its reading starts with no attachments.
    const later = (await api('POST', base + '/replies/read', { reply: reply({ receivedAt: '2026-12-05T10:00:00Z', bodyText: TEXT + '\nUpdate.' }) })).data;
    eq([later.readId, later.files, (await api('GET', base + '/replies')).data.replies.find(x => x.key === k.key).files, (await blobsNow()).length], [k.id, [], [], 0], 'when a later email replaces the reading, the earlier email\'s attachments go with it');
    eq((await up(flyer, 'Flyer.pdf')).status, 200, 'and the later email\'s own can be kept');
    // Deleting the project takes the readings and their attachments with it.
    await api('DELETE', '/api/projects/' + pr);
    eq([((await (await fetch(BASE + '/mock/tables')).json()).OutreachReplyReads || []).length, (await blobsNow()).length], [0, 0], 'deleting the project removes its kept readings and their attachments');
  }

  console.log('removing: an email from a collected project, and a property added by hand from the report');
  {
    await fetch(BASE + '/mock/reset');
    const threads = [
      { email: 'Jane@CW.example', name: 'Jane Smith', subject: 'RE: Availability at 5700 Granite Pkwy' },
      { email: 'omar@stream.example', name: 'Omar Reyes', subject: 'FW: 42 Lake Rd flyer' },
      { email: 'news@lists.example', name: 'Market News', subject: 'Plano office report' },
    ];
    const id = (await api('POST', '/api/projects', { name: 'Plano search', drafts: threads, collect: { since: '2026-11-01T06:00:00Z' } })).data.id;
    const base = `/api/projects/${id}`;
    const kJane = 'jane@cw.example|availability at 5700 granite pkwy', kOmar = 'omar@stream.example|42 lake rd flyer', kNews = 'news@lists.example|plano office report';
    // What the project keeps for a thread: a completed mark and its time, a note, a follow-up log, a reading.
    await api('PATCH', base, { addCompleted: [kJane, kNews], completedAt: { [kJane]: '2026-12-01T15:00:00Z', [kNews]: '2026-12-02T15:00:00Z' },
      notes: { [kJane]: '6,167 SF', [kNews]: 'not ours' }, followups: { [kJane]: { done: true }, [kNews]: { done: true } } });
    const reading = key => api('POST', base + '/replies/read', { reply: { key, fromEmail: key.split('|')[0], fromName: 'X', receivedAt: '2026-12-02T15:00:00Z', subject: key.split('|')[1], bodyText: '5700 Granite Pkwy: Suite 300, 6,167 SF.', addresses: [], attachments: [] } });
    await reading(kJane); const newsRead = (await reading(kNews)).data;
    eq((await api('GET', base + '/replies')).data.replies.map(x => x.key).sort(), [kJane, kNews], 'two replies were read and their readings kept');
    const newsFile = await api('POST', `${base}/replies/${newsRead.readId}/files`, fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf')), { headers: { 'x-file-name': 'report.pdf' } });
    eq([newsFile.status, (await (await fetch(BASE + '/mock/blobs')).json()).length], [200, 1], 'one of them has an attachment kept with it');

    ok((await api('PATCH', base, { removeThreads: [kNews] }, { token: '' })).status === 401, 'taking an email out needs the sign-in');
    let r = await api('PATCH', base, { removeThreads: [kNews, 'nobody@x.example|never there'] });
    eq([r.status, r.data.removed, r.data.threadCount], [200, 1, 2], 'an email ticked by mistake is taken out of the project; a thread that is not in it changes nothing', r.data);
    let p = (await api('GET', base)).data.project;
    eq([p.drafts.map(d => d.email), p.completed, p.completedAt, p.notes, Object.keys(p.followups)], [['jane@cw.example', 'omar@stream.example'], [kJane], { [kJane]: '2026-12-01T15:00:00.000Z' }, { [kJane]: '6,167 SF' }, [kJane]],
      'its completed mark, note and follow-up log go with it; the other threads keep theirs', p);
    eq((await api('GET', base + '/replies')).data.replies.map(x => x.key), [kJane], 'so does the reading kept for it');
    eq((await (await fetch(BASE + '/mock/blobs')).json()).length, 0, 'and the attachment kept with that reading');
    eq((await api('GET', '/api/projects')).data.projects.find(x => x.id === id).draftCount, 2, 'the project\'s thread count follows');
    r = await api('PATCH', base, { addThreads: [threads[2]] });
    p = (await api('GET', base)).data.project;
    eq([r.data.added, p.drafts.length, p.completed, p.notes[kNews], p.followups[kNews]], [1, 3, [kJane], undefined, undefined], 'collected again, the thread comes back clean');
    r = await api('PATCH', base, { removeThreads: [kJane, kOmar, kNews] });
    eq([r.data.removed, r.data.threadCount, (await api('GET', base)).data.project.drafts], [3, 0, []], 'every email can be taken out; the project stays, with none');
    const sent = (await api('POST', '/api/projects', { name: 'Sent', subjects: ['s'], drafts: [{ email: 'a@b.example', name: 'A', subject: 's' }] })).data.id;
    r = await api('PATCH', `/api/projects/${sent}`, { removeThreads: ['a@b.example|s'] });
    ok(r.status === 400 && /collected from a mailbox/.test(r.data.error) && (await api('GET', `/api/projects/${sent}`)).data.project.drafts.length === 1, 'a project sent from the tool keeps the contacts it was sent to', r.data);

    // A property a person added is taken off the report; one that came with the list is not.
    await api('POST', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'manual' } },
      { row: { address: '42 Lake Rd' }, source: { kind: 'manual' } }] });
    await api('POST', base + '/replies/apply', { source: { from: 'jane@cw.example', date: '2026-12-02T10:00:00Z', name: 'Jane Smith' }, items: [
      { create: { row: { address: '5700 Granite Parkway', city: 'Plano' } }, data: { sf: '6,167 SF' }, status: 'affirmative' }] });
    let recs = (await api('GET', base + '/properties')).data.properties;
    eq(recs.map(x => [x.row.address, x.source.kind]), [['5700 Granite Pkwy', 'manual'], ['42 Lake Rd', 'manual'], ['5700 Granite Parkway', 'reply']], 'the same building is on file twice: typed in, and added from a reply');
    const [typed, lake, dup] = recs.map(x => x.pid);
    const flyer = fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf'));
    const keep = (project, pid, name) => api('POST', `/api/projects/${project}/properties/${pid}/files`, flyer, { headers: { 'x-file-name': name } });
    await keep(id, dup, 'dup-flyer.pdf'); await keep(id, typed, 'kept-flyer.pdf');
    const mail = { fromName: 'Jane', fromEmail: 'jane@cw.example', subject: 's', receivedAt: '2026-12-02T10:00:00Z', text: 'Yes, 6,167 SF.' };
    await api('PUT', base + '/emails', { emails: [Object.assign({ pid: dup }, mail), Object.assign({ pid: typed }, mail)] });
    const blobs = async () => (await (await fetch(BASE + '/mock/blobs')).json()).map(b => b.name.split('/')[1]).sort();
    eq(await blobs(), [dup, typed].sort(), 'each holds a file');

    ok((await api('DELETE', `${base}/properties/${dup}`, null, { token: '' })).status === 401, 'removing a property needs the sign-in');
    ok((await api('DELETE', `${base}/properties/nosuchproperty`)).status === 404 && (await api('DELETE', `/api/projects/0000000000000-zzzz/properties/${dup}`)).status === 404, 'an unknown property or project: 404');
    r = await api('DELETE', `${base}/properties/${dup}`, null, { token: TEAMMATE });
    eq([r.status, r.data.removed, r.data.propertyCount], [200, dup, 2], 'a duplicate added from a reply is removed, by anyone on the team', r.data);
    recs = (await api('GET', base + '/properties')).data.properties;
    eq([recs.map(x => x.row.address), await blobs(), (await api('GET', base + '/emails')).data.emails.map(e => e.pid), (await api('GET', '/api/projects')).data.projects.find(x => x.id === id).propertyCount],
      [['5700 Granite Pkwy', '42 Lake Rd'], [typed], [typed], 2], 'its file and the reply email kept for it go with it; the other properties, their files and emails stay, and the count follows');
    ok((await api('DELETE', `${base}/properties/${dup}`)).status === 404 && (await api('PATCH', `${base}/properties/${dup}`, { status: 'possible' })).status === 404, 'and it is gone');
    r = await api('DELETE', `${base}/properties/${lake}`);
    eq([r.status, r.data.propertyCount], [200, 1], 'a property typed into the list is removed the same way');
    r = await api('POST', base + '/properties', { properties: [{ row: { address: '42 Lake Rd' }, source: { kind: 'manual' } }] });
    eq([r.data.added, r.data.propertyCount], [1, 2], 'and can be added again');

    await api('PUT', `/api/projects/${sent}/properties`, { properties: [{ row: { address: '1 Main St' }, source: { kind: 'layout' } }, { row: { address: '9 Typed St' }, source: { kind: 'manual' } }] });
    const [listed, byHand] = (await api('GET', `/api/projects/${sent}/properties`)).data.properties.map(x => x.pid);
    r = await api('DELETE', `/api/projects/${sent}/properties/${listed}`);
    ok(r.status === 400 && /came with the list/.test(r.data.error) && (await api('GET', `/api/projects/${sent}/properties`)).data.properties.length === 2, 'a property that came with the project\'s list stays on the report', r.data);
    r = await api('DELETE', `/api/projects/${sent}/properties/${byHand}`);
    eq([r.status, r.data.propertyCount, (await api('GET', `/api/projects/${sent}/properties`)).data.properties.map(x => x.row.address)], [200, 1, ['1 Main St']], 'a row added by hand to that list can be removed');
  }

  console.log('a property taken off a reply, and put back');
  {
    await fetch(BASE + '/mock/reset');
    const id = (await api('POST', '/api/projects', { name: 'Spokane search', collect: { since: '2026-11-01T06:00:00Z' }, drafts: [
      { email: 'tim@kh.example', name: 'Tim Kestell', subject: '1005 N Pines Rd' }, { email: 'andy@nai.example', name: 'Andy Butler', subject: '424 S Sullivan Rd' }] })).data.id;
    const base = `/api/projects/${id}`;
    const kTim = 'tim@kh.example|1005 n pines rd', kAndy = 'andy@nai.example|424 s sullivan rd';
    await api('POST', base + '/properties', { properties: [{ row: { address: '1005 N Pines Rd' }, source: { kind: 'manual' } }, { row: { address: '424 S Sullivan Rd' }, source: { kind: 'manual' } }] });
    eq((await api('GET', base)).data.project.offReply, {}, 'a project starts with nothing taken off its replies');
    ok((await api('PATCH', base, { takeOff: [{ key: kTim, address: '424 S Sullivan Rd' }] }, { token: '' })).status === 401, 'taking a property off a reply needs the sign-in');
    let r = await api('PATCH', base, { takeOff: [{ key: kTim, address: '424 S Sullivan Rd' }, { key: kTim, address: '424 s. sullivan rd' }, { key: kTim, address: '' }, { key: '', address: '1 Main St' }] });
    eq([r.status, r.data.offReply], [200, { [kTim]: ['424 S Sullivan Rd'] }], 'a property another broker handles is taken off a reply: kept by reply, once however it is spelled', r.data);
    r = await api('PATCH', base, { takeOff: [{ key: kTim, address: '424 S Sullivan' }, { key: kAndy, address: '1005 N Pines Rd' }] }, { token: TEAMMATE });
    eq(r.data.offReply, { [kTim]: ['424 S Sullivan Rd', '424 S Sullivan'], [kAndy]: ['1005 N Pines Rd'] }, 'each reply keeps its own, and anyone on the team can do it');
    eq([(await api('GET', base)).data.project.offReply, (await api('GET', base + '/properties')).data.properties.map(x => x.row.address)],
      [{ [kTim]: ['424 S Sullivan Rd', '424 S Sullivan'], [kAndy]: ['1005 N Pines Rd'] }, ['1005 N Pines Rd', '424 S Sullivan Rd']], 'the project hands it back, and the Project Report is not touched');
    r = await api('PATCH', base, { putBack: [{ key: kTim, address: '424 s sullivan RD' }, { key: kTim, address: 'never taken off' }] });
    eq(r.data.offReply, { [kTim]: ['424 S Sullivan'], [kAndy]: ['1005 N Pines Rd'] }, 'put back, it is on the reply again; one that was never taken off changes nothing');
    r = await api('PATCH', base, { putBack: [{ key: kAndy, address: '1005 N Pines Rd' }], takeOff: [{ key: kAndy, address: '9 Other St' }] });
    eq(r.data.offReply[kAndy], ['9 Other St'], 'one call can take one off and put another back');
    r = await api('PATCH', base, { removeThreads: [kTim] });
    eq([r.data.removed, (await api('GET', base)).data.project.offReply], [1, { [kAndy]: ['9 Other St'] }], 'an email taken out of the project takes its list with it');
    r = await api('PATCH', base, {});
    ok(r.status === 400 && /takeOff, putBack, removeReplies, restoreReplies, outreachCompletedAt or claim/.test(r.data.error), 'an empty update still says what can be sent', r.data);
  }

  console.log('the layout the Market Survey tool reads');
  {
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Hand-off', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    await api('PUT', `/api/projects/${pr}/properties`, { properties: [
      { row: { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' },
        data: { sf: '6,167 SF', rate: '$38.00 + NNN', notes: 'Corner suite.' }, source: { kind: 'layout' } },
      { row: { address: '1 Main St' }, source: { kind: 'layout' } }] });
    const recs = (await api('GET', `/api/projects/${pr}/properties`)).data.properties;
    await api('PATCH', `/api/projects/${pr}/properties/${recs[0].pid}`, { status: 'affirmative' });
    const kept = (await api('POST', `/api/projects/${pr}/properties/${recs[0].pid}/files`, fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf')), { headers: { 'x-file-name': 'flyer.pdf' } })).data.file;
    const stored = await (await fetch(BASE + '/mock/tables')).json();
    const proj = (stored.OutreachProjects || []).find(e => e.rowKey === pr) || {};
    eq([proj.partitionKey, /^[0-9]{13}-[a-z0-9]{1,12}$/.test(pr), proj.name, proj.owner, /^\d{4}-\d\d-\d\dT/.test(proj.createdAt || ''), proj.propertyCount], ['project', true, 'Hand-off', 'dev.user@tsgnational.com', true, 2],
      'a project is one row of OutreachProjects: partition "project", its id, name, owner, createdAt, propertyCount');
    const rows = (stored.OutreachProperties || []).filter(e => e.partitionKey === pr).sort((a, b) => a.order - b.order);
    const e = rows[0] || {};
    eq([rows.length, e.rowKey, /^[A-Za-z0-9_-]{6,40}$/.test(e.rowKey || ''), rows.map(x => x.order)], [2, recs[0].pid, true, [1, 2]], 'a property is one row of OutreachProperties: the project id, its own id, and its place in the list');
    eq(JSON.parse(e.rowJson), { address: '5700 Granite Pkwy', propertyName: 'Granite Park Three', leasingCompany: 'Cushman & Wakefield', firstName: 'Jane', lastName: 'Smith', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' },
      'rowJson holds the nine columns under these names');
    eq(JSON.parse(e.dataJson), { sf: '6,167 SF', rate: '$38.00 + NNN', notes: 'Corner suite.' }, 'dataJson holds the rest under the survey tool\'s field keys');
    eq([e.status, rows[1].status], ['affirmative', ''], 'status is a plain word, or empty');
    const files = JSON.parse(e.filesJson);
    eq([files.length, files[0].id, files[0].name, files[0].type, files[0].size > 0], [1, kept.id, 'flyer.pdf', 'application/pdf', true], 'filesJson lists each file with its id, name, type and size');
    eq((await (await fetch(BASE + '/mock/blobs')).json()).map(b => b.name), [`${pr}/${e.rowKey}/${kept.id}`], 'a file\'s bytes are at {projectId}/{propertyId}/{fileId}');
    // the building's photo: the survey tool takes a picture whose label is exactly this for the photo on the property's card
    await api('PATCH', `/api/projects/${pr}/properties/${recs[0].pid}/files/${kept.id}`, { label: 'Building Photo' });
    const named = JSON.parse(((await (await fetch(BASE + '/mock/tables')).json()).OutreachProperties || []).find(x => x.partitionKey === pr && x.rowKey === recs[0].pid).filesJson);
    eq(named[0].label, 'Building Photo', 'filesJson gives what a file is listed as under `label`; a building\'s photo is "Building Photo"');
    const page = fs.readFileSync(path.join(__dirname, '..', 'src', 'index.html'), 'utf8');
    ok(/const PHOTO_LABEL = 'Building Photo';/.test(page) && /<option value="Building Photo">/.test(page), 'and the page lists a photo under that name');
  }

  console.log('a project is named from its details: one project to a name, and the details kept with it');
  {
    await fetch(BASE + '/mock/reset');
    const draft = [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }];
    const details = { template: null, title: 'Market Survey', market: 'Dallas, TX', client: 'Kelly Services', size: '5,000 - 8,000 SF', brokers: [{ name: 'Alex Lead' }], current: '100 Main St, Dallas, TX' };
    const first = await api('POST', '/api/projects', { name: 'Kelly Services | Dallas, TX | Market Survey', subjects: ['s'], drafts: draft, survey: details });
    eq([first.status, !!first.data.id], [200, true], 'a project named from its details is saved');
    const kept = (await api('GET', `/api/projects/${first.data.id}`)).data.project.survey;
    eq([kept.client, kept.market, kept.title, kept.size, kept.brokers.map(b => b.name), kept.current], ['Kelly Services', 'Dallas, TX', 'Market Survey', '5,000 - 8,000 SF', ['Alex Lead'], '100 Main St, Dallas, TX'],
      'its details are kept with it, the client\'s current location among them');
    const again = await api('POST', '/api/projects', { name: 'kelly services |  dallas, tx | market survey', subjects: ['s'], drafts: draft });
    eq([again.status, again.data.ok, /already saved/.test(again.data.error || ''), again.data.duplicate && again.data.duplicate.id], [409, false, true, first.data.id],
      'a second project under the same name is refused, capitals and spacing aside, and the answer names the one saved');
    eq(((await (await fetch(BASE + '/mock/tables')).json()).OutreachProjects || []).length, 1, 'and nothing is saved for it');
    const other = await api('POST', '/api/projects', { name: 'Kelly Services | Plano, TX | Market Survey', subjects: ['s'], drafts: draft });
    eq(other.status, 200, 'another market is another project');
    const put = await api('PUT', `/api/projects/${first.data.id}`, { name: 'Kelly Services | Dallas, TX | Market Survey', subjects: ['s'], drafts: draft });
    eq(put.status, 200, 'saving a project again under its own name is not a second project');
    const none = (await api('POST', '/api/projects', { name: 'No current', subjects: ['s'], drafts: draft, survey: Object.assign({}, details, { current: '' }) })).data.id;
    ok(!('current' in (await api('GET', `/api/projects/${none}`)).data.project.survey), 'a project with no current location given keeps none');
  }

  console.log('the suite, the space and its rate: one form for this tool and the Market Survey tool');
  {
    const { alignSuites, foldSuite, nameAlone, sizeForSuite, alignData } = require('../api/src/shared/suites');
    const { tidySize } = require('../api/src/shared/mapping');
    const { missingFor } = require('../api/src/shared/followup');
    // Every size is written one way, however the landlord wrote it: the survey reads "1,200 SF" and nothing else.
    eq(['1200', '1,200 sq. ft.', '940 sq.ft.', '2,590 RSF', '1,200 square feet', '1200sf', '2,000 S.F.', '5,100 SF'].map(tidySize),
      ['1,200 SF', '1,200 SF', '940 SF', '2,590 SF', '1,200 SF', '1,200 SF', '2,000 SF', '5,100 SF'], 'a size is written "1,200 SF" whether it came as a number, sq. ft., square feet or RSF');
    eq(['1,000-5,000', '1,000 to 5,000 sq ft', '±2,000 sq ft', '2,000 sf divisible', '2.5 AC', '2.5', 'Entire floor'].map(tidySize),
      ['1,000 - 5,000 SF', '1,000 - 5,000 SF', '±2,000 SF', '2,000 SF divisible', '2.5 AC', '2.5', 'Entire floor'], 'a range is written the same way; anything else said with a size is kept, and what is not square feet is left alone');
    // The suite belongs to the size: the survey fills its Suite / Floor box from that value alone.
    eq([foldSuite({ sf: '940 SF', suite: '502' }), foldSuite({ sf: 'Suite 502 | 940 SF', suite: 'Ste. 502' }), foldSuite({ sf: '4,000 SF', suite: '5th Floor' })],
      [{ sf: 'Suite 502 | 940 SF', suite: '' }, { sf: 'Suite 502 | 940 SF', suite: '' }, { sf: '5th Floor | 4,000 SF', suite: '' }], 'a suite kept apart from its size is written with it, once');
    eq([foldSuite({ sf: 'Suite 100 | 940 SF', suite: '502' }), foldSuite({ sf: 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', suite: '100' })],
      [{ sf: 'Suite 100 | 940 SF', suite: '502' }, { sf: 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF', suite: '100' }], 'with another suite\'s size, or several sizes, both are left as they are');
    // A suite with no size yet is still a space: kept apart, it never reached a survey.
    eq([foldSuite({ sf: '', suite: '502' }), foldSuite({ sf: '', suite: 'suite 500' }), foldSuite({ sf: '', suite: '5th Floor' }), foldSuite({ sf: '', suite: 'Suite' })],
      [{ sf: 'Suite 502 |', suite: '' }, { sf: 'Suite 500 |', suite: '' }, { sf: '5th Floor |', suite: '' }, { sf: '', suite: 'Suite' }],
      'a suite with no size is written as a space whose size is still to come, "suite 500" as "Suite 500"; the word alone names no suite');
    eq(['suite 500', 'Ste. 210', '#500', '5th Floor', 'Unit B', 'Suite 500 | 2,000 SF', '500', '2,000 SF', 'Entire floor', 'Space available', 'Floor plan'].map(nameAlone),
      ['Suite 500 |', 'Ste. 210 |', '#500 |', '5th Floor |', 'Unit B |', 'Suite 500 | 2,000 SF', '500', '2,000 SF', 'Entire floor', 'Space available', 'Floor plan'],
      'a suite or floor written where a size goes is the suite, its size still to come; a figure is a size, and other words are left as they are');
    eq([sizeForSuite('Suite 300 |', '1,850 SF'), sizeForSuite('Suite 300 |', 'Suite 400 | 900 SF'), sizeForSuite('Suite 300 | 1,000 SF', '1,850 SF'), sizeForSuite('Suite 300 |\nSuite 400 |', '1,850 SF'), sizeForSuite('', '1,850 SF')],
      ['Suite 300 | 1,850 SF', 'Suite 400 | 900 SF', '1,850 SF', '1,850 SF', '1,850 SF'], 'a size given where one suite was waiting for its size is that suite\'s; anything else is taken as given');
    { const d = { sf: 'suite 500', rate: '$30.00 + NNN' }; alignData(d); eq(d, { sf: 'Suite 500 |', rate: '$30.00 + NNN' }, 'what is saved is put in that form, the rate left as it is'); }
    const al = (sf, rate) => { const o = alignSuites({ sf, rate }); return [o.sf, o.rate]; };
    const TWO = 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF';
    eq(al(TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'), [TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], 'a rate already a line per suite, in the suites\' order, is left as it is');
    eq(al(TWO + '\nSuite 400 | 5,100 SF', 'Suite 400 | $29.50 + NNN\nSuite 100 | $32.00 + NNN'), [TWO + '\nSuite 400 | 5,100 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | —\nSuite 400 | $29.50 + NNN'],
      'rates given in another order, or for some suites only, are put under their suites in the suites\' order, with a dash where a suite has none (the survey reads the lines by their place)');
    eq(al(TWO, 'Suite 250 | $30.00 + NNN'), [TWO, 'Suite 100 | —\nSuite 250 | $30.00 + NNN'], 'one rate that names its suite is that suite\'s alone, not the rate of them all');
    eq(al(TWO, '100 | $32.00\nSte. 250 | $30.00'), [TWO, 'Suite 100 | $32.00\nSuite 250 | $30.00'], '"100" and "Ste. 250" are Suite 100 and Suite 250');
    eq(al(TWO, '$28.00 + NNN'), [TWO, '$28.00 + NNN'], 'one rate for every suite stays one figure');
    eq(al('Suite 100 | 2,000 SF | $32.00 NNN\nSuite 250 | 3,500 SF | $30.00/SF NNN', ''), [TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], 'a rate written on a size line is moved to the rate: the space holds the suite and its size only');
    eq(al('2,000 SF at $32.00/SF NNN', ''), ['2,000 SF', '$32.00 + NNN'], 'the same for one space');
    eq(al('5,000 SF | $1,250,000', ''), ['5,000 SF | $1,250,000', ''], 'a price on a size line is not a rate, and is left where it is');
    eq(al('1st Floor | 15,000-41,807 SF', '$24.00 MG'), ['1st Floor | 15,000-41,807 SF', '$24.00 MG'], 'one space and one rate are left as they are');

    // What is saved is in that form, however it arrives.
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Spaces', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    await api('PUT', `/api/projects/${pr}/properties`, { properties: [
      { row: { address: '5700 Granite Pkwy' }, data: { sf: 'Suite 100 | 2,000 SF | $32.00 NNN\nSuite 250 | 3,500 SF | $30.00 NNN' }, source: { kind: 'ai' } },
      { row: { address: '1 Main St' }, data: { sf: TWO + '\nSuite 400 | 5,100 SF', rate: 'Suite 400 | $29.50 + NNN\nSuite 100 | $32.00 + NNN' }, source: { kind: 'ai' } },
      { row: { address: '9 Elm St' }, data: { sf: '940 SF', suite: '502' }, source: { kind: 'ai' } },
      { row: { address: '12 Oak St' }, data: { suite: '300' }, source: { kind: 'ai' } }] });
    let recs = (await api('GET', `/api/projects/${pr}/properties`)).data.properties;
    eq(recs.slice(0, 2).map(r => [r.data.sf, r.data.rate]), [[TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], [TWO + '\nSuite 400 | 5,100 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | —\nSuite 400 | $29.50 + NNN']],
      'a list saved with a rate on its size lines, or with its rates out of order, is stored with the size in the space and a rate line per suite');
    eq([recs[2].data, recs[3].data], [{ sf: 'Suite 502 | 940 SF' }, { sf: 'Suite 300 |' }], 'a list saved with the suite apart from its size is stored with the two together; a suite with no size is stored as a space whose size is still to come, where the survey reads it');
    let p = (await api('PATCH', `/api/projects/${pr}/properties/${recs[0].pid}`, { data: { rate: 'Suite 250 | $31.00 NNN\nSuite 100 | $33.00 NNN' } })).data.property;
    eq(p.data.rate, 'Suite 100 | $33.00 + NNN\nSuite 250 | $31.00 + NNN', 'a rate corrected by hand is kept in the suites\' order');
    p = (await api('PATCH', `/api/projects/${pr}/properties/${recs[0].pid}`, { data: { sf: 'Suite 250 | 3500 sq ft\nSuite 100 | 2,000 RSF' } })).data.property;
    eq([p.data.sf, p.data.rate, p.meta.rate.src], ['Suite 250 | 3,500 SF\nSuite 100 | 2,000 SF', 'Suite 250 | $31.00 + NNN\nSuite 100 | $33.00 + NNN', 'edit'], 'sizes typed by hand are written the one way, and when the suites are put in another order the rate lines follow them');
    p = (await api('PATCH', `/api/projects/${pr}/properties/${recs[3].pid}`, { data: { sf: '1,850 square feet' } })).data.property;
    eq([p.data, p.meta.sf.src], [{ sf: 'Suite 300 | 1,850 SF' }, 'edit'], 'a size given to a property that held only its suite is written with that suite');
    let r = await api('POST', `/api/projects/${pr}/replies/apply`, { source: { from: 'jane@cw.example', date: '2026-12-02T15:00:00Z' }, items: [
      { pid: recs[1].pid, data: { rate: 'Suite 250 | $30.00 NNN\nSuite 100 | $32.50 NNN' } },
      { create: { row: { address: '77 Pine St' } }, data: { sf: '2,590 RSF', suite: '210', rate: '$24.00 NNN' } }] });
    eq(r.data.results[0].property.data.rate, 'Suite 100 | $32.50 + NNN\nSuite 250 | $30.00 + NNN\nSuite 400 | —', 'a rate added from a reply is stored under the suites on file, in their order');
    eq(r.data.results[1].property.data, { sf: 'Suite 210 | 2,590 SF', rate: '$24.00 + NNN' }, 'a size and a suite saved from a reply are stored together, the size written the one way');
    // The follow-up that asks for the suite number counts a suite written with its size.
    const ask = [{ text: 'Suite number', keys: ['suite'], high: false }];
    eq([missingFor(ask, { data: { sf: 'Suite 210 | 2,590 SF' } }, [], true).length, missingFor(ask, { data: { sf: '2,590 SF' } }, [], true).length, missingFor(ask, { data: { suite: '210' } }, [], true).length], [0, 1, 0],
      'a follow-up does not ask for a suite that is written with its size');
    // A suite still waiting for its size answers "which suite", not "how large".
    const askSize = [{ text: 'Square footage', keys: ['sf'], high: true }];
    eq([missingFor(askSize, { data: { sf: 'Suite 210 |' } }, [], true).length, missingFor(ask, { data: { sf: 'Suite 210 |' } }, [], true).length, missingFor(askSize, { data: { sf: 'Suite 210 |' } }, ['sf'], true).length, missingFor(askSize, { data: { sf: 'Suite 210 | 2,590 SF' } }, [], true).length],
      [1, 0, 0, 0], 'a suite written with no size yet gives the suite, and the square footage is still asked for until a reply gives it');
  }

  console.log('Home: a project\'s numbers from what is saved with it, and Outreach completed');
  {
    await fetch(BASE + '/mock/reset');
    // The numbers themselves, worked out from rows as they are stored (no server, so "now" can be any day).
    const { summarize } = require('../api/src/shared/dashboard');
    const hash = key => require('crypto').createHash('sha1').update(String(key)).digest('hex').slice(0, 14);
    const drafts = [{ email: 'A@x.example', name: 'Ann', subject: '1 Elm St' }, { email: 'b@x.example', name: 'Bo', subject: '2 Oak Ave' }, { email: 'c@x.example', name: 'Cy', subject: '3 Pine Rd' },
      { email: 'a@x.example', name: 'Ann', subject: 'RE: 1 Elm St' }, { email: '', subject: 'no address' }];
    const row = over => Object.assign({ rowKey: 'p1', createdAt: '2026-12-07T15:00:00Z', draftsJson: JSON.stringify(drafts) }, over);   // sent on a Monday
    const recs = [{ pid: 'e1', status: 'affirmative', email: 'a@x.example', company: 'Elm Realty' }, { pid: 'e2', status: 'possible', email: 'a@x.example', company: 'Elm Realty' },
      { pid: 'o1', status: 'non-affirmative', email: 'b@x.example', company: 'Oak Partners' }, { pid: 'p1', status: '', email: 'c@x.example', company: 'Pine Co' }];
    const annReply = { key: 'a@x.example|1 elm st - available suites', fromEmail: 'A@x.example', fromName: 'Ann Lee', subject: 'RE: 1 Elm St - available suites', receivedAt: '2026-12-08T14:00:00Z' };
    const at = (iso, offset) => ({ now: Date.parse(iso), offset: offset === undefined ? 360 : offset });      // 360: Central time
    eq([summarize(row({ notesJson: JSON.stringify({ 'b@x.example|2 oak ave': 'called' }) }), recs, [], at('2026-12-07T22:00:00Z')).replied,
      summarize(row({ notesMovedJson: JSON.stringify(['b@x.example|2 oak ave']) }), recs, [], at('2026-12-07T22:00:00Z')).replied, summarize(row(), recs, [], at('2026-12-07T22:00:00Z')).replied], [1, 1, 0],
      'a contact whose reply had a note counts as heard from, and still does once the note is moved to the property\'s Notes');
    let s = summarize(row(), recs, [], at('2026-12-07T22:00:00Z'));
    eq([s.landlords, s.replied, s.toReview, s.followupsDue, s.status, s.properties, s.latestReplyAt, s.replies],
      [3, 0, 0, 0, { affirmative: 1, possible: 1, pending: 0, nonAffirmative: 1, none: 1 }, 4, '', []], 'a landlord is one email and subject; on the day it is sent nothing is due, and the properties are counted by status');
    eq(summarize(row(), recs.concat({ pid: 'q1', status: 'pending', email: 'c@x.example', company: 'Pine Co' }), [], at('2026-12-07T22:00:00Z')).status,
      { affirmative: 1, possible: 1, pending: 1, nonAffirmative: 1, none: 1 }, 'a Pending property is counted on its own');
    eq([summarize(row(), recs, [], at('2026-12-08T16:00:00Z')).followupsDue, summarize(row(), recs, [], at('2026-12-12T16:00:00Z')).followupsDue, summarize(row(), recs, [], at('2026-12-08T03:00:00Z')).followupsDue],
      [3, 0, 0], 'follow-ups are due from the next business day, never on a weekend, and the day is the person\'s own (9pm Monday in Dallas is Tuesday in UTC)');
    eq([summarize(row({ createdAt: '2026-12-24T15:00:00Z' }), recs, [], at('2026-12-25T16:00:00Z')).followupsDue, summarize(row({ createdAt: '2026-12-24T15:00:00Z' }), recs, [], at('2026-12-28T16:00:00Z')).followupsDue],
      [0, 3], 'a holiday is not a business day');
    s = summarize(row({ completedJson: JSON.stringify(['b@x.example|2 oak ave']), completedAtJson: JSON.stringify({ [hash('b@x.example|2 oak ave')]: '2026-12-08T15:00:00Z' }) }), recs, [annReply], at('2026-12-09T16:00:00Z'));
    eq([s.replied, s.toReview, s.followupsDue, s.latestReplyAt, s.replies], [2, 1, 1, '2026-12-08T15:00:00.000Z', [{ key: annReply.key, from: 'Ann Lee', company: 'Elm Realty', status: 'affirmative', at: '2026-12-08T14:00:00.000Z' }]],
      'a reply kept with the project counts as replied and is still to review; one marked completed is replied and done; the landlord with neither is due a follow-up');
    s = summarize(row({ completedJson: JSON.stringify(['b@x.example|2 oak ave']), completedAtJson: JSON.stringify({ [hash('b@x.example|2 oak ave')]: '2026-12-08T15:00:00Z' }) }), recs,
      [{ key: 'b@x.example|2 oak ave', fromEmail: 'b@x.example', receivedAt: '2026-12-09T10:00:00Z' }], at('2026-12-09T16:00:00Z'));
    eq([s.replied, s.toReview], [1, 1], 'a reply that came after its thread was marked completed is to review again');
    const log = over => JSON.stringify({ 'c@x.example|3 pine rd': over });
    const due = (entry, now) => summarize(row({ followupsJson: log(entry), notesJson: JSON.stringify({ 'a@x.example|1 elm st': 'called back' }), completedJson: JSON.stringify(['b@x.example|2 oak ave']) }), recs, [], at(now || '2026-12-10T16:00:00Z'));
    eq([due({}).replied, due({}).followupsDue, due({ sent: [{ n: 1, at: '2026-12-09T15:00:00Z' }] }).followupsDue, due({ sent: [{ n: 1, at: '2026-12-10T15:00:00Z' }] }).followupsDue,
      due({ sent: [{ n: 1, at: '2026-12-08T15:00:00Z' }, { n: 2, at: '2026-12-09T15:00:00Z' }] }).followupsDue, due({ done: true }).followupsDue, due({ call: { note: 'left a message' } }).followupsDue],
      [2, 1, 1, 0, 0, 0, 0], 'a note counts as a reply on file; a follow-up sent moves the next one to the business day after; after two, or once done or called, none is due');
    s = due({ sent: [{ n: 1, at: '2026-12-08T15:00:00Z', reply: '2026-12-09T09:00:00Z' }] });
    eq([s.replied, s.followupsDue], [3, 0], 'an answer to a follow-up, as the log has it, counts as a reply');
    s = summarize(row({ followupsJson: log({ read: { at: '2026-12-08T14:00:00Z', ooo: true } }) }), recs, [{ key: 'c@x.example|3 pine rd', fromEmail: 'c@x.example', receivedAt: '2026-12-08T14:00:00Z' }], at('2026-12-09T16:00:00Z'));
    eq([s.replied, s.replies.length, s.followupsDue], [0, 0, 3], 'an automatic reply (out of office) is not a reply');
    eq(summarize(row({ collected: true, createdAt: '2026-12-16T15:00:00Z', collectJson: JSON.stringify({ since: '2026-12-01T00:00:00Z' }) }), recs, [], at('2026-12-16T16:00:00Z')).followupsDue, 3,
      'a project made from the mailbox counts from when its emails went out, not from the day it was saved');
    eq((s = summarize({ rowKey: 'x', draftsJson: 'not json' }, null, null, at('2026-12-09T16:00:00Z'))) && [s.landlords, s.replied, s.properties], [0, 0, 0], 'a row that cannot be read gives zeros, not an error');

    // Through the API.
    const pr = (await api('POST', '/api/projects', { name: 'Home numbers', subjects: ['5700 Granite Pkwy, 1 Main St', '42 Lake Rd'],
      drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '5700 Granite Pkwy, 1 Main St' }, { email: 'other@x.example', name: 'Otto', subject: '42 Lake Rd' }],
      survey: { template: { owner: 'a1b2c3', id: 'tpl-office', name: 'Kelly Services | Market Survey', client: 'Kelly Services', industry: 'Office' }, market: 'Plano, TX' }, anonymous: { names: ['Kelly Services'] } })).data.id;
    const base = `/api/projects/${pr}`;
    await api('PUT', base + '/properties', { properties: [
      { row: { address: '5700 Granite Pkwy', leasingCompany: 'C&W', firstName: 'Jane', email: 'jane@cw.example', city: 'Plano', state: 'TX', zip: '75024' }, source: { kind: 'layout' } },
      { row: { address: '1 Main St', leasingCompany: 'C&W', firstName: 'Jane', email: 'jane@cw.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout' } },
      { row: { address: '42 Lake Rd', email: 'other@x.example', city: 'Frisco', state: 'TX', zip: '75034' }, source: { kind: 'layout' } }] });
    const props = (await api('GET', base + '/properties')).data.properties;
    await api('PATCH', `${base}/properties/${props[0].pid}`, { status: 'affirmative' });
    await api('PATCH', `${base}/properties/${props[1].pid}`, { status: 'non-affirmative' });
    const mine = async q => ((await api('GET', '/api/projects' + q)).data.projects || []).find(x => x.id === pr);
    let item = await mine('?summary=1&tz=360');
    eq([item.summary, item.outreachCompletedAt, item.anonymous, item.survey.industry, item.survey.market],
      [{ landlords: 2, replied: 0, toReview: 0, followupsDue: 0, status: { affirmative: 1, possible: 0, pending: 0, nonAffirmative: 1, none: 1 }, properties: 3, latestReplyAt: '', replies: [] }, '', true, 'office', 'Plano, TX'],
      'the list asked with ?summary=1 carries each active project\'s numbers, with its asset type, market and whether it is anonymous');
    ok(!('summary' in (await mine(''))) && (await api('GET', '/api/projects?summary=1', null, { token: '' })).status === 401, 'the plain list is as it was, without the numbers; the list needs the sign-in either way');
    const read = await api('POST', base + '/replies/read', { reply: { key: 'jane@cw.example|5700 granite pkwy, 1 main st', fromEmail: 'Jane@CW.example', fromName: 'Jane Smith', receivedAt: '2026-12-01T15:00:00Z',
      subject: 'RE: 5700 Granite Pkwy, 1 Main St', bodyText: '5700 Granite Pkwy: we have Suite 300 at 6,167 SF available at $38.00/SF NNN.', addresses: ['5700 Granite Pkwy', '1 Main St'] } });
    item = await mine('?summary=1&tz=nonsense&owner=dev.user@tsgnational.com');
    eq([read.status, item.summary.replied, item.summary.toReview, item.summary.latestReplyAt, item.summary.replies.map(r => [r.from, r.company, r.status, r.at])],
      [200, 1, 1, '2026-12-01T15:00:00.000Z', [['Jane Smith', 'C&W', 'affirmative', '2026-12-01T15:00:00.000Z']]], 'a reply read on Review Emails shows in the numbers: replied, to review, and among the latest replies');
    await api('PATCH', base, { addCompleted: ['jane@cw.example|5700 granite pkwy, 1 main st'], completedAt: { 'jane@cw.example|5700 granite pkwy, 1 main st': '2026-12-01T15:00:00Z' } });
    item = await mine('?summary=1');
    eq([item.summary.replied, item.summary.toReview], [1, 0], 'marked completed on Review Emails, the reply is no longer to review');
    ok(!(await mine('?summary=1&owner=second.user@tsgnational.com')), 'with ?owner= the numbers are worked out for that person\'s projects only');

    // Outreach completed: its own field, beside the reply keys marked completed.
    eq([(await api('PATCH', base, { outreachCompletedAt: true }, { token: '' })).status, (await api('PATCH', '/api/projects/0000000000000-zzzzzz', { outreachCompletedAt: true })).status], [401, 404], 'marking an outreach completed needs the sign-in and a project');
    let r = await api('PATCH', base, { outreachCompletedAt: true });
    const stamp = r.data.outreachCompletedAt;
    ok(r.status === 200 && r.data.ok && /^\d{4}-\d\d-\d\dT[\d:.]+Z$/.test(stamp || '') && Math.abs(Date.parse(stamp) - Date.now()) < 60000, 'Outreach completed saves the time in outreachCompletedAt', r.data);
    let got = (await api('GET', base)).data.project;
    const stored = () => fetch(BASE + '/mock/tables').then(x => x.json()).then(t => t.OutreachProjects.find(e => e.rowKey === pr));
    eq([got.outreachCompletedAt, got.completed, (await stored()).outreachCompletedBy, JSON.parse((await stored()).completedJson)], [stamp, ['jane@cw.example|5700 granite pkwy, 1 main st'], 'dev.user@tsgnational.com', ['jane@cw.example|5700 granite pkwy, 1 main st']],
      'the project carries it, with who marked it, and the reply keys in `completed` are untouched');
    item = await mine('?summary=1');
    eq([item.outreachCompletedAt, 'summary' in item], [stamp, false], 'the list shows the project as completed, and works out no numbers for it');
    eq((await api('PATCH', base, { outreachCompletedAt: true })).data.outreachCompletedAt, stamp, 'marking it again keeps the first time');
    await api('PATCH', base, { removeCompleted: ['jane@cw.example|5700 granite pkwy, 1 main st'] });
    eq([(await api('GET', base)).data.project.completed, (await api('GET', base)).data.project.outreachCompletedAt], [[], stamp], 'a reply taken off the completed list does not reopen the outreach');
    r = await api('PATCH', base, { outreachCompletedAt: null });
    item = await mine('?summary=1');
    eq([r.data.outreachCompletedAt, (await api('GET', base)).data.project.outreachCompletedAt, (await stored()).outreachCompletedBy, item.outreachCompletedAt, item.summary.toReview], ['', '', '', '', 1],
      'Move back to active clears the field, and the project has its numbers again');
    eq((await api('PATCH', base, {})).status, 400, 'a PATCH with nothing in it is still refused');
  }

  console.log('projects saved before sign-in was required');
  {
    // Before sign-in was required a project was saved with no owner, so "my projects" (?owner=) leaves it out.
    const make = async (name, token) => (await api('POST', '/api/projects', { name, subjects: ['1 Main St'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: '1 Main St' }] }, { token })).data.id;
    const old = await make('Saved before sign-in'), old2 = await make('Also saved before sign-in'), theirs = await make('A colleague\'s project', TEAMMATE), own = await make('Saved signed in');
    for (const id of [old, old2]) eq((await fetch(`${BASE}/mock/unown?id=${id}`)).status, 200, 'a project is made as one saved before sign-in');
    const me = 'dev.user@tsgnational.com';
    const ids = async (q, token) => ((await api('GET', '/api/projects' + q, null, { token })).data.projects || []).filter(x => [old, old2, theirs, own].includes(x.id));
    const names = list => list.map(x => x.name).sort();
    eq(names(await ids(`?owner=${me}`)), ['Saved signed in'], '?owner= alone lists the person\'s own projects, as before: a project with no owner is on nobody\'s list');
    let list = await ids(`?owner=${me}&unclaimed=1`);
    eq([names(list), names(list.filter(x => x.unclaimed)), list.every(x => x.claimed === false)], [['Also saved before sign-in', 'Saved before sign-in', 'Saved signed in'], ['Also saved before sign-in', 'Saved before sign-in'], true],
      '&unclaimed=1 lists the projects with no owner beside the person\'s own, each marked unclaimed; a colleague\'s project is not among them');
    eq(names(await ids('?owner=second.user@tsgnational.com&unclaimed=1', TEAMMATE)), ['A colleague\'s project', 'Also saved before sign-in', 'Saved before sign-in'], 'every person is offered the projects with no owner');
    eq(names((await ids('')).filter(x => x.unclaimed)), ['Also saved before sign-in', 'Saved before sign-in'], 'the whole team\'s list marks them too');
    list = await ids(`?summary=1&owner=${me}&unclaimed=1`);
    eq([list.filter(x => x.summary).map(x => x.name), list.length], [['Saved signed in'], 3], 'Home\'s numbers are worked out for the person\'s own projects, not for those with no owner listed beside them');
    ok((await ids('?summary=1')).every(x => x.summary), 'the whole team\'s list still has the numbers of every active project');
    ok((await api('GET', `/api/projects/${old}`)).data.project.name === 'Saved before sign-in', 'a project with no owner opens as any other');

    // Add to my projects.
    eq([(await api('PATCH', `/api/projects/${old}`, { claim: true }, { token: '' })).status, (await api('PATCH', '/api/projects/0000000000000-zzzzzz', { claim: true })).status], [401, 404], 'taking a project needs the sign-in and a project');
    let r = await api('PATCH', `/api/projects/${old}`, { claim: true });
    eq([r.status, r.data.ok, r.data.owner, r.data.claimed], [200, true, me, true], 'a project with no owner goes on the list of the person who takes it', r.data);
    const row = async id => (await (await fetch(BASE + '/mock/tables')).json()).OutreachProjects.find(e => e.rowKey === id);
    ok((await row(old)).owner === me && /^\d{4}-\d\d-\d\dT/.test((await row(old)).ownerClaimedAt) && JSON.parse((await row(old)).draftsJson).length === 1, 'the owner is kept with the project, with when it was taken; nothing else in it changes', await row(old));
    list = await ids(`?summary=1&owner=${me}&unclaimed=1`);
    eq([names(list.filter(x => !x.unclaimed)), list.find(x => x.id === old).claimed, !!list.find(x => x.id === old).summary], [['Saved before sign-in', 'Saved signed in'], true, true], 'it is among the person\'s own from then on, with its numbers');
    eq(names(await ids(`?owner=${me}`)), ['Saved before sign-in', 'Saved signed in'], 'and on the plain list of their own');
    eq(names(await ids('?owner=second.user@tsgnational.com&unclaimed=1', TEAMMATE)), ['A colleague\'s project', 'Also saved before sign-in'], 'a colleague is no longer offered it');
    eq((await api('PATCH', `/api/projects/${old}`, { claim: true })).status, 200, 'taking it again changes nothing');
    r = await api('PATCH', `/api/projects/${old}`, { claim: true }, { token: TEAMMATE });
    ok(r.status === 409 && /dev\.user@tsgnational\.com/.test(r.data.error) && (await row(old)).owner === me, 'a colleague cannot take a project that has an owner', r.data);
    r = await api('PATCH', `/api/projects/${own}`, { claim: true }, { token: TEAMMATE });
    ok(r.status === 409 && (await row(own)).owner === me, 'nor one that was saved signed in', r.data);

    // Not mine: only what was taken, by who took it.
    eq([(await api('PATCH', `/api/projects/${old}`, { claim: false }, { token: TEAMMATE })).status, (await row(old)).owner], [409, me], 'a colleague cannot take it off the person\'s list');
    eq([(await api('PATCH', `/api/projects/${own}`, { claim: false })).status, (await row(own)).owner], [400, me], 'a project saved under the person\'s own sign-in stays theirs');
    r = await api('PATCH', `/api/projects/${old}`, { claim: false });
    eq([r.status, r.data.owner, r.data.claimed, (await row(old)).owner, (await row(old)).ownerClaimedAt], [200, '', false, '', ''], 'the person who took a project can put it back');
    eq(names((await ids(`?owner=${me}&unclaimed=1`)).filter(x => x.unclaimed)), ['Also saved before sign-in', 'Saved before sign-in'], 'it is offered to everyone again');
    eq((await api('PATCH', `/api/projects/${old}`, { claim: false })).status, 200, 'putting back a project that has no owner changes nothing');
    // Taken together with another change, and by a colleague this time.
    r = await api('PATCH', `/api/projects/${old2}`, { claim: true, outreachCompletedAt: true }, { token: TEAMMATE });
    eq([r.status, r.data.owner, !!r.data.outreachCompletedAt, (await row(old2)).owner], [200, 'second.user@tsgnational.com', true, 'second.user@tsgnational.com'], 'a colleague takes the one that is theirs', r.data);
    eq((await api('PATCH', `/api/projects/${old}`, { claim: 'yes' })).status, 400, 'claim is true or false, nothing else');
  }

  console.log('the space and its rate: one form for this tool and the Market Survey tool');
  {
    const { alignSuites } = require('../api/src/shared/suites');
    const al = (sf, rate) => { const o = alignSuites({ sf, rate }); return [o.sf, o.rate]; };
    const TWO = 'Suite 100 | 2,000 SF\nSuite 250 | 3,500 SF';
    eq(al(TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'), [TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], 'a rate already a line per suite, in the suites\' order, is left as it is');
    eq(al(TWO + '\nSuite 400 | 5,100 SF', 'Suite 400 | $29.50 + NNN\nSuite 100 | $32.00 + NNN'), [TWO + '\nSuite 400 | 5,100 SF', 'Suite 100 | $32.00 + NNN\nSuite 250 | —\nSuite 400 | $29.50 + NNN'],
      'rates given in another order, or for some suites only, are put under their suites in the suites\' order, with a dash where a suite has none (the survey reads the lines by their place)');
    eq(al(TWO, '100 | $32.00\nSte. 250 | $30.00'), [TWO, 'Suite 100 | $32.00\nSuite 250 | $30.00'], '"100" and "Ste. 250" are Suite 100 and Suite 250');
    eq(al(TWO, '$32.00\n$30.00'), [TWO, 'Suite 100 | $32.00\nSuite 250 | $30.00'], 'rates that name no suite go by their place');
    eq(al(TWO, '$28.00 + NNN'), [TWO, '$28.00 + NNN'], 'one rate for every suite stays one figure');
    eq(al(TWO, 'Suite 100 | $32.00\nSuite 900 | $28.00'), [TWO, 'Suite 100 | $32.00\nSuite 250 | —\nSuite 900 | $28.00'], 'a rate for a suite the list does not have is kept, after the others');
    eq(al('Suite 100 | 2,000 SF | $32.00 NNN\nSuite 250 | 3,500 SF | $30.00/SF NNN', ''), [TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], 'a rate written on a size line is moved to the rate: SF Available holds the suite and its size only');
    eq(al('2,000 SF at $32.00/SF NNN', ''), ['2,000 SF', '$32.00 + NNN'], 'the same for one space');
    eq(al('Suite 100 | 2,000 SF | $32.00 NNN\nSuite 250 | 3,500 SF', 'Suite 100 | $33.00 + NNN\nSuite 250 | $30.00 + NNN'), [TWO, 'Suite 100 | $33.00 + NNN\nSuite 250 | $30.00 + NNN'], 'where the rate field has that suite\'s rate already, it stands');
    eq(al('5,000 SF | $1,250,000', ''), ['5,000 SF | $1,250,000', ''], 'a price on a size line is not a rate, and is left where it is');
    eq(al('1st Floor | 15,000-41,807 SF', '$24.00 MG'), ['1st Floor | 15,000-41,807 SF', '$24.00 MG'], 'one space and one rate are left as they are');
    eq(al('', 'Suite 100 | $32.00\nSuite 250 | $30.00'), ['', 'Suite 100 | $32.00\nSuite 250 | $30.00'], 'rates with no sizes on file are left as they are');

    // What is saved is in that form, however it arrives.
    await fetch(BASE + '/mock/reset');
    const pr = (await api('POST', '/api/projects', { name: 'Spaces', subjects: ['s'], drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 's' }] })).data.id;
    await api('PUT', `/api/projects/${pr}/properties`, { properties: [
      { row: { address: '5700 Granite Pkwy' }, data: { sf: 'Suite 100 | 2,000 SF | $32.00 NNN\nSuite 250 | 3,500 SF | $30.00 NNN' }, source: { kind: 'ai' } },
      { row: { address: '1 Main St' }, data: { sf: TWO + '\nSuite 400 | 5,100 SF', rate: 'Suite 400 | $29.50 NNN\nSuite 100 | $32.00 NNN' }, source: { kind: 'ai' } }] });
    let recs = (await api('GET', `/api/projects/${pr}/properties`)).data.properties;
    eq(recs.map(r => [r.data.sf, r.data.rate]), [[TWO, 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN'], [TWO + '\nSuite 400 | 5,100 SF', 'Suite 100 | $32.00 NNN\nSuite 250 | —\nSuite 400 | $29.50 NNN']],
      'a list saved with a rate on its size lines, or with its rates out of order, is stored with the size in Space / Square Footage and a rate line per suite');
    let p = (await api('PATCH', `/api/projects/${pr}/properties/${recs[0].pid}`, { data: { rate: 'Suite 250 | $31.00 NNN\nSuite 100 | $33.00 NNN' } })).data.property;
    eq(p.data.rate, 'Suite 100 | $33.00 + NNN\nSuite 250 | $31.00 + NNN', 'a rate corrected by hand is kept in the suites\' order');
    p = (await api('PATCH', `/api/projects/${pr}/properties/${recs[0].pid}`, { data: { sf: 'Suite 250 | 3,500 SF\nSuite 100 | 2,000 SF' } })).data.property;
    eq([p.data.sf, p.data.rate, p.meta.rate.src], ['Suite 250 | 3,500 SF\nSuite 100 | 2,000 SF', 'Suite 250 | $31.00 + NNN\nSuite 100 | $33.00 + NNN', 'edit'], 'when the suites are put in another order, the rate lines follow them');
    const r = await api('POST', `/api/projects/${pr}/replies/apply`, { source: { from: 'jane@cw.example', date: '2026-12-02T15:00:00Z' }, items: [{ pid: recs[1].pid, data: { rate: 'Suite 250 | $30.00 NNN\nSuite 100 | $32.50 NNN' } }] });
    eq(r.data.results[0].property.data.rate, 'Suite 100 | $32.50 + NNN\nSuite 250 | $30.00 + NNN\nSuite 400 | —', 'a rate added from a reply is stored under the suites on file, in their order');

    // What the reader hands to the card is in that form too.
    const { cleanReply } = require('../api/src/shared/replymap');
    const said = 'Suite 100 is 2,000 SF at $32.00 NNN and Suite 250 is 3,500 SF at $30.00 NNN.';
    const rec = { pid: 'p1', row: { address: '5700 Granite Pkwy' }, data: {}, meta: {} };
    const read = data => cleanReply({ properties: [{ known: 1, status: 'affirmative', status_quote: null, notes: [], data: data.map(d => ({ key: d[0], value: d[1], quote: said })) }], unassigned: [] }, { records: [rec], known: [rec], text: said }).entries[0].values.map(v => [v.key, v.value, v.state]);
    eq(read([['sf', 'Suite 100 | 2,000 SF | $32.00 NNN\nSuite 250 | 3,500 SF | $30.00 NNN']]), [['sf', TWO, 'new'], ['rate', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN', 'new']],
      'a reading that puts the rate on the size lines gives the card a size and a rate, each in its own field');
    eq(read([['sf', TWO], ['rate', 'Suite 250 | $30.00 NNN\nSuite 100 | $32.00 NNN']]), [['sf', TWO, 'new'], ['rate', 'Suite 100 | $32.00 + NNN\nSuite 250 | $30.00 + NNN', 'new']], 'and rates read in another order are under their suites');
  }

  console.log('An email that is not about the project: taken off its response report, and put back');
  {
    await fetch(BASE + '/mock/reset');
    const id = (await api('POST', '/api/projects', { name: 'Sent list', subjects: ['1 Main St'], drafts: [{ email: 'lee@cw.example', name: 'Lee Park', subject: '1 Main St' }] })).data.id;
    const base = `/api/projects/${id}`;
    const kOurs = 'lee@cw.example|1 main st', kOther = 'lee@cw.example|lunch on friday?';
    eq((await api('GET', base)).data.project.removedReplies, {}, 'a project starts with no email removed');
    // What the project keeps for the stray email: a note, a completed mark, a reading.
    await api('PATCH', base, { addCompleted: [kOther], completedAt: { [kOther]: '2026-12-03T15:00:00Z' }, notes: { [kOther]: 'not ours' } });
    await api('POST', base + '/replies/read', { reply: { key: kOther, fromEmail: 'lee@cw.example', fromName: 'Lee Park', receivedAt: '2026-12-03T15:00:00Z', subject: 'Lunch on Friday?', bodyText: 'Are you free on Friday?', addresses: [], attachments: [] } });
    const home = async () => (await api('GET', '/api/projects?summary=1&tz=360')).data.projects.find(x => x.id === id).summary;
    let h = await home();
    eq([h.landlords, h.replied, h.replies.map(x => x.key)], [1, 1, [kOther]], 'before: Home counts the stray email as the landlord\'s reply');

    ok((await api('PATCH', base, { removeReplies: [{ key: kOther }] }, { token: '' })).status === 401, 'taking an email off needs the sign-in');
    let r = await api('PATCH', base, { removeReplies: [{ key: kOther, fromEmail: 'Lee@CW.example', fromName: 'Lee Park', subject: 'Lunch on Friday?', receivedAt: '2026-12-03T15:00:00Z' }, { fromEmail: 'nokey@x.example' }] });
    const kept = r.data.removedReplies[kOther] || {};
    eq([r.status, Object.keys(r.data.removedReplies), kept.from, kept.name, kept.subject, kept.at, kept.by, /^\d{4}-\d\d-\d\dT/.test(kept.on || '')],
      [200, [kOther], 'lee@cw.example', 'Lee Park', 'Lunch on Friday?', '2026-12-03T15:00:00.000Z', 'dev.user@tsgnational.com', true],
      'the email is marked removed, with who it is from, its subject, and who removed it when; one with no key is ignored');
    const p = (await api('GET', base)).data.project;
    eq([Object.keys(p.removedReplies), p.completed, p.notes[kOther], (await api('GET', base + '/replies')).data.replies.map(x => x.key)], [[kOther], [kOther], 'not ours', [kOther]],
      'the project carries the mark; its note, its completed mark and its reading are kept for when it is put back');
    h = await home();
    eq([h.replied, h.toReview, h.replies], [0, 0, []], 'Home no longer counts it as a reply, or lists it');
    // Removing it again changes nothing (the first removal's name and time stay).
    r = await api('PATCH', base, { removeReplies: [{ key: kOther, fromName: 'Someone Else' }] });
    eq([r.data.removedReplies[kOther].name, r.data.removedReplies[kOther].on], ['Lee Park', kept.on], 'removing it twice keeps the first record');
    // The landlord's real reply is still counted.
    await api('PATCH', base, { notes: { [kOurs]: '6,000 SF' } });
    eq((await home()).replied, 1, 'a reply that is about the project still counts');

    r = await api('PATCH', base, { restoreReplies: [kOther, 'never@x.example|removed'] });
    eq([r.status, r.data.removedReplies], [200, {}], 'Put back clears the mark; a key that was never removed is ignored');
    h = await home();
    eq([h.replied, h.replies.map(x => x.key)], [1, [kOther]], 'and Home counts and lists it again');

    // Not for a project collected from a mailbox: that one has Remove from project (removeThreads).
    const col = (await api('POST', '/api/projects', { name: 'Collected', drafts: [{ email: 'jane@cw.example', name: 'Jane', subject: 'Tenant requirement' }], collect: { since: '2026-11-01T06:00:00Z' } })).data.id;
    r = await api('PATCH', `/api/projects/${col}`, { removeReplies: [{ key: 'jane@cw.example|tenant requirement' }] });
    ok(r.status === 400 && /collected from a mailbox/.test(r.data.error), 'a collected project is told to use its own removal', r.data);
    // A limit, so the list cannot outgrow what one project row holds.
    const many = Array.from({ length: 150 }, (x, i) => ({ key: `lee@cw.example|other ${i}`, subject: 'Other ' + i }));
    r = await api('PATCH', base, { removeReplies: many });
    eq([r.status, Object.keys(r.data.removedReplies).length], [200, 150], 'up to 150 emails can be removed from a project');
    r = await api('PATCH', base, { removeReplies: [{ key: 'lee@cw.example|one more' }] });
    ok(r.status === 400 && /put some back first/.test(r.data.error), 'one more is refused, in words', r.data);
    eq(Object.keys((await api('GET', base)).data.project.removedReplies).length, 150, 'and nothing is written by the refused request');
  }

  console.log('Attachments of replies read earlier: listed for the person who read them, until they are kept or looked up');
  {
    await fetch(BASE + '/mock/reset');
    const id = (await api('POST', '/api/projects', { name: 'Flyers', subjects: ['1 Main St', '2 Oak Ave', '3 Elm St'], drafts: [{ email: 'lee@cw.example', name: 'Lee Park', subject: '1 Main St' }] })).data.id;
    const base = `/api/projects/${id}`;
    const read = (street, at, attachments, opts) => api('POST', base + '/replies/read', { reply: { key: `lee@cw.example|${street.toLowerCase()}`, fromEmail: 'lee@cw.example', fromName: 'Lee Park',
      receivedAt: at, subject: 'RE: ' + street, bodyText: street + ': 5,000 SF available.', addresses: [street], attachments } }, opts);
    const pending = async opts => (await api('GET', '/api/replies/pending', null, opts)).data.replies;
    eq([(await api('GET', '/api/replies/pending', null, { token: null })).status, await pending()], [401, []], 'the list needs the sign-in, and starts empty');
    const one = (await read('1 Main St', '2026-12-02T15:00:00Z', ['Flyer.pdf', 'Plan.png', 'notes.zip'])).data;
    await read('2 Oak Ave', '2026-12-03T15:00:00Z', ['notes.zip']);                 // nothing of a kind that is kept
    await read('3 Elm St', '2026-12-04T15:00:00Z', []);                             // no attachment
    const theirs = (await read('4 Pine Rd', '2026-12-05T15:00:00Z', ['Other.pdf'], { token: TEAMMATE })).data;
    let list = await pending();
    eq(list.map(r => [r.projectId, r.rid, r.fromEmail, r.subject, r.receivedAt, r.attachments, r.files]), [[id, one.readId, 'lee@cw.example', 'RE: 1 Main St', '2026-12-02T15:00:00Z', ['Flyer.pdf', 'Plan.png', 'notes.zip'], []]],
      'a person is given their own readings that name attachments of a kind that is kept, and no file yet');
    eq((await pending({ token: TEAMMATE })).map(r => r.rid), [theirs.readId], 'a colleague is given theirs, not this one');
    const kept = async () => (await api('GET', base + '/replies')).data.replies.find(r => r.id === one.readId);
    eq((await kept()).filesPending, true, 'the reading says its attachments are still to come');

    // One of the two is kept: the reading is still short of a file, and says what it has.
    const flyer = fs.readFileSync(path.join(__dirname, 'fx', 'flyer.pdf'));
    const png = Buffer.concat([Buffer.from('\x89PNG\r\n\x1a\n', 'latin1'), Buffer.alloc(40, 7)]);
    const up = (buf, name) => api('POST', `${base}/replies/${one.readId}/files`, buf, { headers: { 'x-file-name': encodeURIComponent(name) } });
    await up(flyer, 'Flyer.pdf');
    list = await pending();
    eq([list.length, list[0].files.map(f => [f.name, f.size])], [1, [['Flyer.pdf', flyer.length]]], 'with one of two kept it is still listed, with the file it has');
    await up(png, 'Plan.png');
    eq([await pending(), (await kept()).filesPending], [[], false], 'with both kept it is no longer listed');

    // An email that was looked up and had nothing to give is not listed again.
    const gone = (await read('5 Ash Ln', '2026-12-06T15:00:00Z', ['Gone.pdf'])).data;
    eq((await pending()).map(r => r.rid), [gone.readId], 'a reading short of a file is listed');
    eq([(await api('POST', `${base}/replies/${gone.readId}/files/checked`, null, { token: null })).status, (await api('POST', `${base}/replies/0123456789abcdef01234567/files/checked`)).status,
      (await api('POST', `/api/projects/0000000000000-zzzz/replies/${gone.readId}/files/checked`)).status], [401, 404, 404], 'marking it looked up needs the sign-in, the reading and the project');
    eq([(await api('POST', `${base}/replies/${gone.readId}/files/checked`)).data.ok, await pending()], [true, []], 'once looked up it is not listed again');
    const still = (await api('GET', base + '/replies')).data.replies.find(r => r.id === gone.readId);
    eq([still.attachments, still.files, still.filesPending], [['Gone.pdf'], [], false], 'its reading keeps the attachment\'s name, and no longer says it is to come');
    // A file can still be kept with it afterwards (Check for replies does that), and reading it again starts afresh.
    eq((await api('POST', `${base}/replies/${gone.readId}/files`, flyer, { headers: { 'x-file-name': 'Gone.pdf' } })).data.files.length, 1, 'a file is still accepted for a reading that was looked up');
    await read('5 Ash Ln', '2026-12-09T15:00:00Z', ['Later.pdf']);
    eq((await pending()).map(r => [r.rid, r.attachments]), [[gone.readId, ['Later.pdf']]], 'a later email on the thread, read, is listed again for its own attachment');
  }

  console.log('Search: a few words looked up across the saved projects and their properties');
  {
    const mk = async (name, rows) => {
      const id = (await api('POST', '/api/projects', { name, subjects: rows.map(r => r.address), drafts: rows.map(r => ({ email: r.email, name: r.firstName, subject: r.address })) })).data.id;
      await api('PUT', `/api/projects/${id}/properties`, { properties: rows.map(row => ({ row })) });
      return id;
    };
    const row = (address, propertyName, leasingCompany, firstName, lastName, email, city) => ({ address, propertyName, leasingCompany, firstName, lastName, email, city: city || 'Frisco', state: 'TX', zip: '75034' });
    const one = await mk('Quarry Lane Office', [row('8100 Quarry Ln', 'Quarry Point', 'Stonegate Realty', 'Mina', 'Okafor', 'mina@stonegate.example'), row('12 Wren Ct', 'Wren Court', 'Halberd Co', 'Tor', 'Vance', 'tor@halberd.example')]);
    const two = await mk('Frisco Retail Search', [row('8100 Quarry Ln', 'Quarry Point', 'Stonegate Realty', 'Mina', 'Okafor', 'mina@stonegate.example'), row('455 Quarry Ridge Rd', 'Ridge Shops', 'Halberd Co', 'Tor', 'Vance', 'tor@halberd.example')]);
    const find = async (q, opts) => api('GET', '/api/search?q=' + encodeURIComponent(q), null, opts);
    const r401 = await find('quarry', { token: null });
    ok(r401.status === 401 && r401.data.code === 'signin', 'searching needs the sign-in', r401);
    eq([(await find('q')).data, (await find('   ')).data, (await api('GET', '/api/search')).data], [{ ok: true, projects: [], properties: [] }, { ok: true, projects: [], properties: [] }, { ok: true, projects: [], properties: [] }],
      'fewer than two characters finds nothing');
    let got = (await find('Quarry')).data;
    eq([got.projects.map(p => [p.id, p.name, p.propertyCount]), got.properties.map(p => [p.projectId, p.address.split(',')[0]])],
      [[[one, 'Quarry Lane Office', 2]], [[two, '455 Quarry Ridge Rd'], [two, '8100 Quarry Ln'], [one, '8100 Quarry Ln']]],
      'a word finds the project named for it, and each property with it in its address: the same building once per project, the newer project first');
    got = (await find('8100 quarry')).data;
    eq([got.projects, got.properties.map(p => [p.projectId, p.projectName, p.address, p.name, p.company, p.contact, p.status])],
      [[], [[two, 'Frisco Retail Search', '8100 Quarry Ln, Frisco, TX 75034', 'Quarry Point', 'Stonegate Realty', 'Mina Okafor', ''], [one, 'Quarry Lane Office', '8100 Quarry Ln, Frisco, TX 75034', 'Quarry Point', 'Stonegate Realty', 'Mina Okafor', '']]],
      'a street as it starts comes with its project, name, leasing company and contact');
    const pidOne = got.properties[1].pid;
    eq((await find('okafor STONEGATE')).data.properties.length, 2, 'every word has to be found, in any order and any case: a contact and a company');
    eq((await find('tor@halberd.example')).data.properties.map(p => p.address.split(',')[0]).sort(), ['12 Wren Ct', '455 Quarry Ridge Rd'], 'a contact\u2019s email finds their properties');
    eq((await find('wren court')).data.properties.map(p => [p.projectId, p.name]), [[one, 'Wren Court']], 'a property\u2019s name finds it');
    eq((await find('quarry zebra')).data, { ok: true, projects: [], properties: [] }, 'a word that is nowhere finds nothing');
    eq((await find('dev.user frisco')).data.projects.map(p => p.id), [two], 'a project is found by its owner with its name');
    await api('PATCH', `/api/projects/${one}/properties/${pidOne}`, { status: 'affirmative' });
    eq((await find('8100 quarry')).data.properties.map(p => p.status), ['', 'affirmative'], 'a property comes with its status');
    await api('DELETE', `/api/projects/${two}`);
    got = (await find('quarry')).data;
    eq([got.projects.map(p => p.id), got.properties.map(p => p.projectId)], [[one], [one]], 'a deleted project and its properties are not found any more');
    const many = await mk('Many', Array.from({ length: 15 }, (x, i) => row((100 + i) + ' Zinnia Way', '', 'Z Co', 'Zed', 'Zimmer', 'zed@z.example')));
    eq((await find('zinnia')).data.properties.length, 12, 'no more than a short list is sent');
    await api('DELETE', `/api/projects/${many}`);
    await api('DELETE', `/api/projects/${one}`);
  }

  console.log('the contact of a property: read from the reply and its signature, confirmed once it is Affirmative');
  {
    await fetch(BASE + '/mock/reset');
    const { phonesIn, withContacts, replySchema, askingSide } = require('../api/src/shared/replymap');
    const pr = (await api('POST', '/api/projects', { name: 'Contacts', subjects: ['100 Main St'], drafts: [{ email: 'penny@acme.example', name: 'Penny', subject: '100 Main St' }] })).data.id;
    const base = `/api/projects/${pr}`;
    const LIST = [
      { row: { address: '100 Main St', leasingCompany: 'Acme Realty', firstName: 'Penny', lastName: 'Wick', email: 'penny@acme.example', city: 'Dallas', state: 'TX', zip: '75201' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '200 Oak Ave', firstName: 'Penny', lastName: 'Wick', email: 'penny@acme.example' }, source: { kind: 'layout', file: 'r.pdf' } },
      { row: { address: '300 Elm St' }, source: { kind: 'layout', file: 'r.pdf' } }];
    await api('PUT', base + '/properties', { properties: LIST });
    const recs = (await api('GET', base + '/properties')).data.properties;
    const pid = a => recs.find(r => r.row.address === a).pid;
    eq(recs.map(r => r.contact), [{}, {}, {}], 'a property starts with no confirmed contact');
    const SIG = ['Thanks,', 'Penny', '', 'Penny Wick', 'Senior Vice President', 'Acme Realty', 'D 214.555.0100 | M (972) 555-0101 | Fax 214-555-0199', 'penny@acme.example'];
    const INQUIRY = ['', 'From: Dev User <dev.user@tsgnational.com>', 'Sent: Monday, December 14, 2026 9:00 AM', 'To: Penny Wick <penny@acme.example>', 'Subject: 100 Main St', '', 'Is space available?', 'Dev User', 'M: 469-555-7777'];
    const read = async (lines, over) => (await api('POST', base + '/replies/read', { reply: Object.assign({ key: 'penny@acme.example|100 main st', fromEmail: 'penny@acme.example', fromName: 'Wick, Penny', receivedAt: '2026-12-15T15:00:00Z',
      subject: 'RE: 100 Main St', bodyText: lines.join('\n'), addresses: ['100 Main St'], attachments: [] }, over) })).data;
    const PENNY = { first: 'Penny', last: 'Wick', email: 'penny@acme.example', phone: '(972) 555-0101', phones: [{ number: '214.555.0100', kind: 'direct' }], referred: false };
    const who = c => c && { first: c.first, last: c.last, email: c.email, phone: c.phone, phones: c.phones, referred: c.referred };

    // 1. Whoever answered is the contact, with the number of their signature.
    let r = await read(['Hi,', 'We have 4,200 SF available.'].concat(SIG, INQUIRY));
    eq([r.entries.length, who(r.entries[0].contact), who(r.reply.contact)], [1, PENNY, PENNY],
      'the contact is whoever answered, named first name first, with the mobile number of their signature; the direct line is offered beside it, the fax and the asking side\'s own number are not');
    eq(r.entries[0].values.some(v => v.key === 'brokerphone'), false, 'the phone number is part of the contact, not a value of its own on the card');
    eq(replySchema().properties.properties.items.properties.data.items.properties.key.enum.includes('brokerphone'), false, 'the reader is not offered the phone as a data key');
    ok(['contact_name', 'contact_email', 'contact_phone', 'contact_company', 'contact_quote'].every(k => replySchema().properties.properties.items.required.includes(k)), 'the reader is asked for each property\'s contact');
    // 2. A number the reader gives that is nowhere in the email is not kept: the signature's stands.
    r = await read(['We have 4,200 SF available. WRONGPHONE'].concat(SIG, INQUIRY));
    eq(who(r.entries[0].contact), PENNY, 'a phone number that is not in the email is dropped, and the one in the signature is used');
    // 3. Someone on the asking side is never the contact.
    r = await read(['We have 4,200 SF available. ASKERCONTACT'].concat(SIG, INQUIRY));
    eq(who(r.entries[0].contact), PENNY, 'the asking side\'s own person and number are never taken as the contact');
    // 4. The reply names someone else: that person, with what is said of them, and none of the sender's details.
    r = await read(['100 Main St: 4,200 SF available.', 'I am not the listing broker. Please reach out to Pat Jones at pat@leasing.example or 817-555-2222, she handles this one.'].concat(SIG, INQUIRY));
    const PAT = { first: 'Pat', last: 'Jones', email: 'pat@leasing.example', phone: '817-555-2222', phones: [], referred: true };
    eq([who(r.entries[0].contact), who(r.reply.contact)], [PAT, PAT], 'a reply that passes the property to someone else gives that person as the contact, marked as referred');
    // 5. No signature: the sender, with no number.
    r = await read(['We have 4,200 SF available.']);
    eq(who(r.entries[0].contact), { first: 'Penny', last: 'Wick', email: 'penny@acme.example', phone: '', phones: [], referred: false }, 'a reply with no signature gives the sender and no phone number: nothing is guessed');
    // 6. The kinds of number in a signature.
    eq(phonesIn('Office: 214-555-0100 ext. 12\nCell 972 555 0101\nFax (214) 555-0199\nDirect Line: +1 469.555.1234\n2,366 SF at $1,700.00 on 12.21.2026, 75024-1234').map(p => [p.number, p.kind]),
      [['214-555-0100 ext. 12', 'office'], ['972 555 0101', 'mobile'], ['(214) 555-0199', 'fax'], ['+1 469.555.1234', 'direct']], 'a signature\'s numbers are told apart by their labels; a size, a price, a date and a zip are not phone numbers');
    // 7. A reading kept before contacts were read is given the reply's own contact, from the email as kept.
    const old = withContacts({ fromEmail: 'penny@acme.example', fromName: 'Penny Wick', bodyText: ['Available.'].concat(SIG, INQUIRY).join('\n'), entries: [{ pid: 'x', row: {} }], reply: { ooo: false, question: null, call: null, referral: null } },
      askingSide({ email: 'dev.user@tsgnational.com', name: 'Dev User' }));
    eq([who(old.reply.contact), who(old.entries[0].contact)], [PENNY, PENNY], 'a reading kept earlier is given its contact without being read again');
    const keptNow = (await api('GET', base + '/replies')).data.replies[0];
    eq(who(keptNow.reply.contact), { first: 'Penny', last: 'Wick', email: 'penny@acme.example', phone: '', phones: [], referred: false }, 'the contact is kept with the reading, for a later visit and for the team');

    // Confirming: the contact as it stands after the change, with who confirmed it and when.
    const patch = (a, body) => api('PATCH', `${base}/properties/${pid(a)}`, body);
    r = await patch('300 Elm St', { confirmContact: true });
    eq([r.status, /name/.test(r.data.error || '')], [400, true], 'a contact with no name cannot be confirmed');
    r = await patch('300 Elm St', { row: { firstName: 'Pat' }, confirmContact: true });
    eq([r.status, /email address or a phone number/.test(r.data.error || '')], [400, true], 'a contact needs an email address or a phone number');
    r = await patch('300 Elm St', { row: { firstName: 'Pat', email: 'pat at leasing' }, confirmContact: true });
    eq([r.status, /does not look right/.test(r.data.error || '')], [400, true], 'an email address that is not one is refused');
    eq((await api('GET', base + '/properties')).data.properties.find(x => x.pid === pid('300 Elm St')).row.firstName, '', 'a confirmation that is refused saves nothing');
    r = await patch('100 Main St', { status: 'affirmative' });
    eq(r.data.property.contact, {}, 'marking a property Affirmative does not confirm its contact');
    r = await patch('100 Main St', { row: { firstName: 'Pat', lastName: 'Jones', leasingCompany: 'Peak Partners', email: 'pat@leasing.example' }, data: { brokerphone: '817-555-2222' }, confirmContact: true });
    const p = r.data.property;
    eq([r.status, p.contact.by, /^\d{4}-\d\d-\d\dT/.test(p.contact.at), p.values.brokername, p.values.brokerco, p.values.brokeremail, p.values.brokerphone],
      [200, 'dev.user@tsgnational.com', true, 'Pat Jones', 'Peak Partners', 'pat@leasing.example', '817-555-2222'], 'a confirmed contact is saved as the property\'s listing broker, with who confirmed it and when');
    const stored = ((await (await fetch(BASE + '/mock/tables')).json()).OutreachProperties || []).find(e => e.rowKey === pid('100 Main St'));
    eq([JSON.parse(stored.rowJson).firstName, JSON.parse(stored.rowJson).lastName, JSON.parse(stored.rowJson).email, JSON.parse(stored.dataJson).brokerphone, JSON.parse(stored.contactJson).by],
      ['Pat', 'Jones', 'pat@leasing.example', '817-555-2222', 'dev.user@tsgnational.com'], 'it is stored where the Market Survey tool reads the listing broker (rowJson and dataJson.brokerphone), and contactJson notes the confirmation');
    // A contact confirmed as it already was: nothing typed, and still the person's own word.
    r = await patch('200 Oak Ave', { data: { brokerphone: '(972) 555-0101' }, confirmContact: true });
    eq([r.status, !!r.data.property.contact.at, ['firstName', 'lastName', 'email', 'brokerphone'].map(k => (r.data.property.meta[k] || {}).src)], [200, true, ['edit', 'edit', 'edit', 'edit']],
      'a contact confirmed as it stood is marked as checked by hand too');
    // What was confirmed stays: the list sent again, a later reply, and a change of status leave it alone.
    await api('PUT', base + '/properties', { properties: LIST });
    let now = (await api('GET', base + '/properties')).data.properties.find(x => x.pid === pid('100 Main St'));
    eq([now.row.firstName, now.row.email, now.data.brokerphone, now.contact.by], ['Pat', 'pat@leasing.example', '817-555-2222', 'dev.user@tsgnational.com'], 'sending the list again does not put the earlier contact back, and the confirmation is kept');
    r = await api('POST', base + '/replies/apply', { source: { from: 'penny@acme.example', date: '2026-12-16T15:00:00Z' }, items: [{ pid: pid('100 Main St'), data: { brokerphone: '214.555.0100' } }] });
    eq([r.data.results[0].kept, r.data.results[0].property.data.brokerphone, r.data.results[0].property.contact.by], [['brokerphone'], '817-555-2222', 'dev.user@tsgnational.com'], 'a later reply does not replace the confirmed phone number');
    r = await patch('100 Main St', { status: 'possible' });
    eq([r.data.property.status, r.data.property.contact.by], ['possible', 'dev.user@tsgnational.com'], 'a change of status leaves the confirmation as it is');
    r = await api('PATCH', `${base}/properties/${pid('100 Main St')}`, { data: { brokerphone: '817-555-3333' }, confirmContact: true }, { token: TEAMMATE });
    eq([r.data.property.data.brokerphone, r.data.property.contact.by], ['817-555-3333', 'second.user@tsgnational.com'], 'a colleague who corrects the contact and confirms it again is the one noted');
  }

  console.log(`\n${passed} passed, ${failed} failed`);
  process.exit(failed ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
