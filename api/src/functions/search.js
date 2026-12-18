'use strict';
/**
 * /api/search — the search box of the page (Ctrl+K): a few words looked up across the team's
 * saved projects and their property records (signed-in TSG users only; the projects and the
 * records are the team's, whoever ran the outreach).
 *
 *   GET /api/search?q=words   → { ok, projects: [{ id, name, owner, createdAt, propertyCount }],
 *                                     properties: [{ projectId, projectName, pid, address, name,
 *                                                    company, contact, status }] }
 *
 * Every word has to be found: in a project's name or its owner, or in a property's address,
 * name, leasing company or contact. Fewer than two characters finds nothing. The best matches
 * come first (a name or a street that starts with the words), then the newest projects; no more
 * than a handful of each is sent, since the box shows a short list.
 *
 * Nothing is written. What is read is held for a few seconds (SEARCH_CACHE_MS, 20 000 unless
 * set), so that typing a word does not read the tables once a letter; a property added a
 * moment ago can take that long to be found.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const { getClient, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const { json, handle } = require('../shared/http');

const TOP = { projects: 6, properties: 12 };
const Q_MAX = 80;
const cacheMs = () => { const n = Number(process.env.SEARCH_CACHE_MS); return process.env.SEARCH_CACHE_MS !== undefined && Number.isFinite(n) && n >= 0 ? n : 20000; };
let held = null;          // { at, projects, properties }: what was read last, for cacheMs()

const fold = s => String(s || '').toLowerCase().replace(/\s+/g, ' ').trim();

async function readAll() {
  if (held && Date.now() - held.at < cacheMs()) return held;
  const projects = [];
  for await (const e of getClient().listEntities({ queryOptions: { filter: `PartitionKey eq '${PARTITION}'` } })) {
    projects.push({ id: e.rowKey, name: e.name || '(unnamed)', owner: e.owner || '', createdAt: e.createdAt || '', propertyCount: e.propertyCount || 0 });
  }
  const byId = new Map(projects.map(p => [p.id, p]));
  // A record whose project is gone is not offered: there is nowhere to open it.
  const properties = (await records.listAll()).filter(r => byId.has(r.projectId)).map(r => {
    const row = r.row;
    const contact = [row.firstName, row.lastName].filter(Boolean).join(' ');
    return {
      projectId: r.projectId, pid: r.pid, status: r.status,
      address: records.fullAddress(row) || row.address || '', name: row.propertyName || '', company: row.leasingCompany || '', contact,
      street: fold(row.address),
      text: fold([records.fullAddress(row), row.address, row.propertyName, row.leasingCompany, contact, row.email].join(' ')),
    };
  });
  projects.forEach(p => { p.text = fold(p.name + ' ' + p.owner); p.start = fold(p.name); });
  held = { at: Date.now(), projects, properties, byId };
  return held;
}

app.http('search', {
  route: 'search',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const q = fold(String(request.query.get('q') || '').slice(0, Q_MAX));
    if (q.length < 2) return json(200, { ok: true, projects: [], properties: [] });
    const words = q.split(' ');
    const all = await readAll();
    const has = text => words.every(w => text.indexOf(w) !== -1);
    const newest = (a, b) => (a.createdAt < b.createdAt ? 1 : a.createdAt > b.createdAt ? -1 : 0);
    const projects = all.projects.filter(p => has(p.text))
      .sort((a, b) => (b.start.indexOf(q) === 0) - (a.start.indexOf(q) === 0) || newest(a, b))
      .slice(0, TOP.projects)
      .map(p => ({ id: p.id, name: p.name, owner: p.owner, createdAt: p.createdAt, propertyCount: p.propertyCount }));
    // A street that starts with what was typed, then a street that holds it, then a name, company or contact.
    const rank = r => (r.street.indexOf(q) === 0 ? 0 : has(r.street) ? 1 : 2);
    const properties = all.properties.filter(r => has(r.text))
      .sort((a, b) => rank(a) - rank(b) || newest(all.byId.get(a.projectId), all.byId.get(b.projectId)) || (a.street < b.street ? -1 : a.street > b.street ? 1 : 0))
      .slice(0, TOP.properties)
      .map(r => ({ projectId: r.projectId, projectName: all.byId.get(r.projectId).name, pid: r.pid, address: r.address, name: r.name, company: r.company, contact: r.contact, status: r.status }));
    return json(200, { ok: true, projects, properties });
  }),
});
