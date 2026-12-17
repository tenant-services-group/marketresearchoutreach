'use strict';
/**
 * Shares: a project's collected information, handed to the team to review in the Team View.
 *
 * One row per share in the OutreachShares table (PartitionKey = the project's id, RowKey = the
 * share's id, newest first). A share says who it was sent to, the message, which columns the
 * brokers see, the Monday.com board their choices are also written to (optional), and whether
 * they have finished. The choices themselves are kept on the property records (records.js), so
 * the team sees them wherever the property is shown.
 *
 * People's signature details (title and phone) are kept in OutreachPeople, one row per person.
 * The name and email of a signature come from the sign-in.
 */
const store = require('./store');
const config = require('./config');
const records = require('./records');
const { HttpError } = require('./http');
const { sanitizeText } = require('./validate');
const { FIELDS, CATEGORIES } = require('./fields');
const { ID_RE } = require('./project');

const TABLE = process.env.SHARES_TABLE || 'OutreachShares';
const PEOPLE = process.env.PEOPLE_TABLE || 'OutreachPeople';
const LIMITS = { to: 20, message: 4000, subject: 200, note: 1000 };
const EMAIL_RE = /^[^\s@<>(),;:"]+@[^\s@<>(),;:"]+\.[a-z]{2,}$/i;
const parse = (text, fallback) => { try { const v = JSON.parse(text || ''); return v && typeof v === 'object' ? v : fallback; } catch (e) { return fallback; } };
const odata = s => String(s).replace(/'/g, "''");

/* ── the columns a share can show ─────────────────────────────────────────── */
// The address is always shown: it is what a row is. Everything else can be chosen.
const ROW_COLUMNS = [
  ['propertyName', 'Property Name'], ['city', 'City'], ['state', 'State'], ['zip', 'Zip'],
  ['leasingCompany', 'Leasing Company'], ['firstName', 'First Name'], ['lastName', 'Last Name'], ['email', 'Contact Email'],
];
const CAT_LABEL = new Map(CATEGORIES);
// The record's "Comments" are what was noted about the property; a broker's own comment is a
// column of its own in the Team View, so the two are told apart by name.
// The space keeps the name the team knows it by in the Team View, its column list and its Excel report.
const LABELS = { 'f.notes': 'Property Comments', 'f.sf': 'SF Available' };
const COLUMNS = ROW_COLUMNS.map(([key, label]) => ({ key, label, group: 'Outreach columns', kind: 'row' }))
  .concat(FIELDS.map(f => ({ key: 'f.' + f.key, label: LABELS['f.' + f.key] || f.label, group: CAT_LABEL.get(f.cat) || 'Other', kind: f.type === 'url' ? 'url' : 'data', cat: f.cat })))
  .concat([{ key: 'files', label: 'Files', group: 'Other', kind: 'files' }]);
const COLUMN_BY_KEY = new Map(COLUMNS.map(c => [c.key, c]));

// How the Team View and its report lay the columns out: the property's comments first (they
// sit beside the broker's own), then what was collected about the space and the building, and
// at the end who to contact and where the property is.
const CONTACT_KEYS = ['leasingCompany', 'firstName', 'lastName', 'email'];
const PLACE_KEYS = ['city', 'state', 'zip'];
function rankOf(c) {
  if (c.key === 'f.notes') return 0;
  if (c.key === 'propertyName') return 1;
  if (CONTACT_KEYS.includes(c.key)) return 4;
  if (c.cat === 'contacts') return 5;
  if (PLACE_KEYS.includes(c.key)) return 6;
  return c.kind === 'files' ? 3 : 2;
}
/** The same columns, in the order a broker reads them. Within a part, the tool's own order is kept. */
const inViewOrder = columns => columns.map((c, i) => ({ c, i })).sort((a, b) => rankOf(a.c) - rankOf(b.c) || a.i - b.i).map(x => x.c);

/** What a column shows for one record: text, or for files their list. */
function cellOf(rec, col) {
  if (col.kind === 'row') return rec.row[col.key] || '';
  if (col.kind === 'files') return (rec.files || []).map(f => f.name).join('\n');
  return rec.data[col.key.slice(2)] || '';
}

/** The columns of a share: the ones chosen, or with "all" every column that holds something. */
function columnsFor(share, recs) {
  if (share.columns === 'all') return COLUMNS.filter(c => recs.some(r => cellOf(r, c)));
  return share.columns.map(k => COLUMN_BY_KEY.get(k)).filter(Boolean);
}

/** Which columns hold something in a project, for the form that chooses them. */
const columnsWithData = recs => COLUMNS.filter(c => recs.some(r => cellOf(r, c))).map(c => ({ key: c.key, label: c.label, group: c.group }));

/* ── who a share may go to ────────────────────────────────────────────────── */
/**
 * A share goes to TSG people: an address must be on a permitted domain, or the sender's own.
 * A Team View opened without sharing (`viewOnly`) goes to no one, and no email is sent for it.
 */
function cleanRecipients(raw, user, viewOnly) {
  const list = (Array.isArray(raw) ? raw : String(raw || '').split(/[\s,;]+/))
    .map(a => sanitizeText(a, 254).toLowerCase()).filter(Boolean);
  const to = Array.from(new Set(list));
  if (!to.length) {
    if (viewOnly) return [];
    throw new HttpError(400, 'Add at least one person to share with.');
  }
  if (to.length > LIMITS.to) throw new HttpError(400, `A share goes to up to ${LIMITS.to} people.`);
  const own = user.email.split('@')[1] || '';
  const allowed = config.entra.allowedEmailDomains.length ? config.entra.allowedEmailDomains : [own];
  for (const a of to) {
    if (!EMAIL_RE.test(a)) throw new HttpError(400, `“${a}” is not an email address.`);
    if (!allowed.includes(a.split('@')[1])) throw new HttpError(400, `A share goes to TSG addresses only. “${a}” is not one.`);
  }
  return to;
}

function cleanColumns(raw) {
  if (raw === 'all') return 'all';
  const keys = (Array.isArray(raw) ? raw : []).map(k => String(k)).filter(k => COLUMN_BY_KEY.has(k));
  const picked = COLUMNS.map(c => c.key).filter(k => keys.includes(k));     // kept in the tool's own order
  if (!picked.length) throw new HttpError(400, 'Choose at least one column to include, or include all.');
  return picked;
}

/* ── stored shape ─────────────────────────────────────────────────────────── */
function toShare(e) {
  const cols = e.columnsJson === 'all' ? 'all' : parse(e.columnsJson, []);
  return {
    id: e.rowKey, projectId: e.partitionKey,
    to: parse(e.toJson, []), subject: e.subject || '', message: e.message || '',
    columns: cols === 'all' ? 'all' : (Array.isArray(cols) ? cols : []),
    boardId: e.boardId || '', boardName: e.boardName || '',
    createdBy: e.createdBy || '', createdByName: e.createdByName || '', createdAt: e.createdAt || '',
    email: e.emailState || '',
    state: e.state === 'finished' ? 'finished' : 'open',
    finishedBy: e.finishedBy || '', finishedByName: e.finishedByName || '', finishedAt: e.finishedAt || '', finishNote: e.finishNote || '',
    draftBy: e.draftBy || '', draftByName: e.draftByName || '', draftAt: e.draftAt || '',
  };
}

async function create(projectId, body, user) {
  const viewOnly = body.view === true;
  if (viewOnly && !cleanRecipients(body.to, user, true).length) {
    // opened without sharing before: the same Team View is opened again, not another one made
    const mine = (await list(projectId)).find(s => !s.to.length && s.createdBy === user.email && s.columns === 'all' && !s.boardId);
    if (mine) return mine;
  }
  const share = {
    to: cleanRecipients(body.to, user, viewOnly),
    subject: sanitizeText(body.subject, LIMITS.subject),
    message: sanitizeText(body.message, LIMITS.message),
    columns: cleanColumns(body.columns),
    boardId: /^[0-9]{1,30}$/.test(String(body.boardId || '')) ? String(body.boardId) : '',
    boardName: '',
  };
  if (share.boardId) share.boardName = sanitizeText(body.boardName, 200);
  const client = await store.table(TABLE);
  const id = store.newId();
  const now = new Date().toISOString();
  await client.createEntity({
    partitionKey: projectId, rowKey: id,
    toJson: JSON.stringify(share.to), subject: share.subject, message: share.message,
    columnsJson: share.columns === 'all' ? 'all' : JSON.stringify(share.columns),
    boardId: share.boardId, boardName: share.boardName,
    createdBy: user.email, createdByName: user.name || '', createdAt: now,
    emailState: '', state: 'open',
  });
  return get(projectId, id);
}

async function get(projectId, id) {
  if (!ID_RE.test(String(id || ''))) throw new HttpError(404, 'That share was not found.');
  const client = await store.table(TABLE);
  try {
    return toShare(await client.getEntity(projectId, id));
  } catch (err) {
    if (err.statusCode === 404) throw new HttpError(404, 'That share was not found. It may have been removed with its project.');
    throw err;
  }
}

async function list(projectId) {
  const client = await store.table(TABLE);
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'` } })) out.push(toShare(e));
  return out.sort((a, b) => (a.id < b.id ? -1 : 1));      // ids run newest first
}

/**
 * Change a share: { email: 'sent' | 'draft' | 'failed' }, { state: 'finished' | 'open', note },
 * or { draft: true }: a broker who stops part-way says so, and the share records who and when.
 * (The choices themselves are saved as they are made; a draft is a share still open.)
 */
async function update(projectId, id, change, user) {
  const share = await get(projectId, id);
  const patch = { partitionKey: projectId, rowKey: id };
  if (['sent', 'draft', 'failed'].includes(change.email)) patch.emailState = change.email;
  if (change.draft === true && share.state !== 'finished' && change.state !== 'finished') {
    Object.assign(patch, { draftBy: user.email, draftByName: user.name || '', draftAt: new Date().toISOString() });
  }
  if (change.state === 'finished' && share.state !== 'finished') {
    Object.assign(patch, { state: 'finished', finishedBy: user.email, finishedByName: user.name || '', finishedAt: new Date().toISOString(), finishNote: sanitizeText(change.note, LIMITS.note) });
  } else if (change.state === 'open' && share.state === 'finished') {
    Object.assign(patch, { state: 'open', finishedBy: '', finishedByName: '', finishedAt: '', finishNote: '' });
  }
  if (Object.keys(patch).length === 2) return share;
  const client = await store.table(TABLE);
  await client.updateEntity(patch, 'Merge');
  return get(projectId, id);
}

async function removeAll(projectId) {
  const client = await store.table(TABLE);
  let n = 0;
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey'] } })) {
    await client.deleteEntity(projectId, e.rowKey);
    n++;
  }
  return n;
}

/* ── signatures ───────────────────────────────────────────────────────────── */
// One row per person, under their sign-in email (a row key may not hold / \ # ?).
const personKey = email => String(email || '').toLowerCase().replace(/[\/\\#?\u0000-\u001f]/g, '_').slice(0, 254);

/** The signature details of the person with this email: what they saved, or just the email. */
async function personByEmail(email, fallbackName) {
  const client = await store.table(PEOPLE);
  let e = {};
  try { e = await client.getEntity('person', personKey(email)); } catch (err) { if (err.statusCode !== 404) throw err; }
  return { email: String(email || '').toLowerCase(), name: e.name || fallbackName || '', title: e.title || '', phone: e.phone || '' };
}
const person = user => personByEmail(user.email, user.name);

async function savePerson(user, body) {
  const client = await store.table(PEOPLE);
  const cur = await person(user);
  await client.upsertEntity({
    partitionKey: 'person', rowKey: personKey(user.email),
    name: typeof body.name === 'string' && sanitizeText(body.name, 120) ? sanitizeText(body.name, 120) : cur.name,
    title: typeof body.title === 'string' ? sanitizeText(body.title, 120) : cur.title,
    phone: typeof body.phone === 'string' ? sanitizeText(body.phone, 40) : cur.phone,
  }, 'Merge');
  return person(user);
}

module.exports = { create, get, list, update, removeAll, person, savePerson, personByEmail, columnsFor, columnsWithData, cellOf, inViewOrder, COLUMNS, LIMITS, TABLE, records };
