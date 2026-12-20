'use strict';
/**
 * Shares: a project's Property Report, handed to the team to review.
 *
 * A Property Report has ONE shared link and one view, the same for everyone it is shared with.
 * What that view is (which columns the team sees, the Monday.com board their choices are also
 * written to, whether they have finished) is kept in one row of the OutreachShares table:
 * PartitionKey = the project's id, RowKey = 'report'. It is made once, the first time it is
 * needed, and kept from then on.
 *
 * Every other row of the project is a line of its share history (RowKey = an id, newest first):
 * who the report was emailed to, by whom and when, or that a Monday.com board was updated with
 * it. Rows saved before there was one link per report had a link, columns, board and finished
 * state each; they are kept as they are and read as history, and the report's own row is first
 * made from the latest of them. The team's choices themselves are kept on the property records
 * (records.js), so they are the same wherever the property is shown.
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
const REPORT_KEY = 'report';      // the row that holds the report's one shared view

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
const columnsOf = e => { const cols = e.columnsJson === 'all' ? 'all' : parse(e.columnsJson, []); return cols === 'all' ? 'all' : (Array.isArray(cols) ? cols : []); };

/** A line of the share history: an email to the team, or a Monday.com board updated. */
function toShare(e) {
  return {
    id: e.rowKey, projectId: e.partitionKey,
    method: e.method === 'monday' ? 'monday' : 'email',
    to: parse(e.toJson, []), subject: e.subject || '', message: e.message || '',
    columns: columnsOf(e),
    boardId: e.boardId || '', boardName: e.boardName || '',
    createdBy: e.createdBy || '', createdByName: e.createdByName || '', createdAt: e.createdAt || '',
    email: e.emailState || '',
    state: e.state === 'finished' ? 'finished' : 'open',
    finishedBy: e.finishedBy || '', finishedByName: e.finishedByName || '', finishedAt: e.finishedAt || '', finishNote: e.finishNote || '',
    draftBy: e.draftBy || '', draftByName: e.draftByName || '', draftAt: e.draftAt || '',
  };
}

/**
 * The report's one shared view. `createdBy`, `createdAt`, `to` and `message` are those of the
 * latest email that shared it (empty while it has been emailed to no one), so the page that
 * shows the view reads it as it read a share.
 */
function toReport(e) {
  return {
    id: REPORT_KEY, projectId: e.partitionKey,
    to: parse(e.toJson, []), subject: e.subject || '', message: e.message || '',
    columns: columnsOf(e),
    boardId: e.boardId || '', boardName: e.boardName || '',
    createdBy: e.sharedBy || '', createdByName: e.sharedByName || '', createdAt: e.sharedAt || '',
    state: e.state === 'finished' ? 'finished' : 'open',
    finishedBy: e.finishedBy || '', finishedByName: e.finishedByName || '', finishedAt: e.finishedAt || '', finishNote: e.finishNote || '',
    draftBy: e.draftBy || '', draftByName: e.draftByName || '', draftAt: e.draftAt || '',
  };
}

/** Every history row of a project, newest first: also the views opened without sharing, which are not listed. */
async function list(projectId) {
  const client = await store.table(TABLE);
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'` } })) {
    if (e.rowKey !== REPORT_KEY) out.push(toShare(e));
  }
  return out.sort((a, b) => (a.id < b.id ? -1 : 1));      // ids run newest first
}

/** A row that says the report went somewhere: emailed to someone, or a board updated with it. */
const isShared = s => s.method === 'monday' || s.to.length > 0;
const isEmailed = s => s.method === 'email' && s.to.length > 0;

/** The share history of a project, newest first: what the Shared Details card lists. */
const history = async projectId => (await list(projectId)).filter(isShared);

/**
 * The report's one shared view: read, or made the first time it is asked for. A project shared
 * before there was one link per report starts from its latest share: that share's columns,
 * message and finished state, and the board of the latest share that named one.
 */
async function report(projectId) {
  const client = await store.table(TABLE);
  try {
    return toReport(await client.getEntity(projectId, REPORT_KEY));
  } catch (err) {
    if (err.statusCode !== 404) throw err;
  }
  const rows = await list(projectId);
  const emailed = rows.filter(isEmailed);
  const latest = emailed[0] || null;
  const from = latest || rows.find(s => s.method === 'email') || null;      // never emailed: the view last opened
  const board = emailed.find(s => s.boardId) || (from && from.boardId ? from : null);
  const entity = {
    partitionKey: projectId, rowKey: REPORT_KEY,
    toJson: JSON.stringify(latest ? latest.to : []), subject: latest ? latest.subject : '', message: latest ? latest.message : '',
    columnsJson: latest && latest.columns !== 'all' ? JSON.stringify(latest.columns) : 'all',
    boardId: board ? board.boardId : '', boardName: board ? board.boardName : '',
    sharedBy: latest ? latest.createdBy : '', sharedByName: latest ? latest.createdByName : '', sharedAt: latest ? latest.createdAt : '',
    state: from ? from.state : 'open',
    finishedBy: from ? from.finishedBy : '', finishedByName: from ? from.finishedByName : '', finishedAt: from ? from.finishedAt : '', finishNote: from ? from.finishNote : '',
    draftBy: from ? from.draftBy : '', draftByName: from ? from.draftByName : '', draftAt: from ? from.draftAt : '',
    madeAt: new Date().toISOString(),
  };
  try {
    await client.createEntity(entity);
  } catch (err) {
    if (err.statusCode !== 409) throw err;      // made by another request meanwhile: that one is the report's
  }
  return toReport(await client.getEntity(projectId, REPORT_KEY));
}

/**
 * Share the report, or note where it went.
 *   { to, subject, message, columns, boardId?, boardName? }  an email to the team: a history line, and
 *       the report's view takes these columns and message. A board is set when `boardId` is given
 *       ('' takes the board off); left out, the report keeps the board it has.
 *   { view: true }                    the view without sharing it: nothing is added to the history
 *   { method: 'monday', boardId?, boardName }   a Monday.com board was updated: a history line
 * → { share, report }: the history line (null for a view) and the report's view as it now stands.
 */
async function create(projectId, body, user) {
  const client = await store.table(TABLE);
  const now = new Date().toISOString();
  const boardOf = () => {
    const boardId = /^[0-9]{1,30}$/.test(String(body.boardId || '')) ? String(body.boardId) : '';
    return { boardId, boardName: sanitizeText(body.boardName, 200) };
  };
  if (body.method === 'monday') {
    const b = boardOf();
    if (!b.boardId && !b.boardName) throw new HttpError(400, 'Say which Monday.com board was updated.');
    const id = store.newId();
    await client.createEntity({
      partitionKey: projectId, rowKey: id, method: 'monday',
      toJson: '[]', subject: '', message: '', columnsJson: 'all',
      boardId: b.boardId, boardName: b.boardName,
      createdBy: user.email, createdByName: user.name || '', createdAt: now,
      emailState: '', state: 'open',
    });
    return { share: await get(projectId, id), report: null };
  }
  const viewOnly = body.view === true;
  const to = cleanRecipients(body.to, user, viewOnly);
  if (!to.length) return { share: null, report: await report(projectId) };

  const share = {
    to,
    subject: sanitizeText(body.subject, LIMITS.subject),
    message: sanitizeText(body.message, LIMITS.message),
    columns: cleanColumns(body.columns),
  };
  const cur = await report(projectId);
  const board = body.boardId === undefined || body.boardId === null ? { boardId: cur.boardId, boardName: cur.boardName } : boardOf();
  if (!board.boardId) board.boardName = '';
  const id = store.newId();
  const columnsJson = share.columns === 'all' ? 'all' : JSON.stringify(share.columns);
  await client.createEntity({
    partitionKey: projectId, rowKey: id, method: 'email',
    toJson: JSON.stringify(share.to), subject: share.subject, message: share.message, columnsJson,
    boardId: board.boardId, boardName: board.boardName,
    createdBy: user.email, createdByName: user.name || '', createdAt: now,
    emailState: '', state: 'open',
  });
  // The report's one view is what was shared last. Whether the team has finished is not touched.
  await client.updateEntity({
    partitionKey: projectId, rowKey: REPORT_KEY,
    toJson: JSON.stringify(share.to), subject: share.subject, message: share.message, columnsJson,
    boardId: board.boardId, boardName: board.boardName,
    sharedBy: user.email, sharedByName: user.name || '', sharedAt: now,
  }, 'Merge');
  return { share: await get(projectId, id), report: await report(projectId) };
}

/** Whether this names the report's view, or a share of it from before there was one link per report. */
const isShareId = id => id === REPORT_KEY || ID_RE.test(String(id || ''));

/** One line of the history. */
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

/**
 * How an email went, on its line of the history: { email: 'sent' | 'draft' | 'failed' }.
 * A line that is not there (the report's own id, an id of no row) is left alone.
 */
async function setEmail(projectId, id, state) {
  if (!['sent', 'draft', 'failed'].includes(state) || !ID_RE.test(String(id || ''))) return null;
  const client = await store.table(TABLE);
  try {
    await client.updateEntity({ partitionKey: projectId, rowKey: id, emailState: state }, 'Merge');
  } catch (err) {
    if (err.statusCode === 404) return null;
    throw err;
  }
  return get(projectId, id);
}

/**
 * Where the team is with the report: { state: 'finished' | 'open', note }, or { draft: true }:
 * someone who stops part-way says so, and the report records who and when. (The choices
 * themselves are saved as they are made; a draft is a report still open.)
 */
async function update(projectId, change, user) {
  const cur = await report(projectId);
  const patch = { partitionKey: projectId, rowKey: REPORT_KEY };
  if (change.draft === true && cur.state !== 'finished' && change.state !== 'finished') {
    Object.assign(patch, { draftBy: user.email, draftByName: user.name || '', draftAt: new Date().toISOString() });
  }
  if (change.state === 'finished' && cur.state !== 'finished') {
    Object.assign(patch, { state: 'finished', finishedBy: user.email, finishedByName: user.name || '', finishedAt: new Date().toISOString(), finishNote: sanitizeText(change.note, LIMITS.note) });
  } else if (change.state === 'open' && cur.state === 'finished') {
    Object.assign(patch, { state: 'open', finishedBy: '', finishedByName: '', finishedAt: '', finishNote: '' });
  }
  if (Object.keys(patch).length === 2) return cur;
  const client = await store.table(TABLE);
  await client.updateEntity(patch, 'Merge');
  return report(projectId);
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

module.exports = { create, get, list, history, report, update, setEmail, removeAll, isShareId, REPORT_KEY, person, savePerson, personByEmail, columnsFor, columnsWithData, cellOf, inViewOrder, COLUMNS, LIMITS, TABLE, records };
