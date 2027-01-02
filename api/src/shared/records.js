'use strict';
/**
 * Property records: what is known about each property of an outreach project.
 *
 * One row per property in the OutreachProperties table (PartitionKey = the project's id,
 * RowKey = the property's id). The records belong to the team, not to the person who ran the
 * outreach: any signed-in TSG user can read and correct them, and the Market Survey tool reads
 * them from here so that nothing has to be attached twice.
 *
 * A record holds:
 *
 *   row     the nine columns Outreach shows: address (street), propertyName, leasingCompany,
 *           firstName, lastName, email, city, state, zip
 *   data    everything else read for the property, under the Market Survey tool's field keys
 *           (sf, rate, expenses, ltype, yearbuilt, brokerphone, owner, …; see fields.js).
 *           Stored, and not shown in the Outreach steps.
 *   extra   spreadsheet columns that matched no field, under their own titles
 *   meta    for a value changed after the import: { key: { src: 'edit' | 'reply', by, at } };
 *           a value collected from a reply also says whose reply and when: { …, from, date }
 *   source  where the record came from: { kind, file, page, by, at }
 *   status  how the property stands (empty until replies are worked)
 *   elimination  why a Non-affirmative property is out (one of ELIMINATIONS, or empty); cleared when the status moves on
 *   statusNote   a note a person typed about a Non-affirmative or a Possible property's status, in their own words
 *           (or empty); cleared when the status moves to any other. The Project Report shows it under the status,
 *           and the Market Survey tool puts it on a survey as the property's reason in place of `elimination`.
 *   reviewed  what a reading of a reply offered for the property and a person has dealt with
 *           already, by leaving it unticked or by saving their own wording in its place:
 *           { key: [text] }, a line an entry for the suites and the notes, '#files' for the
 *           attachments left out, and '#place' for a city, state and zip left out. A later reading does not offer these again (replymap.js).
 *   broker  what a TSG broker chose in the Team View of a share (shares.js): { affirmatives,
 *           brokerChoice, eliminationReason, comment, by, at }. The three choices carry the labels
 *           of the Monday.com columns of the same names.
 *   contact that a person confirmed who to reach about the property and to schedule a tour:
 *           { by, at }, or {} while nobody has. The contact itself is the row's firstName,
 *           lastName, leasingCompany and email with data.brokerphone, where the Market Survey
 *           tool reads the listing broker (a tour schedule fills a stop's Contact and Phone from
 *           them). It is asked for once a property is Affirmative; see patch().
 *   files   what is kept with the property (a broker's flyer, a file attached by hand):
 *           [{ id, name, type, size, hash, src: 'reply' | 'upload', by, at, from?, date?, label? }].
 *           `label` is what the file is listed as ("Flyer", "Floor Plan"); without one it goes by
 *           its file name. The bytes are in Blob Storage (files.js) and are fetched through the API by id.
 *
 * and is handed out with `values`: `data` plus the five survey fields written from the row
 * (name, address in full, brokerco, brokername, brokeremail), so a reader that knows the survey's
 * keys needs nothing else. This layout is a contract with the Market Survey tool: add to it,
 * do not rename what is here.
 *
 * Saving a project's properties again (a regenerate) keeps what the team has done since:
 * a value changed by hand in the record, or collected from a reply, is not overwritten by the
 * list being sent again, and a property that carries such a value is not removed.
 */
const crypto = require('crypto');
const config = require('./config');
const store = require('./store');
const mapping = require('./mapping');
const suites = require('./suites');
const { HttpError } = require('./http');
const { sanitizeText } = require('./validate');
const { FIELDS, BY_KEY, ROW_KEYS, ROW_LIMITS } = require('./fields');

const TABLE = process.env.PROPERTIES_TABLE || 'OutreachProperties';
const PID_RE = /^[A-Za-z0-9_-]{6,40}$/;
const JSON_BUDGET = 30000;          // Table Storage holds about 32,000 characters in one text property
const SOURCE_KINDS = ['layout', 'ai-document', 'ai-sheet', 'costar-sheet', 'excel', 'manual', 'reply'];
const STATUSES = ['', 'affirmative', 'possible', 'pending', 'non-affirmative'];
// A note on a status is kept for the two a person explains: why a property is out, or what makes it only possible.
const NOTED = ['non-affirmative', 'possible'];
const STATUS_NOTE_MAX = 300;
const noteText = v => sanitizeText(String(v == null ? '' : v).replace(/\s+/g, ' '), STATUS_NOTE_MAX);      // one line, as typed
const statusNoteOf = (status, v) => (NOTED.includes(status) ? noteText(v) : '');
const KEEP = new Set(['edit', 'reply']);     // sources a re-send does not overwrite

const newPid = () => crypto.randomBytes(9).toString('base64url');
const parse = (text, fallback) => { try { const v = JSON.parse(text || ''); return v && typeof v === 'object' ? v : fallback; } catch (e) { return fallback; } };
const odata = s => String(s).replace(/'/g, "''");

/* ── shaping what comes in ────────────────────────────────────────────────── */
function cleanRow(raw) {
  const r = raw && typeof raw === 'object' ? raw : {};
  const row = {};
  for (const k of ROW_KEYS) row[k] = sanitizeText(r[k], ROW_LIMITS[k]);
  return row;
}

/** Only known field keys, each value normalised for its field and capped. */
function cleanData(raw, { normalize } = {}) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  for (const f of FIELDS) {
    if (!(f.key in raw)) continue;
    const text = sanitizeText(raw[f.key], config.survey.maxValueLen);
    const v = normalize ? mapping.normalizeValue(f, text) : text;
    if (v) out[f.key] = v.slice(0, 2000);
  }
  suites.alignData(out);          // the suite, the space and its rate, in the form the Market Survey tool reads
  return fit(out);
}

function cleanExtra(raw) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  let n = 0;
  for (const [k, v] of Object.entries(raw)) {
    const title = sanitizeText(k, 80), text = sanitizeText(v, config.records.maxExtraLen);
    if (!title || !text || out[title] !== undefined) continue;
    out[title] = text;
    if (++n >= config.records.maxExtra) break;
  }
  return fit(out);
}

/** Shorten the longest values until the object fits in one table property. */
function fit(obj) {
  let guard = 0;
  while (JSON.stringify(obj).length > JSON_BUDGET && guard++ < 400) {
    const longest = Object.keys(obj).sort((a, b) => obj[b].length - obj[a].length)[0];
    if (!longest || obj[longest].length <= 200) break;
    obj[longest] = obj[longest].slice(0, Math.max(200, Math.floor(obj[longest].length / 2)));
  }
  return obj;
}

function cleanSource(raw, user, now) {
  const s = raw && typeof raw === 'object' ? raw : {};
  return {
    kind: SOURCE_KINDS.includes(s.kind) ? s.kind : 'manual',
    file: sanitizeText(s.file, 150),
    page: Number.isInteger(s.page) && s.page > 0 && s.page < 100000 ? s.page : null,
    by: user.email,
    at: now,
  };
}

/* ── what goes out ────────────────────────────────────────────────────────── */
/** "5700 Granite Pkwy, Plano, TX 75024": the whole address in one line, as the survey tool keeps it. */
function fullAddress(row) {
  const cityState = [row.city, [row.state, row.zip].filter(Boolean).join(' ')].filter(Boolean).join(', ');
  return [row.address, cityState].filter(Boolean).join(', ');
}

/** `data` plus the five survey fields that are written from the row. */
function valuesOf(row, data) {
  const values = Object.assign({}, data);
  const set = (k, v) => { if (v) values[k] = v; };
  set('name', row.propertyName || row.address);
  set('address', fullAddress(row));
  set('brokerco', row.leasingCompany);
  set('brokername', [row.firstName, row.lastName].filter(Boolean).join(' '));
  set('brokeremail', row.email);
  return values;
}

/** A broker's choices as stored: the three labels, the comment, and who made the last change. */
const BROKER_KEYS = ['affirmatives', 'brokerChoice', 'eliminationReason'];
function cleanBroker(raw) {
  const b = raw && typeof raw === 'object' && !Array.isArray(raw) ? raw : {};
  const out = {};
  for (const k of BROKER_KEYS) { const v = sanitizeText(b[k], 60); if (v) out[k] = v; }
  const comment = sanitizeText(b.comment, 2000);
  if (comment) out.comment = comment;
  if (Object.keys(out).length || b.at) { out.by = sanitizeText(b.by, 254); out.at = sanitizeText(b.at, 40); }
  return out;
}
const hasBroker = b => !!b && (BROKER_KEYS.some(k => b[k]) || !!b.comment);

// Why a property is out, for one that is Non-affirmative: the reason the person working the
// replies gives (the reader only suggests one). The Team View shows it under Elimination Reason
// until the team sets its own. The labels are the ones the boards use.
const ELIMINATIONS = ['Landlord Constraints', 'Physical Constraints', 'Market Mismatch', 'Availability Issues', 'Use Restrictions', 'Parking Issues', 'Broker Removed', 'N/A'];
const eliminationOf = v => { const t = String(v == null ? '' : v).trim().toLowerCase(); return ELIMINATIONS.find(l => l.toLowerCase() === t) || ''; };

/* A file listed as "Photo", as a building's photo was before it was listed as "Building Photo", reads as that:
   the Market Survey tool takes a picture under that name for the photo on the property's card. */
const asListed = f => (/^photo$/i.test(String(f.label || '').trim()) ? Object.assign({}, f, { label: 'Building Photo' }) : f);
const fileList = text => { const v = parse(text, []); return Array.isArray(v) ? v.filter(f => f && f.id).map(asListed) : []; };
/** Who confirmed the property's contact, and when: { by, at }, or {} when nobody has. */
const cleanContact = raw => (raw && typeof raw === 'object' && raw.at ? { by: sanitizeText(raw.by, 254), at: sanitizeText(raw.at, 40) } : {});
const EMAIL_OK = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/* ── what a person has already dealt with ─────────────────────────────────── */
const REVIEWED_FILES = '#files';
const REVIEWED_PLACE = '#place';       // a city, state and zip the reply gave for a property that has none, left out
const REVIEWED_MAX = 40, REVIEWED_LEN = 400;
const flat = s => String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim();
/** `reviewed` as it is stored: { key: [text] }, lower-cased, a field key or '#files', none twice. */
function cleanReviewed(raw) {
  const out = {};
  for (const [key, list] of Object.entries(raw && typeof raw === 'object' ? raw : {})) {
    if (key !== REVIEWED_FILES && key !== REVIEWED_PLACE && !BY_KEY.has(key)) continue;
    const seen = [];
    for (const item of Array.isArray(list) ? list : [list]) {
      // The suites and the notes are a line each; anything else is one value.
      for (const part of typeof item === 'string' ? (key === REVIEWED_FILES || key === REVIEWED_PLACE ? [item] : item.split('\n')) : []) {
        const t = flat(sanitizeText(part, REVIEWED_LEN));
        if (t && !seen.includes(t)) seen.push(t);
      }
    }
    if (seen.length) out[key] = seen.slice(-REVIEWED_MAX);
  }
  return out;
}
/** Add to what is noted as dealt with; true when something new was noted. */
function noteReviewed(rec, raw) {
  const more = cleanReviewed(raw);
  let changed = false;
  rec.reviewed = rec.reviewed || {};
  for (const [key, list] of Object.entries(more)) {
    const have = rec.reviewed[key] || [];
    const fresh = list.filter(t => !have.includes(t));
    if (!fresh.length) continue;
    rec.reviewed[key] = have.concat(fresh).slice(-REVIEWED_MAX);
    changed = true;
  }
  return changed;
}

/** The addresses a property had before `next`, oldest first: what is already remembered, then the one it has now. */
function earlierAddresses(rec, next) {
  const key = a => String(a || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const kept = rec.meta && rec.meta.address && Array.isArray(rec.meta.address.was) ? rec.meta.address.was : [];
  const all = kept.concat(rec.row.address || '').map(a => sanitizeText(a, ROW_LIMITS.address)).filter(a => a && key(a) !== key(next));
  return all.filter((a, i) => all.findIndex(b => key(b) === key(a)) === i).slice(-5);
}
const URL_FIELDS = FIELDS.filter(f => f.type === 'url');
function toRecord(e) {
  const row = cleanRow(parse(e.rowJson, {}));
  const data = parse(e.dataJson, {});
  // A link kept before links were tidied (a PDF viewer's address in front of the file's, a site's
  // click marks after it) is read as the file's own address, and is saved that way from then on.
  for (const f of URL_FIELDS) {
    const tidy = data[f.key] ? mapping.cleanUrl(data[f.key]) : '';
    if (tidy && tidy !== data[f.key]) data[f.key] = tidy;
  }
  return {
    pid: e.rowKey,
    row,
    data,
    values: valuesOf(row, data),
    extra: parse(e.extraJson, {}),
    meta: parse(e.metaJson, {}),
    source: parse(e.sourceJson, {}),
    status: e.status || '',
    elimination: e.status === 'non-affirmative' ? eliminationOf(e.elimination) : '',
    statusNote: statusNoteOf(e.status || '', e.statusNote),
    reviewed: cleanReviewed(parse(e.reviewedJson, {})),
    broker: cleanBroker(parse(e.brokerJson, {})),
    contact: cleanContact(parse(e.contactJson, {})),
    files: fileList(e.filesJson),
    createdAt: e.createdAt || '',
    createdBy: e.createdBy || '',
    updatedAt: e.updatedAt || '',
    updatedBy: e.updatedBy || '',
  };
}

function toEntity(projectId, rec) {
  return {
    partitionKey: projectId,
    rowKey: rec.pid,
    address: rec.row.address,
    fullAddress: fullAddress(rec.row),
    rowJson: JSON.stringify(rec.row),
    dataJson: JSON.stringify(rec.data),
    extraJson: JSON.stringify(rec.extra),
    metaJson: JSON.stringify(rec.meta),
    sourceJson: JSON.stringify(rec.source),
    filesJson: JSON.stringify(rec.files || []),
    brokerJson: JSON.stringify(rec.broker || {}),
    contactJson: JSON.stringify(rec.contact || {}),
    reviewedJson: JSON.stringify(rec.reviewed || {}),
    status: rec.status || '',
    elimination: rec.status === 'non-affirmative' ? rec.elimination || '' : '',
    statusNote: statusNoteOf(rec.status || '', rec.statusNote),
    createdAt: rec.createdAt,
    createdBy: rec.createdBy,
    updatedAt: rec.updatedAt,
    updatedBy: rec.updatedBy,
  };
}

/** How two spellings of one address are told to be the same: the street, lower-cased, with its zip. */
const addressKey = row => `${String(row.address || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim()}|${row.zip || ''}`;

/* ── reading ──────────────────────────────────────────────────────────────── */
/** A project's records in the order of the list they were saved from. */
async function listOrdered(projectId) {
  const client = await store.table(TABLE);
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'` } })) {
    out.push(Object.assign(toRecord(e), { order: Number(e.order) || 0 }));
  }
  out.sort((a, b) => a.order - b.order || (a.createdAt < b.createdAt ? -1 : 1));
  return out;
}

/** Every project's records, as little of each as a search needs: → [{ projectId, pid, row, status }] */
async function listAll() {
  const client = await store.table(TABLE);
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { select: ['partitionKey', 'rowKey', 'rowJson', 'status'] } })) {
    out.push({ projectId: e.partitionKey, pid: e.rowKey, row: cleanRow(parse(e.rowJson, {})), status: e.status || '' });
  }
  return out;
}

async function count(projectId) {
  const client = await store.table(TABLE);
  let n = 0;
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey'] } })) { if (e) n++; }
  return n;
}

/* ── saving a project's list ──────────────────────────────────────────────── */
async function send(client, actions) {
  for (let i = 0; i < actions.length; i += 50) await client.submitTransaction(actions.slice(i, i + 50));
}

/**
 * Save the list a project was sent to. `incoming`: [{ pid?, row, data?, extra?, source? }].
 * → { saved, kept, removed }: records written, records left in place because the team has
 * worked on them, and records taken away because they are no longer on the list.
 */
async function saveSet(projectId, incoming, user) {
  const client = await store.table(TABLE);
  const now = new Date().toISOString();
  const have = await listOrdered(projectId);
  const byPid = new Map(have.map(r => [r.pid, r]));
  const byAddress = new Map();
  have.forEach(r => { const k = addressKey(r.row); if (k !== '|' && !byAddress.has(k)) byAddress.set(k, r); });

  const seen = new Set();
  const actions = [];
  let order = 0;
  for (const raw of (Array.isArray(incoming) ? incoming : []).slice(0, config.survey.maxProps)) {
    const row = cleanRow(raw && raw.row);
    if (!row.address && !row.propertyName) continue;
    const data = cleanData(raw.data);
    const extra = cleanExtra(raw.extra);
    let old = (PID_RE.test(String(raw.pid || '')) && byPid.get(raw.pid)) || byAddress.get(addressKey(row)) || null;
    if (old && seen.has(old.pid)) old = null;                // two rows at one address are two properties
    let pid = old ? old.pid : (PID_RE.test(String(raw.pid || '')) && !seen.has(raw.pid) ? raw.pid : newPid());
    while (seen.has(pid)) pid = newPid();
    seen.add(pid);
    order++;

    let rec;
    if (old) {
      // What the team changed by hand, or collected from a reply, stays as it is.
      const meta = old.meta || {};
      const keep = k => meta[k] && KEEP.has(meta[k].src);
      const mergedRow = {};
      for (const k of ROW_KEYS) mergedRow[k] = keep(k) ? old.row[k] : row[k];
      const mergedData = Object.assign({}, old.data);
      for (const [k, v] of Object.entries(data)) if (!keep(k)) mergedData[k] = v;
      rec = {
        pid, row: mergedRow, data: fit(mergedData),
        extra: Object.keys(extra).length ? extra : old.extra,
        meta, source: raw.source ? cleanSource(raw.source, user, now) : old.source,
        status: old.status, elimination: old.elimination, statusNote: old.statusNote, reviewed: old.reviewed, files: old.files, broker: old.broker, contact: old.contact, createdAt: old.createdAt || now, createdBy: old.createdBy || user.email,
        updatedAt: now, updatedBy: user.email,
      };
    } else {
      rec = {
        pid, row, data, extra, meta: {}, source: cleanSource(raw.source, user, now),
        status: '', createdAt: now, createdBy: user.email, updatedAt: now, updatedBy: user.email,
      };
    }
    actions.push(['upsert', Object.assign(toEntity(projectId, rec), { order }), 'Replace']);
  }

  let kept = 0, removed = 0;
  for (const r of have) {
    if (seen.has(r.pid)) continue;
    // Worked on since, added from a broker's reply, or holding a file: it stays although it is not on the list sent.
    if (Object.keys(r.meta || {}).length || r.status || (r.source && r.source.kind === 'reply') || (r.files || []).length || hasBroker(r.broker) || (r.contact && r.contact.at)) { kept++; continue; }
    actions.push(['delete', { partitionKey: projectId, rowKey: r.pid }]);
    removed++;
  }
  await send(client, actions);
  return { saved: seen.size, kept, removed };
}

/* ── adding to a project's list ───────────────────────────────────────────── */
/**
 * Add properties that are not on file yet. What is on file is left exactly as it is: nothing is
 * replaced and nothing is removed. `incoming`: [{ row, data?, extra?, source? }] (the details read
 * from a report come with outreach added to the project). → { added, already, total }.
 */
async function addSet(projectId, incoming, user) {
  const client = await store.table(TABLE);
  const now = new Date().toISOString();
  const have = await listOrdered(projectId);
  const streets = new Set(have.map(r => addressKey({ address: r.row.address })));
  let order = have.reduce((m, r) => Math.max(m, r.order || 0), 0);
  const actions = [];
  let already = 0;
  for (const raw of (Array.isArray(incoming) ? incoming : []).slice(0, config.survey.maxProps)) {
    if (have.length + actions.length >= config.survey.maxProps) break;
    const row = cleanRow(raw && raw.row);
    if (!row.address && !row.propertyName) continue;
    // A typed list seldom has zips: one street is one property here.
    const k = row.address ? addressKey({ address: row.address }) : '';
    if (k && streets.has(k)) { already++; continue; }
    if (k) streets.add(k);
    const rec = {
      pid: newPid(), row, data: cleanData(raw.data), extra: cleanExtra(raw.extra), meta: {}, source: cleanSource(raw.source, user, now),
      status: '', createdAt: now, createdBy: user.email, updatedAt: now, updatedBy: user.email,
    };
    actions.push(['create', Object.assign(toEntity(projectId, rec), { order: ++order })]);
  }
  await send(client, actions);
  return { added: actions.length, already, total: have.length + actions.length };
}

/* ── correcting one record ────────────────────────────────────────────────── */
/**
 * Change values on one record. `change`: { row?: { column: text }, data?: { key: text }, status?, elimination?, statusNote?, confirmContact? }.
 * An empty text clears the value. Every key changed is marked as edited by hand, with who and when.
 * `confirmContact: true` says the person has checked who to reach about the property (the row's
 * name, company and email, and data.brokerphone, as they stand after this change): it is noted
 * with who and when. The contact needs a name, and an email address or a phone number.
 */
async function patch(projectId, pid, change, user) {
  if (!PID_RE.test(String(pid || ''))) throw new HttpError(404, 'That property was not found.');
  const client = await store.table(TABLE);
  let entity;
  try {
    entity = await client.getEntity(projectId, pid);
  } catch (err) {
    if (err.statusCode === 404) throw new HttpError(404, 'That property was not found.');
    throw err;
  }
  const rec = toRecord(entity);
  const now = new Date().toISOString();
  const mark = { src: 'edit', by: user.email, at: now };
  let changed = 0;

  const rowIn = change && change.row && typeof change.row === 'object' ? change.row : {};
  for (const k of ROW_KEYS) {
    if (!(k in rowIn)) continue;
    const v = sanitizeText(rowIn[k], ROW_LIMITS[k]);
    if (v === rec.row[k]) continue;
    // An address corrected by hand keeps the ones it had (`was`, with its mark): a reply, and a
    // reading kept with the project, names the property by the address it had then.
    const was = k === 'address' ? earlierAddresses(rec, v) : [];
    rec.row[k] = v; rec.meta[k] = was.length ? Object.assign({ was }, mark) : mark; changed++;
  }
  const dataIn = change && change.data && typeof change.data === 'object' ? change.data : {};
  for (const key of Object.keys(dataIn)) {
    const f = BY_KEY.get(key);
    if (!f) continue;
    const text = sanitizeText(dataIn[key], 2000);
    // A date or a rate typed by hand is tidied the same way as an imported one; text that does
    // not fit the field's type is still kept as typed, since it was typed on purpose.
    let v = text ? (mapping.normalizeValue(f, text) || text) : '';
    if (key === 'sf' && v) v = suites.sizeForSuite(rec.data.sf, v);     // the size of the suite on file that had none
    if (v === (rec.data[key] || '')) continue;
    if (v) rec.data[key] = v; else delete rec.data[key];
    rec.meta[key] = mark; changed++;
  }
  // The suite is written with its size, and the rate keeps step with the suites: a line for each, in their order.
  if ('sf' in dataIn || 'rate' in dataIn || 'suite' in dataIn) for (const key of suites.alignData(rec.data)) { rec.meta[key] = mark; changed++; }
  if (change && typeof change.status === 'string' && STATUSES.includes(change.status) && change.status !== rec.status) {
    rec.status = change.status; rec.meta.status = mark; changed++;
  }
  // The reason a property is out belongs to Non-affirmative: it goes when the status moves on.
  if (rec.status !== 'non-affirmative') {
    if (rec.elimination) { rec.elimination = ''; delete rec.meta.elimination; changed++; }
  } else if (change && typeof change.elimination === 'string' && (change.elimination === '' || eliminationOf(change.elimination)) && eliminationOf(change.elimination) !== (rec.elimination || '')) {
    rec.elimination = eliminationOf(change.elimination); rec.meta.elimination = mark; changed++;
  }
  // A note on the status belongs to Non-affirmative and Possible: it goes when the status moves to any other.
  if (!NOTED.includes(rec.status)) {
    if (rec.statusNote) { rec.statusNote = ''; delete rec.meta.statusNote; changed++; }
  } else if (change && typeof change.statusNote === 'string' && noteText(change.statusNote) !== (rec.statusNote || '')) {
    rec.statusNote = noteText(change.statusNote);
    if (rec.statusNote) rec.meta.statusNote = mark; else delete rec.meta.statusNote;
    changed++;
  }
  if (change && change.confirmContact === true) {
    if (!rec.row.firstName && !rec.row.lastName) throw new HttpError(400, 'Type the contact\u2019s name before confirming.');
    if (!rec.row.email && !rec.data.brokerphone) throw new HttpError(400, 'A contact needs an email address or a phone number before it is confirmed.');
    if (rec.row.email && !EMAIL_OK.test(rec.row.email)) throw new HttpError(400, 'That email address does not look right. Check it and confirm again.');
    rec.contact = { by: user.email, at: now }; changed++;
    // What was confirmed is the person's own word: a list sent again, or a later reply, does not replace it.
    for (const k of ['firstName', 'lastName', 'leasingCompany', 'email']) if (rec.row[k] && !(rec.meta[k] && rec.meta[k].src === 'edit')) rec.meta[k] = mark;
    if (rec.data.brokerphone && !(rec.meta.brokerphone && rec.meta.brokerphone.src === 'edit')) rec.meta.brokerphone = mark;
  }
  if (!changed) return rec;
  if (!rec.row.address && !rec.row.propertyName) throw new HttpError(400, 'A property needs an address or a name.');
  if (JSON.stringify(rec.data).length > JSON_BUDGET) throw new HttpError(413, 'This property holds too much text to save. Shorten a long value and try again.');

  rec.updatedAt = now; rec.updatedBy = user.email;
  const update = toEntity(projectId, rec);
  delete update.createdAt; delete update.createdBy; delete update.extraJson; delete update.sourceJson; delete update.filesJson; delete update.brokerJson;
  if (!(change && change.confirmContact === true)) delete update.contactJson;
  try {
    // The version read above must still be the one stored: two people saving at once do not undo each other silently.
    await client.updateEntity(update, 'Merge', { etag: entity.etag });
  } catch (err) {
    if (err.statusCode === 412) throw new HttpError(409, 'Someone else changed this property a moment ago. Reload it and make the change again.');
    throw err;
  }
  rec.values = valuesOf(rec.row, rec.data);
  return rec;
}

/* ── values collected from a reply ────────────────────────────────────────── */
/**
 * Store what a person confirmed from a broker's reply.
 *   items: [{ pid } | { create: { row }, likePid? }] each with { data?: { key: text }, status?, force?: [key | 'status'],
 *            reviewed?: { key: text | [text] }, row?: { city?, state?, zip? } }
 * `row` fills in the city, the state or the zip of a property on file that has none (found in the
 * reply after its street). A part that is already there is never replaced.
 *   source: { from, date } — whose reply, and when it was received
 * A value corrected by hand is left alone unless its key is in `force` (the person ticked it
 * on purpose). A property the broker added is created, with the leasing contact of the property
 * the reply was about (`likePid`) where it has none of its own. `reviewed` is what the reading
 * offered and the person left unticked, or replaced with their own wording: it is noted with the
 * property, and a later reading does not offer it again.
 * → [{ pid, created, applied: [key], kept: [key], property } | { pid, error }]
 */
async function applyReply(projectId, items, source, user) {
  const client = await store.table(TABLE);
  const now = new Date().toISOString();
  const mark = {
    src: 'reply', by: user.email, at: now,
    from: sanitizeText(source && source.from, 254).toLowerCase(),
    date: sanitizeText(source && source.date, 40),
  };
  const senderName = sanitizeText(source && source.name, 120);
  const out = [];
  let all = null;
  for (const item of (Array.isArray(items) ? items : []).slice(0, 60)) {
    const force = new Set(Array.isArray(item && item.force) ? item.force.map(String) : []);
    let rec = null, etag = null, created = false;
    try {
      if (item && PID_RE.test(String(item.pid || ''))) {
        const e = await client.getEntity(projectId, item.pid);
        rec = toRecord(e); etag = e.etag;
      } else if (item && item.create && typeof item.create === 'object') {
        const row = cleanRow(item.create.row);
        if (!row.address && !row.propertyName) { out.push({ pid: '', error: 'A property needs an address or a name.' }); continue; }
        if (!all) all = await listOrdered(projectId);
        // Saved twice (a second click, a second person): the same property, not a second record.
        const same = row.address ? all.find(r => addressKey(r.row) === addressKey(row)) : null;
        if (same) {
          const e = await client.getEntity(projectId, same.pid);
          rec = toRecord(e); etag = e.etag;
        } else {
          // The leasing contact comes from the property the reply was about, or else from the sender's own property.
          const like = (PID_RE.test(String(item.likePid || '')) && all.find(r => r.pid === item.likePid))
            || (mark.from && all.find(r => (r.row.email || '').toLowerCase() === mark.from)) || null;
          if (like) for (const k of ['leasingCompany', 'firstName', 'lastName', 'email']) if (!row[k]) row[k] = like.row[k];
          // No property of theirs on file (a project collected from a mailbox): the sender is the contact.
          if (!like && !row.email && mark.from) {
            row.email = mark.from;
            const words = senderName.includes('@') ? [] : senderName.split(/\s+/).filter(Boolean);
            if (!row.firstName && !row.lastName && words.length) {
              row.firstName = sanitizeText(words[0], ROW_LIMITS.firstName);
              row.lastName = sanitizeText(words.slice(1).join(' '), ROW_LIMITS.lastName);
            }
          }
          rec = {
            pid: newPid(), row, data: {}, extra: {}, meta: {}, status: '',
            source: { kind: 'reply', file: '', page: null, by: user.email, at: now, from: mark.from, date: mark.date },
            createdAt: now, createdBy: user.email, updatedAt: now, updatedBy: user.email,
            order: all.reduce((m, r) => Math.max(m, r.order || 0), 0) + 1,
          };
          // The address was corrected on the card before it was saved: the one the reply gave is
          // remembered with it, as for a correction made later (see patch).
          const was = sanitizeText(item.create.was, ROW_LIMITS.address);
          if (was && row.address && addressKey({ address: was }) !== addressKey({ address: row.address })) rec.meta.address = { was: [was], src: 'edit', by: user.email, at: now };
          created = true;
          all.push(rec);
        }
      } else {
        continue;
      }

      const applied = [], kept = [];
      const dataIn = item.data && typeof item.data === 'object' ? item.data : {};
      for (const key of Object.keys(dataIn)) {
        const f = BY_KEY.get(key);
        if (!f) continue;
        const text = sanitizeText(dataIn[key], 2000);
        let v = text ? (mapping.normalizeValue(f, text) || text) : '';
        if (key === 'sf' && v) v = suites.sizeForSuite(rec.data.sf, v);     // the size of the suite on file that had none
        if (!v || v === (rec.data[key] || '')) continue;
        if (rec.meta[key] && rec.meta[key].src === 'edit' && !force.has(key)) { kept.push(key); continue; }
        rec.data[key] = v; rec.meta[key] = mark; applied.push(key);
      }
      if (['sf', 'rate', 'suite'].some(k => applied.includes(k))) for (const key of suites.alignData(rec.data)) { rec.meta[key] = mark; if (!applied.includes(key)) applied.push(key); }
      let rowChanged = false;
      if (!created && item.row && typeof item.row === 'object') {
        const filled = cleanRow(Object.assign({}, rec.row, { city: rec.row.city || item.row.city, state: rec.row.state || item.row.state, zip: rec.row.zip || item.row.zip }));
        for (const k of ['city', 'state', 'zip']) {
          if (rec.row[k] || !filled[k]) continue;
          rec.row[k] = filled[k]; rec.meta[k] = mark; applied.push(k); rowChanged = true;
        }
      }
      if (typeof item.status === 'string' && STATUSES.includes(item.status) && item.status && item.status !== rec.status) {
        if (rec.meta.status && rec.meta.status.src === 'edit' && !force.has('status')) kept.push('status');
        else { rec.status = item.status; rec.meta.status = mark; applied.push('status'); }
      }
      if (!NOTED.includes(rec.status) && rec.statusNote) { rec.statusNote = ''; delete rec.meta.statusNote; if (!applied.includes('status')) applied.push('status'); }
      if (rec.status !== 'non-affirmative') {
        if (rec.elimination) { rec.elimination = ''; delete rec.meta.elimination; if (!applied.includes('status')) applied.push('status'); }
      } else if (typeof item.elimination === 'string' && eliminationOf(item.elimination) && eliminationOf(item.elimination) !== (rec.elimination || '')) {
        if (rec.meta.elimination && rec.meta.elimination.src === 'edit' && !force.has('elimination')) kept.push('elimination');
        else { rec.elimination = eliminationOf(item.elimination); rec.meta.elimination = mark; applied.push('elimination'); }
      }
      const noted = noteReviewed(rec, item.reviewed);
      if (!created && !applied.length && !noted) { rec.values = valuesOf(rec.row, rec.data); out.push({ pid: rec.pid, created: false, applied, kept, property: rec }); continue; }
      fit(rec.data);
      if (created || applied.length) { rec.updatedAt = now; rec.updatedBy = user.email; }
      const entity = toEntity(projectId, rec);
      if (created) {
        entity.order = rec.order;
        await client.createEntity(entity);
      } else {
        delete entity.createdAt; delete entity.createdBy; delete entity.extraJson; delete entity.sourceJson; delete entity.filesJson; delete entity.brokerJson; delete entity.contactJson;
        if (!rowChanged) { delete entity.rowJson; delete entity.address; delete entity.fullAddress; }
        await client.updateEntity(entity, 'Merge', { etag });
      }
      rec.values = valuesOf(rec.row, rec.data);
      out.push({ pid: rec.pid, created, applied, kept, property: rec });
    } catch (err) {
      const msg = err.statusCode === 404 ? 'That property is no longer on file.'
        : err.statusCode === 412 ? 'Someone else changed this property a moment ago. Read the reply again to see the current values.'
        : 'This property could not be saved.';
      out.push({ pid: (item && item.pid) || '', error: msg });
    }
  }
  return out;
}

/* ── the files kept with a record ─────────────────────────────────────────── */
/** What a record says about its files; a 404 when the property is not there. */
async function filesOf(projectId, pid) {
  if (!PID_RE.test(String(pid || ''))) throw new HttpError(404, 'That property was not found.');
  const client = await store.table(TABLE);
  try {
    return fileList((await client.getEntity(projectId, pid)).filesJson);
  } catch (err) {
    if (err.statusCode === 404) throw new HttpError(404, 'That property was not found.');
    throw err;
  }
}

/**
 * Change a record's list of files. `change(list)` returns the new list, or null to leave it.
 * Two saves at the same moment do not undo each other: the change is made again on the newer list.
 */
async function changeFiles(projectId, pid, user, change) {
  if (!PID_RE.test(String(pid || ''))) throw new HttpError(404, 'That property was not found.');
  const client = await store.table(TABLE);
  for (let attempt = 0; ; attempt++) {
    let entity;
    try {
      entity = await client.getEntity(projectId, pid);
    } catch (err) {
      if (err.statusCode === 404) throw new HttpError(404, 'That property was not found.');
      throw err;
    }
    const list = fileList(entity.filesJson);
    const next = change(list.slice());
    if (!next) return list;
    try {
      await client.updateEntity({
        partitionKey: projectId, rowKey: pid, filesJson: JSON.stringify(next),
        updatedAt: new Date().toISOString(), updatedBy: user.email,
      }, 'Merge', { etag: entity.etag });
      return next;
    } catch (err) {
      if (err.statusCode === 412 && attempt < 4) continue;
      throw err;
    }
  }
}

/* ── a broker's choices ───────────────────────────────────────────────────── */
/**
 * Store what a broker chose for one property in the Team View. `change` holds any of
 * affirmatives, brokerChoice, eliminationReason (a label, or '' to clear it) and comment.
 * Only the keys sent are changed. Two saves at the same moment do not undo each other.
 * → { broker, changed: [key] }
 */
async function setBroker(projectId, pid, change, user) {
  if (!PID_RE.test(String(pid || ''))) throw new HttpError(404, 'That property was not found.');
  const client = await store.table(TABLE);
  const c = change && typeof change === 'object' ? change : {};
  for (let attempt = 0; ; attempt++) {
    let entity;
    try {
      entity = await client.getEntity(projectId, pid);
    } catch (err) {
      if (err.statusCode === 404) throw new HttpError(404, 'That property was not found.');
      throw err;
    }
    const broker = cleanBroker(parse(entity.brokerJson, {}));
    const changed = [];
    for (const k of BROKER_KEYS.concat('comment')) {
      if (typeof c[k] !== 'string') continue;
      const v = sanitizeText(c[k], k === 'comment' ? 2000 : 60);
      if (v === (broker[k] || '')) continue;
      if (v) broker[k] = v; else delete broker[k];
      changed.push(k);
    }
    if (!changed.length) return { broker, changed };
    const now = new Date().toISOString();
    broker.by = user.email; broker.at = now;
    try {
      await client.updateEntity({ partitionKey: projectId, rowKey: pid, brokerJson: JSON.stringify(broker), updatedAt: now, updatedBy: user.email }, 'Merge', { etag: entity.etag });
      return { broker, changed };
    } catch (err) {
      if (err.statusCode === 412 && attempt < 4) continue;
      throw err;
    }
  }
}

/* ── removing one record ──────────────────────────────────────────────────── */
// A property a person added (typed in by hand, in New project from my mailbox or as a row of the
// contact list; added by hand on a reply; or taken from a reply) can be taken off the Property
// Report again: a duplicate, or one that does not belong. A property read from the report the
// project was sent to stays: it is part of that list, and sending the list again would bring it back.
const REMOVABLE = new Set(['manual', 'reply']);
const removable = rec => !!(rec && rec.source && REMOVABLE.has(rec.source.kind));

/**
 * Remove one record. → the record as it was, so that what was kept with it (its files, the reply
 * email kept for the Team View) can be removed as well. A 404 when it is not there, a 400 when it
 * came with the project's list.
 */
async function remove(projectId, pid) {
  if (!PID_RE.test(String(pid || ''))) throw new HttpError(404, 'That property was not found.');
  const client = await store.table(TABLE);
  let entity;
  try {
    entity = await client.getEntity(projectId, pid);
  } catch (err) {
    if (err.statusCode === 404) throw new HttpError(404, 'That property was not found.');
    throw err;
  }
  const rec = toRecord(entity);
  if (!removable(rec)) throw new HttpError(400, 'This property came with the list the project was sent to, so it stays on the Project Report. Only a property added by hand or from a reply can be removed.');
  try {
    await client.deleteEntity(projectId, pid);
  } catch (err) {
    if (err.statusCode !== 404) throw err;       // removed by someone else a moment ago
  }
  return rec;
}

/** Remove every record of a project (when the project is deleted). */
async function removeAll(projectId) {
  const client = await store.table(TABLE);
  const actions = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey'] } })) {
    actions.push(['delete', { partitionKey: projectId, rowKey: e.rowKey }]);
  }
  await send(client, actions);
  return actions.length;
}

module.exports = { cleanReviewed, REVIEWED_FILES, list: listOrdered, listAll, count, saveSet, addSet, patch, filesOf, changeFiles, applyReply, setBroker, BROKER_KEYS, ELIMINATIONS, eliminationOf, remove, removeAll, valuesOf, fullAddress, cleanRow, cleanData, cleanExtra, addressKey, TABLE };
