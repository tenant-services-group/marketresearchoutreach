'use strict';
/**
 * The replies of a project that were read with AI, kept so the team can work them.
 *
 * A reply is read from the mailbox of whoever sent the outreach, in their browser; a colleague
 * cannot open that mailbox. When a reply is read with AI, the email as it was read and what the
 * reader found are kept here, so that the person who read it finds it again after leaving the
 * page, and a colleague who opens the project sees the same reply and the same reading and can
 * finish the work: check the values, set the status, add them to the Property Report.
 *
 * One row per reply (table OutreachReplyReads, partition = the project, row = a hash of the
 * reply's key, "sender|subject"):
 *   key                                         the reply's key, as the page builds it
 *   fromName, fromEmail, subject, receivedAt    who wrote it, and when
 *   addressesJson                               the addresses the reply was matched to
 *   attachmentsJson                             its attachments: { held: [name], skipped: [name],
 *                                               files: [{ id, name, type, size, hash, by, at }] }.
 *                                               `files` are the attachments kept with the reading, for
 *                                               the team: the reader's page sends each one after the
 *                                               reply is read (the bytes are in Blob Storage, under
 *                                               {project}/replies.{row}/{file id}; shared/files.js).
 *                                               A colleague opens them from there, since the email
 *                                               itself is in a mailbox they cannot open.
 *                                               `checked`: when the reader's page last looked the
 *                                               email up in their mailbox to keep what was missing
 *                                               (pendingFor); it is not looked up a second time.
 *   text                                        the email as text, as it was read
 *   r0 … rN                                     the reading, as JSON in parts: { entries, unassigned,
 *                                               listed, reply, notes }
 *   readAt, readBy, readByName                  who read it, and when
 *
 * Reading the same reply again replaces the row and keeps its files; a later email on the same
 * thread replaces it and its files go, since they came with the earlier email. A reading is shown
 * against the records as they are when it is opened (replymap.refreshEntries). A row goes, with
 * its files, when its email is taken out of the project, and all of them when the project is deleted.
 */
const crypto = require('crypto');
const store = require('./store');
const files = require('./files');
const { HttpError } = require('./http');
const { sanitizeText, fileExtension } = require('./validate');

const TABLE = process.env.REPLY_READS_TABLE || 'OutreachReplyReads';
const MAX_TEXT = 24000;            // what the reader is given of one email
const PART = 30000;                // characters of JSON in one property of a row
const MAX_PARTS = 12;
const MAX_LIST = 200;              // readings handed out for one project
const MAX_FILES = 10;              // attachments kept with one reading
const MAX_PENDING = 40;            // readings handed to one page to look up in its mailbox, in one visit
const ID_RE = /^[0-9a-f]{24}$/;    // a reading's id: its row
const SAME_EMAIL_MS = 2 * 60 * 1000;   // two arrival times this close are one email (as on the page)
const odata = s => String(s).replace(/'/g, "''");
const rowOf = key => crypto.createHash('sha1').update(String(key)).digest('hex').slice(0, 24);
const parse = (text, fallback) => { try { const v = JSON.parse(text || ''); return v == null ? fallback : v; } catch (e) { return fallback; } };
const names = list => (Array.isArray(list) ? list : []).map(n => sanitizeText(typeof n === 'string' ? n : n && n.name, 200)).filter(Boolean).slice(0, 20);
/** Where a reading's files are, in the project's part of the file store. A property's id never has a dot in it. */
const folderOf = id => 'replies.' + id;
const filesIn = e => { const f = parse(e && e.attachmentsJson, {}).files; return (Array.isArray(f) ? f : []).filter(x => x && x.id && x.name); };
const sameEmail = (a, b) => { const x = Date.parse(a || ''), y = Date.parse(b || ''); return Number.isFinite(x) && Number.isFinite(y) ? Math.abs(x - y) <= SAME_EMAIL_MS : String(a || '') === String(b || ''); };
async function dropFiles(projectId, id, list) {
  for (const f of list || []) { try { await files.remove(projectId, folderOf(id), f.id); } catch (err) { /* left behind; goes with the project */ } }
}

/**
 * Keep a reading. `reply` is the email as it was read ({ key, fromEmail, fromName, receivedAt,
 * subject, bodyText, addresses, attachments: [name], skipped: [name] }), `result` what the reader
 * returned ({ entries, unassigned, listed, reply }). → { id, files } when it was kept (`files`: the
 * attachments already kept with it, from an earlier reading of the same email); null when the
 * reply has no key or the reading is too long to keep.
 */
async function keep(projectId, reply, result, user) {
  const key = sanitizeText(reply && reply.key, 800);
  if (!key) return null;
  const body = JSON.stringify({
    entries: result.entries || [], unassigned: result.unassigned || [], listed: result.listed !== false,
    reply: result.reply || null, notes: (Array.isArray(result.notes) ? result.notes : []).map(n => sanitizeText(n, 400)).filter(Boolean).slice(0, 20),
  });
  if (body.length > PART * MAX_PARTS) return null;
  const client = await store.table(TABLE);
  const id = rowOf(key);
  // The same email read again keeps the files kept with it. A later email on the thread starts afresh.
  let before = null;
  try { before = await client.getEntity(projectId, id); } catch (err) { if (err.statusCode !== 404) throw err; }
  const had = filesIn(before);
  const carried = before && sameEmail(before.receivedAt, reply.receivedAt) ? had : [];
  const row = {
    partitionKey: projectId, rowKey: id, key,
    fromEmail: sanitizeText(reply.fromEmail, 254).toLowerCase(), fromName: sanitizeText(reply.fromName, 120),
    subject: sanitizeText(reply.subject, 500), receivedAt: sanitizeText(reply.receivedAt, 40),
    addressesJson: JSON.stringify((Array.isArray(reply.addresses) ? reply.addresses : []).slice(0, 40)),
    attachmentsJson: JSON.stringify({ held: names(reply.attachments), skipped: names(reply.skipped), files: carried }),
    text: String(reply.bodyText || '').slice(0, MAX_TEXT),
    parts: Math.ceil(body.length / PART),
    readAt: new Date().toISOString(), readBy: user.email, readByName: user.name || '',
  };
  for (let i = 0; i < row.parts; i++) row['r' + i] = body.slice(i * PART, (i + 1) * PART);
  await client.upsertEntity(row, 'Replace');
  if (had.length && !carried.length) await dropFiles(projectId, id, had);
  return { id, files: carried.map(publicFile) };
}

/** A kept file as the page is told of it. */
const publicFile = f => ({ id: f.id, name: f.name, size: f.size || 0, by: f.by || '', at: f.at || '' });

/** The files kept with a reading, as stored. 404 when the reading is not kept (any more). */
async function filesOf(projectId, id) {
  if (!ID_RE.test(String(id || ''))) throw new HttpError(404, 'That reply is not kept with the project.');
  const client = await store.table(TABLE);
  try { return filesIn(await client.getEntity(projectId, id)); }
  catch (err) { if (err.statusCode === 404) throw new HttpError(404, 'That reply is not kept with the project.'); throw err; }
}

/**
 * Keep an attachment with a reading: the bytes go to the file store, and the reading lists the
 * file. → { file, files, already }. The same file sent twice is kept once.
 */
async function addFile(projectId, id, file, buffer) {
  if (!ID_RE.test(String(id || ''))) throw new HttpError(404, 'That reply is not kept with the project.');
  const client = await store.table(TABLE);
  let stored = false;
  for (let attempt = 0; attempt < 4; attempt++) {
    let e;
    try { e = await client.getEntity(projectId, id); }
    catch (err) {
      if (stored) await files.remove(projectId, folderOf(id), file.id).catch(() => {});
      if (err.statusCode === 404) throw new HttpError(404, 'That reply is not kept with the project.');
      throw err;
    }
    const att = parse(e.attachmentsJson, {});
    const list = filesIn(e);
    const same = list.find(f => f.hash === file.hash);
    if (same || list.length >= MAX_FILES) {
      if (stored) await files.remove(projectId, folderOf(id), file.id).catch(() => {});
      if (same) return { file: publicFile(same), files: list.map(publicFile), already: true };
      throw new HttpError(400, `A reply keeps up to ${MAX_FILES} attachments.`);
    }
    if (!stored) { await files.put(projectId, folderOf(id), file.id, buffer, file.type); stored = true; }
    const next = list.concat(file);
    try {
      await client.updateEntity({ partitionKey: projectId, rowKey: id, attachmentsJson: JSON.stringify(Object.assign({}, att, { files: next })) }, 'Merge', { etag: e.etag });
      return { file: publicFile(file), files: next.map(publicFile), already: false };
    } catch (err) {
      if (err.statusCode === 412) continue;         // the reading changed meanwhile (another file, or read again): look again
      await files.remove(projectId, folderOf(id), file.id).catch(() => {});
      if (err.statusCode === 404) throw new HttpError(404, 'That reply is not kept with the project.');
      throw err;
    }
  }
  await files.remove(projectId, folderOf(id), file.id).catch(() => {});
  throw new HttpError(409, 'The reply was being changed. Try again.');
}

/**
 * The readings a person made that name attachments which are not kept with them yet: replies read
 * before attachments were kept, or whose page was left before they were sent. Their own page looks
 * each one up in their mailbox, behind whatever they are doing, and keeps what is missing, so a
 * colleague does not depend on them opening the project again. The latest reading first.
 * → [{ projectId, rid, fromEmail, subject, receivedAt, attachments: [name], files: [{ id, name, size }] }]
 */
async function pendingFor(email) {
  const who = String(email || '').toLowerCase();
  if (!who) return [];
  const client = await store.table(TABLE);
  const select = ['partitionKey', 'rowKey', 'key', 'fromEmail', 'subject', 'receivedAt', 'attachmentsJson', 'readAt'];
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `readBy eq '${odata(who)}'`, select } })) {
    if (!e.key || !e.fromEmail || !e.receivedAt) continue;
    if (!filesPending(e)) continue;
    out.push({ projectId: e.partitionKey, rid: e.rowKey, fromEmail: e.fromEmail, subject: e.subject || '', receivedAt: e.receivedAt,
      attachments: names(parse(e.attachmentsJson, {}).held), files: filesIn(e).map(publicFile), readAt: e.readAt || '' });
  }
  out.sort((a, b) => (a.readAt < b.readAt ? 1 : a.readAt > b.readAt ? -1 : 0));
  return out.slice(0, MAX_PENDING).map(r => { delete r.readAt; return r; });
}

/** A reading's email was looked up in its reader's mailbox: it is not offered by pendingFor again. → false when the reading is gone. */
async function markChecked(projectId, id) {
  if (!ID_RE.test(String(id || ''))) return false;
  const client = await store.table(TABLE);
  for (let attempt = 0; attempt < 4; attempt++) {
    let e;
    try { e = await client.getEntity(projectId, id); } catch (err) { if (err.statusCode === 404) return false; throw err; }
    const att = parse(e.attachmentsJson, {});
    try {
      await client.updateEntity({ partitionKey: projectId, rowKey: id, attachmentsJson: JSON.stringify(Object.assign({}, att, { checked: new Date().toISOString() })) }, 'Merge', { etag: e.etag });
      return true;
    } catch (err) {
      if (err.statusCode === 412) continue;          // a file was being added: look again
      if (err.statusCode === 404) return false;
      throw err;
    }
  }
  return false;
}

/** One kept file: { file, buffer }, or null when it is not there. */
async function getFile(projectId, id, fid) {
  const file = (await filesOf(projectId, id)).find(f => f.id === fid);
  const buffer = file && await files.get(projectId, folderOf(id), fid);
  return buffer ? { file, buffer } : null;
}

/** Whether a reading names attachments of a kind that is kept, which are not with it and have not been looked up yet. */
function filesPending(e) {
  const att = parse(e.attachmentsJson, {});
  return !att.checked && names(att.held).filter(n => files.TYPES[fileExtension(n)]).length > filesIn(e).length;
}

function toReading(e) {
  let body = '';
  for (let i = 0; i < (Number(e.parts) || 0); i++) body += e['r' + i] || '';
  const r = parse(body, {});
  const att = parse(e.attachmentsJson, {});
  return {
    id: e.rowKey || '', files: filesIn(e).map(publicFile), filesPending: filesPending(e),
    key: e.key || '', fromEmail: e.fromEmail || '', fromName: e.fromName || '', subject: e.subject || '', receivedAt: e.receivedAt || '',
    addresses: parse(e.addressesJson, []), attachments: names(att.held), skippedAttachments: names(att.skipped),
    bodyText: e.text || '',
    readAt: e.readAt || '', readBy: e.readBy || '', readByName: e.readByName || '',
    entries: Array.isArray(r.entries) ? r.entries : [], unassigned: Array.isArray(r.unassigned) ? r.unassigned : [],
    listed: r.listed !== false, reply: r.reply || null, notes: Array.isArray(r.notes) ? r.notes : [],
  };
}

/** Every reading kept for a project, the latest reply first. */
async function list(projectId) {
  const client = await store.table(TABLE);
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'` } })) {
    if (e.key) out.push(toReading(e));
    if (out.length >= MAX_LIST) break;
  }
  return out.sort((a, b) => (a.receivedAt < b.receivedAt ? 1 : a.receivedAt > b.receivedAt ? -1 : 0));
}

/** Remove the reading kept for one reply (when its email is taken out of the project). */
async function remove(projectId, key) {
  const client = await store.table(TABLE);
  const id = rowOf(key);
  let had = [];
  try { had = filesIn(await client.getEntity(projectId, id)); } catch (err) { if (err.statusCode === 404) return false; throw err; }
  try { await client.deleteEntity(projectId, id); } catch (err) { if (err.statusCode === 404) return false; throw err; }
  await dropFiles(projectId, id, had);
  return true;
}

/** Remove every reading kept for a project (when the project is deleted; its files go with the project's, files.removeProject). */
async function removeAll(projectId) {
  const client = await store.table(TABLE);
  let n = 0;
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey'] } })) {
    try { await client.deleteEntity(projectId, e.rowKey); n++; } catch (err) { if (err.statusCode !== 404) throw err; }
  }
  return n;
}

module.exports = { keep, list, remove, removeAll, filesOf, addFile, getFile, pendingFor, markChecked, TABLE, MAX_TEXT, MAX_FILES, MAX_PENDING, ID_RE };
