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
 *   attachmentsJson                             the names of its attachments (the files themselves
 *                                               are kept only when they are added to a property)
 *   text                                        the email as text, as it was read
 *   r0 … rN                                     the reading, as JSON in parts: { entries, unassigned,
 *                                               listed, reply, notes }
 *   readAt, readBy, readByName                  who read it, and when
 *
 * Reading the same reply again replaces the row. A reading is shown against the records as they
 * are when it is opened (replymap.refreshEntries). A row goes when its email is taken out of the
 * project, and all of them when the project is deleted.
 */
const crypto = require('crypto');
const store = require('./store');
const { sanitizeText } = require('./validate');

const TABLE = process.env.REPLY_READS_TABLE || 'OutreachReplyReads';
const MAX_TEXT = 24000;            // what the reader is given of one email
const PART = 30000;                // characters of JSON in one property of a row
const MAX_PARTS = 12;
const MAX_LIST = 200;              // readings handed out for one project
const odata = s => String(s).replace(/'/g, "''");
const rowOf = key => crypto.createHash('sha1').update(String(key)).digest('hex').slice(0, 24);
const parse = (text, fallback) => { try { const v = JSON.parse(text || ''); return v == null ? fallback : v; } catch (e) { return fallback; } };
const names = list => (Array.isArray(list) ? list : []).map(n => sanitizeText(typeof n === 'string' ? n : n && n.name, 200)).filter(Boolean).slice(0, 20);

/**
 * Keep a reading. `reply` is the email as it was read ({ key, fromEmail, fromName, receivedAt,
 * subject, bodyText, addresses, attachments: [name], skipped: [name] }), `result` what the reader
 * returned ({ entries, unassigned, listed, reply }). True when it was kept; false when the reply
 * has no key or the reading is too long to keep.
 */
async function keep(projectId, reply, result, user) {
  const key = sanitizeText(reply && reply.key, 800);
  if (!key) return false;
  const body = JSON.stringify({
    entries: result.entries || [], unassigned: result.unassigned || [], listed: result.listed !== false,
    reply: result.reply || null, notes: (Array.isArray(result.notes) ? result.notes : []).map(n => sanitizeText(n, 400)).filter(Boolean).slice(0, 20),
  });
  if (body.length > PART * MAX_PARTS) return false;
  const row = {
    partitionKey: projectId, rowKey: rowOf(key), key,
    fromEmail: sanitizeText(reply.fromEmail, 254).toLowerCase(), fromName: sanitizeText(reply.fromName, 120),
    subject: sanitizeText(reply.subject, 500), receivedAt: sanitizeText(reply.receivedAt, 40),
    addressesJson: JSON.stringify((Array.isArray(reply.addresses) ? reply.addresses : []).slice(0, 40)),
    attachmentsJson: JSON.stringify({ held: names(reply.attachments), skipped: names(reply.skipped) }),
    text: String(reply.bodyText || '').slice(0, MAX_TEXT),
    parts: Math.ceil(body.length / PART),
    readAt: new Date().toISOString(), readBy: user.email, readByName: user.name || '',
  };
  for (let i = 0; i < row.parts; i++) row['r' + i] = body.slice(i * PART, (i + 1) * PART);
  const client = await store.table(TABLE);
  await client.upsertEntity(row, 'Replace');
  return true;
}

function toReading(e) {
  let body = '';
  for (let i = 0; i < (Number(e.parts) || 0); i++) body += e['r' + i] || '';
  const r = parse(body, {});
  const att = parse(e.attachmentsJson, {});
  return {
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
  try { await client.deleteEntity(projectId, rowOf(key)); return true; } catch (err) { if (err.statusCode === 404) return false; throw err; }
}

/** Remove every reading kept for a project (when the project is deleted). */
async function removeAll(projectId) {
  const client = await store.table(TABLE);
  let n = 0;
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey'] } })) {
    try { await client.deleteEntity(projectId, e.rowKey); n++; } catch (err) { if (err.statusCode !== 404) throw err; }
  }
  return n;
}

module.exports = { keep, list, remove, removeAll, TABLE, MAX_TEXT };
