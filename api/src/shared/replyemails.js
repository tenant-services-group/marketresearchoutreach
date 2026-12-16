'use strict';
/**
 * The reply emails kept with a project's properties, so a broker can read them in the Team View.
 *
 * A reply is read from the mailbox of whoever runs the outreach, in their browser; a broker cannot
 * open that mailbox. When a project is shared with a broker, the page sends the latest email of
 * each thread here, once for every property the email is about, and that copy is what the Broker
 * View opens. Sharing again replaces the copies with what the mailbox holds then.
 *
 * One row per property (table OutreachReplyEmails, partition = the project, row = the property):
 *   fromName, fromEmail, subject, receivedAt    who wrote it, and when
 *   text                                        the email as text, with the earlier emails quoted
 *                                               under it as the sender's mail program left them
 *   cut                                         true when the email was longer than what is kept
 *   keptAt, keptBy, keptByName                  who shared, and when
 *
 * Nothing else is kept: no attachments, and no email that is not matched to a property on file.
 * A row goes when its property is removed, and all of them when the project is deleted.
 */
const store = require('./store');
const { sanitizeText } = require('./validate');
const { HttpError } = require('./http');

const TABLE = process.env.REPLY_EMAILS_TABLE || 'OutreachReplyEmails';
const MAX_TEXT = 16000;            // what the page reads of one email; well inside one text property
const MAX_EMAILS = 40;             // in one call; the page sends a long list in parts
const EMAIL_RE = /^[^\s@<>"']{1,64}@[^\s@<>"']{1,190}$/;
const odata = s => String(s).replace(/'/g, "''");

// The text of an email: line breaks kept, control characters dropped.
const cleanText = value => String(value == null ? '' : value)
  .replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').replace(/\n{4,}/g, '\n\n\n').trim();

function headOf(e) {
  return { pid: e.rowKey, fromName: e.fromName || '', fromEmail: e.fromEmail || '', subject: e.subject || '', receivedAt: e.receivedAt || '', keptAt: e.keptAt || '', keptByName: e.keptByName || e.keptBy || '' };
}

/**
 * Keep the emails sent: [{ pid, fromName, fromEmail, subject, receivedAt, text }].
 * `pids` is the set of the project's own properties: an email for any other is refused.
 */
async function keep(projectId, raw, user, pids) {
  if (!Array.isArray(raw) || !raw.length) throw new HttpError(400, 'No emails were sent to keep.');
  if (raw.length > MAX_EMAILS) throw new HttpError(400, `At most ${MAX_EMAILS} emails can be kept in one call.`);
  const now = new Date().toISOString();
  const rows = new Map();
  for (const item of raw) {
    const it = item && typeof item === 'object' ? item : {};
    const pid = String(it.pid || '');
    if (!pids.has(pid)) throw new HttpError(400, 'An email was sent for a property this project does not have.');
    const full = cleanText(it.text);
    if (!full) continue;
    const fromEmail = sanitizeText(it.fromEmail, 254).toLowerCase();
    const received = Date.parse(it.receivedAt || '');
    rows.set(pid, {
      partitionKey: projectId, rowKey: pid,
      fromName: sanitizeText(it.fromName, 120), fromEmail: EMAIL_RE.test(fromEmail) ? fromEmail : '',
      subject: sanitizeText(it.subject, 300), receivedAt: Number.isFinite(received) ? new Date(received).toISOString() : '',
      text: full.slice(0, MAX_TEXT), cut: full.length > MAX_TEXT || it.cut === true,
      keptAt: now, keptBy: user.email, keptByName: user.name || '',
    });
  }
  const client = await store.table(TABLE);
  for (const row of rows.values()) await client.upsertEntity(row, 'Replace');
  return rows.size;
}

/** Which of a project's properties have an email kept, without the text: pid → { fromName, receivedAt, … }. */
async function heads(projectId) {
  const client = await store.table(TABLE);
  const out = new Map();
  const select = ['rowKey', 'fromName', 'fromEmail', 'subject', 'receivedAt', 'keptAt', 'keptBy', 'keptByName'];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select } })) out.set(e.rowKey, headOf(e));
  return out;
}

/** The email kept for one property, or null. */
async function get(projectId, pid) {
  const client = await store.table(TABLE);
  try {
    const e = await client.getEntity(projectId, pid);
    return Object.assign(headOf(e), { text: e.text || '', cut: !!e.cut });
  } catch (err) {
    if (err.statusCode === 404) return null;
    throw err;
  }
}

/** Remove the email kept for one property (when the property is removed). */
async function remove(projectId, pid) {
  const client = await store.table(TABLE);
  try { await client.deleteEntity(projectId, pid); return true; } catch (err) { if (err.statusCode === 404) return false; throw err; }
}

/** Remove every email kept for a project (when the project is deleted). */
async function removeAll(projectId) {
  const client = await store.table(TABLE);
  let n = 0;
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey'] } })) {
    try { await client.deleteEntity(projectId, e.rowKey); n++; } catch (err) { if (err.statusCode !== 404) throw err; }
  }
  return n;
}

module.exports = { keep, heads, get, remove, removeAll, TABLE, MAX_TEXT, MAX_EMAILS };
