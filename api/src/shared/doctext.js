'use strict';
/**
 * What the document reader read from a reply's attached flyer, kept by the file's fingerprint, so
 * the same file is not read twice: a reply read again, the same flyer sent by a second landlord or
 * in another project, or a colleague reading the same email. A file that was read before is
 * answered at once, from here, and counts no pages against the daily limit.
 *
 * Only the text is kept, never the file, and only for the attachments of replies (the page asks
 * for it with x-keep-text: 1). A report read under "Read any report with AI" is not kept.
 *
 * Table OutreachDocText, one row a file:
 *   PartitionKey   the reading's settings (model, API version, page cap): a change to how files
 *                  are read starts afresh
 *   RowKey         SHA-256 of the file's bytes
 *   p0 … pN        the pages read ([{ n, text }]) as JSON, in parts; parts, pageCount, at
 * A file whose text is longer than one row holds is not kept, and is read each time as before.
 *
 * Between starting a reading and its result, the page holds a token for the file: its
 * fingerprint, signed with the reader's key together with the reading's operation, so a result
 * can only be kept under the fingerprint of the file that was sent.
 */
const crypto = require('crypto');
const config = require('./config');
const store = require('./store');

const TABLE = process.env.DOC_TEXT_TABLE || 'OutreachDocText';
const PART = 30000;            // characters of JSON in one property of a row
const MAX_PARTS = 30;          // about 900 KB of text: under the 1 MB a row holds
const TOKEN_RE = /^[0-9a-f]{96}$/;

const fingerprint = buf => crypto.createHash('sha256').update(buf).digest('hex');
const settings = () => crypto.createHash('sha256')
  .update([config.docintel.model, config.docintel.apiVersion, config.limits.maxPagesPerFile].join('|')).digest('hex').slice(0, 32);
const sign = (opId, fp) => crypto.createHmac('sha256', String(config.docintel.key || '')).update(String(opId) + '|' + fp).digest('hex').slice(0, 32);
const canKeep = () => !!(store.isConfigured() && config.docintel.key);

/** The pages read from this file before ([{ n, text }]), or null. Never throws: without it the file is read as before. */
async function get(buf) {
  if (!canKeep()) return null;
  try {
    const client = await store.table(TABLE);
    const e = await client.getEntity(settings(), fingerprint(buf));
    let body = '';
    for (let i = 0; i < (Number(e.parts) || 0); i++) body += e['p' + i] || '';
    const pages = JSON.parse(body);
    return Array.isArray(pages) ? pages : null;
  } catch (err) {
    return null;
  }
}

/** The token the page holds for a file being read under this operation. */
function token(buf, opId) {
  const fp = fingerprint(buf);
  return fp + sign(opId, fp);
}

/** The fingerprint a token names, when it was given for this operation; null otherwise. */
function fromToken(opId, tok) {
  const t = String(tok || '').toLowerCase();
  if (!TOKEN_RE.test(t) || !config.docintel.key) return null;
  const fp = t.slice(0, 64);
  const want = Buffer.from(sign(opId, fp)), got = Buffer.from(t.slice(64));
  return want.length === got.length && crypto.timingSafeEqual(want, got) ? fp : null;
}

/** Keeps what was read from a file. → whether it was kept. Never throws. */
async function put(fp, pages) {
  if (!canKeep() || !/^[0-9a-f]{64}$/.test(String(fp || '')) || !Array.isArray(pages)) return false;
  const body = JSON.stringify(pages.map(p => ({ n: p.n, text: String(p.text || '') })));
  if (body.length > PART * MAX_PARTS) return false;
  try {
    const client = await store.table(TABLE);
    const row = { partitionKey: settings(), rowKey: fp, parts: Math.ceil(body.length / PART) || 1, pageCount: pages.length, at: new Date().toISOString() };
    for (let i = 0; i < row.parts; i++) row['p' + i] = body.slice(i * PART, (i + 1) * PART);
    await client.upsertEntity(row, 'Replace');
    return true;
  } catch (err) {
    return false;
  }
}

module.exports = { get, put, token, fromToken, fingerprint, TABLE };
