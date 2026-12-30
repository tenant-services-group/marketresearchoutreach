'use strict';
/**
 * What the Home page shows for a project, worked out from what is already kept with it.
 *
 * Nothing here looks in a mailbox, and nothing is read with AI: the numbers are as current as the
 * last time someone worked the project on Review Emails. A reply is known to the tool once it has
 * left a trace on the project: it was read with AI (OutreachReplyReads, and `read` in the follow-up
 * log), given a note, marked completed, or found to answer a follow-up sent from here. A reply
 * that is sitting in a mailbox and has not been opened in the tool is not known, so it is not
 * counted, and an email sent from Outlook (not from the tool's Follow-ups) is not known either.
 *
 * summarize() is given a project row and the two lists read for it, and returns:
 *   landlords      the landlords the project emailed: one per thread (email and subject)
 *   replied        how many of them have a reply on file
 *   toReview       replies on file that are not marked completed (a later reply in a completed
 *                  thread counts again, as it does on Review Emails)
 *   followupsDue   landlords with no reply on file whose next follow-up is due today, by the
 *                  follow-up log: not stopped, fewer than FU_MAX sent from here, and a business
 *                  day has come since the last email (the first email is the day the project was saved)
 *   status         the properties on file by status: { affirmative, possible, nonAffirmative, none }
 *   properties     how many properties are on file
 *   latestReplyAt  when the newest reply on file was received
 *   replies        the newest replies on file, up to LATEST: { key, from, company, status, at }
 *                  (status: the best status among the properties of that reply; '' for none yet)
 */
const store = require('./store');
const records = require('./records');
const replyReads = require('./replyreads');

const FU_MAX = 2;                       // follow-ups before a landlord is someone to call (as on the page)
const SAME_EMAIL_MS = 2 * 60 * 1000;    // two arrival times this close are one email (as on the page)
const LATEST = 5;
const RANK = { affirmative: 4, possible: 3, pending: 2, 'non-affirmative': 1 };

const parse = (text, fallback) => { try { const v = JSON.parse(text || ''); return v && typeof v === 'object' ? v : fallback; } catch (e) { return fallback; } };
const odata = s => String(s).replace(/'/g, "''");
const time = v => { const t = Date.parse(String(v || '')); return Number.isFinite(t) ? t : 0; };
const threadSubject = s => String(s || '').replace(/^\s*((re|fw|fwd)\s*:\s*)+/i, '').trim().toLowerCase();
const keyHash = key => require('crypto').createHash('sha1').update(String(key)).digest('hex').slice(0, 14);

/* ── business days: the same calendar the Follow-ups card uses ───────────────
 * Times here are "wall clock" times: a moment moved by the person's distance from UTC and then
 * read with the UTC methods, so the answer does not depend on where the server runs. */
const ymd = d => d.getUTCFullYear() + '-' + String(d.getUTCMonth() + 1).padStart(2, '0') + '-' + String(d.getUTCDate()).padStart(2, '0');
const holidayCache = {};
function holidays(year) {
  if (holidayCache[year]) return holidayCache[year];
  const out = new Set();
  const day = (m, d) => new Date(Date.UTC(year, m, d));
  const fixed = (m, d) => { const t = day(m, d); if (t.getUTCDay() === 6) t.setUTCDate(d - 1); else if (t.getUTCDay() === 0) t.setUTCDate(d + 1); out.add(ymd(t)); };
  const nth = (m, weekday, n) => { const t = day(m, 1); while (t.getUTCDay() !== weekday) t.setUTCDate(t.getUTCDate() + 1); t.setUTCDate(t.getUTCDate() + 7 * (n - 1)); return t; };
  const last = (m, weekday) => { const t = day(m + 1, 0); while (t.getUTCDay() !== weekday) t.setUTCDate(t.getUTCDate() - 1); return t; };
  fixed(0, 1); fixed(6, 4); fixed(11, 25);
  out.add(ymd(last(4, 1)));
  out.add(ymd(nth(8, 1, 1)));
  const thanks = nth(10, 4, 4);
  out.add(ymd(thanks));
  out.add(ymd(day(10, thanks.getUTCDate() + 1)));
  return (holidayCache[year] = out);
}
const workday = d => d.getUTCDay() !== 0 && d.getUTCDay() !== 6 && !holidays(d.getUTCFullYear()).has(ymd(d));
/** The first business day after a wall-clock moment, at the start of that day. */
function nextWorkday(ms) {
  const d = new Date(ms);
  d.setUTCHours(0, 0, 0, 0);
  do { d.setUTCDate(d.getUTCDate() + 1); } while (!workday(d));
  return d.getTime();
}

/**
 * A moment as the person's wall clock. "Today" and "the next business day" are the person's own:
 * `offset` is the browser's getTimezoneOffset() (minutes behind UTC).
 */
const local = (ms, offset) => ms - (Number(offset) || 0) * 60000;

/**
 * @param e        the project's row in OutreachProjects
 * @param recs     its properties: [{ pid, status, email, company }]
 * @param reads    the replies kept for it: [{ key, fromEmail, fromName, subject, receivedAt }]
 * @param opts     { now (ms), offset (minutes behind UTC, as the browser gives it) }
 */
function summarize(e, recs, reads, opts) {
  const now = (opts && opts.now) || Date.now();
  const offset = (opts && opts.offset) || 0;
  const drafts = parse(e.draftsJson, []);
  const completed = new Set(parse(e.completedJson, []).filter(k => typeof k === 'string'));
  const doneAt = parse(e.completedAtJson, {});
  const notes = parse(e.notesJson, {});
  const log = parse(e.followupsJson, {});
  // An email taken off the project's response report (not about this project) is not a reply to it.
  const removed = parse(e.removedRepliesJson, {}) || {};

  // The landlords: one per email and subject, as the Follow-ups card lists them.
  const threads = [];
  const byKey = new Map();
  (Array.isArray(drafts) ? drafts : []).forEach(d => {
    const email = String((d && d.email) || '').toLowerCase();
    if (!email) return;
    const subject = threadSubject(d.subject);
    const key = email + '|' + subject;
    if (byKey.has(key)) return;
    const t = { key, email, subject, name: String(d.name || ''), replyAt: 0, replyKeys: new Set() };
    byKey.set(key, t);
    threads.push(t);
  });
  // A reply is keyed by its sender and its own subject, which can be longer than the subject it
  // answers ("RE: 9 Oak St - available suites"): it belongs to the landlord with that address
  // whose subject it carries, as the page matches it.
  const threadOf = key => {
    if (byKey.has(key)) return byKey.get(key);
    const at = String(key).indexOf('|');
    if (at === -1) return null;
    const email = key.slice(0, at), subject = key.slice(at + 1);
    const mine = threads.filter(t => t.email === email);
    return mine.find(t => t.subject && subject.indexOf(t.subject) !== -1) || (mine.length === 1 ? mine[0] : null);
  };
  const heard = (key, at) => {
    if (Object.prototype.hasOwnProperty.call(removed, key)) return null;
    const t = threadOf(key);
    if (!t) return null;
    t.replyKeys.add(key);
    if (at > t.replyAt) t.replyAt = at;
    return t;
  };

  // Every trace of a reply the project keeps.
  const readByKey = new Map();
  // (An automatic reply, out of office, is kept when it is read but is not a reply: the log says which.)
  const auto = r => {
    const t = threadOf(r.key);
    const read = (log[r.key] && log[r.key].read) || (t && log[t.key] && log[t.key].read) || null;
    return !!(read && read.ooo && Math.abs(time(read.at) - time(r.receivedAt)) <= SAME_EMAIL_MS);
  };
  const kept = (reads || []).filter(r => r && r.key && !Object.prototype.hasOwnProperty.call(removed, r.key) && !auto(r));
  kept.forEach(r => { readByKey.set(r.key, r); heard(r.key, time(r.receivedAt)); });
  completed.forEach(k => heard(k, time(doneAt[keyHash(k)])));
  Object.keys(notes).forEach(k => { if (notes[k]) heard(k, 0); });
  // (a reply whose note was moved to its property's Notes was heard from all the same)
  parse(e.notesMovedJson, []).forEach(k => { if (typeof k === 'string') heard(k, 0); });
  Object.keys(log).forEach(k => {
    const entry = log[k] || {};
    if (entry.read && !entry.read.ooo) heard(k, time(entry.read.at));       // an automatic reply is not a reply
    (Array.isArray(entry.sent) ? entry.sent : []).forEach(s => { if (s && s.reply) heard(k, time(s.reply)); });
  });
  const replied = threads.filter(t => t.replyKeys.size);

  // Still to work: a reply on file that is not marked completed, or that came after the mark.
  const pending = key => {
    if (!completed.has(key)) return true;
    const mark = time(doneAt[keyHash(key)]);
    const r = readByKey.get(key);
    return !!(mark && r && time(r.receivedAt) - mark > SAME_EMAIL_MS);
  };
  const toReview = replied.filter(t => Array.from(t.replyKeys).some(pending)).length;

  // Follow-ups due, for the landlords with no reply on file.
  const created = time(e.collected ? (parse(e.collectJson, {}).since || e.createdAt) : e.createdAt);
  const today = new Date(local(now, offset)); today.setUTCHours(0, 0, 0, 0);
  const open = workday(today);
  let followupsDue = 0;
  threads.forEach(t => {
    if (t.replyKeys.size) return;
    const entry = log[t.key] || {};
    if (entry.done || entry.call) return;
    const sent = (Array.isArray(entry.sent) ? entry.sent : []).filter(s => s && s.n !== 0).map(s => time(s.at)).filter(Boolean);
    if (sent.length >= FU_MAX) return;
    const last = sent.length ? Math.max.apply(null, sent) : created;
    if (!last) return;
    if (open && today.getTime() >= nextWorkday(local(last, offset))) followupsDue++;
  });

  // The properties, by status.
  const status = { affirmative: 0, possible: 0, pending: 0, nonAffirmative: 0, none: 0 };
  (recs || []).forEach(r => {
    if (r.status === 'affirmative') status.affirmative++;
    else if (r.status === 'possible') status.possible++;
    else if (r.status === 'pending') status.pending++;
    else if (r.status === 'non-affirmative') status.nonAffirmative++;
    else status.none++;
  });

  // The newest replies on file, each with who it is from and how its properties stand.
  const byPid = new Map((recs || []).map(r => [r.pid, r]));
  const best = list => list.reduce((a, r) => ((RANK[r.status] || 0) > (RANK[a] || 0) ? r.status : a), '');
  const replies = kept.filter(r => time(r.receivedAt) && threadOf(r.key))
    .sort((a, b) => time(b.receivedAt) - time(a.receivedAt)).slice(0, LATEST)
    .map(r => {
      const email = String(r.fromEmail || '').toLowerCase();
      const read = (log[r.key] && log[r.key].read) || (log[threadOf(r.key).key] && log[threadOf(r.key).key].read) || null;
      const pids = read ? Array.from(new Set(Object.keys(read.heard || {}).concat(Object.keys(read.statuses || {})))) : [];
      let props = pids.map(p => byPid.get(p)).filter(Boolean);
      if (!props.length) props = (recs || []).filter(x => x.email && x.email === email);
      return {
        key: r.key,
        from: r.fromName || email,
        company: (props.find(x => x.company) || {}).company || '',
        status: best(props),
        at: new Date(time(r.receivedAt)).toISOString(),
      };
    });

  const latest = replied.reduce((m, t) => Math.max(m, t.replyAt), 0);
  return {
    landlords: threads.length,
    replied: replied.length,
    toReview,
    followupsDue,
    status,
    properties: (recs || []).length,
    latestReplyAt: latest ? new Date(latest).toISOString() : '',
    replies,
  };
}

/* ── reading what summarize() needs, a few columns of each row ─────────────── */
async function recordHeads(projectId) {
  const client = await store.table(records.TABLE);
  const out = [];
  const iter = client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['rowKey', 'status', 'rowJson'] } });
  for await (const e of iter) {
    const row = parse(e.rowJson, {});
    out.push({ pid: e.rowKey, status: e.status || '', email: String(row.email || '').toLowerCase(), company: String(row.leasingCompany || '') });
  }
  return out;
}
async function readHeads(projectId) {
  const client = await store.table(replyReads.TABLE);
  const out = [];
  const iter = client.listEntities({ queryOptions: { filter: `PartitionKey eq '${odata(projectId)}'`, select: ['key', 'fromEmail', 'fromName', 'subject', 'receivedAt'] } });
  for await (const e of iter) {
    if (e.key) out.push({ key: e.key, fromEmail: e.fromEmail || '', fromName: e.fromName || '', subject: e.subject || '', receivedAt: e.receivedAt || '' });
  }
  return out;
}

/**
 * The summary of each project row given, by project id. A few projects are read at a time. A
 * project whose records cannot be read is left out of the answer (the page shows it without numbers).
 */
async function summaries(rows, opts) {
  const out = new Map();
  const queue = rows.slice();
  const worker = async () => {
    for (let e = queue.shift(); e; e = queue.shift()) {
      try {
        const [recs, reads] = await Promise.all([recordHeads(e.rowKey), readHeads(e.rowKey)]);
        out.set(e.rowKey, summarize(e, recs, reads, opts));
      } catch (err) { /* this project goes without its numbers */ }
    }
  };
  await Promise.all(Array.from({ length: Math.min(8, queue.length) }, worker));
  return out;
}

module.exports = { summarize, summaries, FU_MAX, LATEST };
