'use strict';
/**
 * Error tracking: every error message a person runs into, kept so it can be looked at later,
 * and emailed to the people named in ADMIN_EMAILS the first time it happens.
 *
 * Where the reports come from:
 *   the page   an error message shown to the person, a failed sign-in, a script error, a call to
 *              this API that got no proper answer (POST /api/errors, functions/errors.js)
 *   this API   a request that ended in a 5xx (shared/http.js), with what went wrong underneath
 *
 * What is kept (the OutreachErrors table):
 *   group   one row per distinct error: its message, how often, first and last time, who met it
 *   e-{id}  one row per time it happened: when, who, which page, the browser, the detail
 *   meta    how many emails went out this hour
 * The same error is one group however often it happens: reference codes, trace ids and times
 * are left out when two messages are compared.
 *
 * Nothing a person typed, uploaded or received is kept: only the error text the tool produced.
 * No address of the computer is kept; it only keeps one sender from flooding the list.
 */
const crypto = require('crypto');
const config = require('./config');
const store = require('./store');
const mail = require('./mail');

const TABLE = process.env.ERRORS_TABLE || 'OutreachErrors';
const CLIENT_KINDS = ['message', 'signin', 'script', 'api'];
const KIND_LABEL = { message: 'Error message', signin: 'Sign-in', script: 'Script error', api: 'No answer from the server', server: 'Server error' };
const PAGE_LABEL = { home: 'Home', generate: 'Generate Emails', followup: 'Project Follow-Up', reports: 'Property Reports', sharing: 'Share', errors: 'Errors', share: 'Broker View' };
const MAX = { message: 1000, detail: 3000, where: 80, page: 40, ua: 300, who: 254, ref: 20, people: 20, events: 100, groups: 500 };

const clean = (v, max) => String(v === undefined || v === null ? '' : v)
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/g, ' ').trim().slice(0, max);
const oneLine = (v, max) => clean(v, max * 2).replace(/\s+/g, ' ').slice(0, max);

/** What two reports of the same error have in common: the message without what changes each time. */
function normalize(message) {
  return String(message || '').toLowerCase()
    .replace(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/g, '<id>')
    .replace(/\bmr-[0-9a-f]{8}\b/g, '<ref>')
    .replace(/\d{4}-\d{2}-\d{2}[t ]\d{2}:\d{2}:\d{2}(\.\d+)?z?/g, '<time>')
    .replace(/\b\d{13}-[a-z0-9]{6}\b/g, '<id>')
    .replace(/\s+/g, ' ').trim();
}
const fingerprint = (kind, message) => crypto.createHash('sha1').update(kind + '\n' + normalize(message)).digest('hex').slice(0, 24);

/* ── one sender cannot flood the list: a count per sender per hour, kept in memory ── */
let counts = new Map();   // key → { hour, n }
const hourNow = () => new Date().toISOString().slice(0, 13);
function allow(key) {
  const hour = hourNow();
  if (counts.size > 5000) counts = new Map();
  const c = counts.get(key);
  if (!c || c.hour !== hour) { counts.set(key, { hour, n: 1 }); return true; }
  c.n++;
  return c.n <= config.errors.reportsPerHour;
}

const esc = s => String(s === undefined || s === null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

function mailHtml(g, e, site) {
  const row = (label, value) => value
    ? `<tr><td style="padding:6px 16px 6px 0;color:#6b6560;font-size:13px;vertical-align:top;white-space:nowrap;">${esc(label)}</td><td style="padding:6px 0;font-size:14px;color:#000;">${value}</td></tr>`
    : '';
  const link = site ? `<p style="margin:22px 0 0;"><a href="${esc(site)}/#/errors" style="color:#074A75;font-weight:600;">Open the Errors list</a></p>` : '';
  return `<div style="font-family:'Segoe UI',Arial,sans-serif;color:#000;max-width:640px;">
<p style="margin:0 0 4px;font-size:12px;letter-spacing:.14em;text-transform:uppercase;color:#074A75;font-weight:700;">Outreach · ${esc(KIND_LABEL[g.kind] || 'Error')}</p>
<p style="margin:0 0 16px;font-size:17px;line-height:1.4;color:#074A75;font-weight:600;border-left:3px solid #F47D48;padding-left:12px;">${esc(g.message)}</p>
<table style="border-collapse:collapse;">
${row('Who', esc(e.who || 'Not signed in'))}
${row('Page', esc([PAGE_LABEL[e.page] || e.page, e.where].filter(Boolean).join(' · ')))}
${row('When', esc(e.at.replace('T', ' ').slice(0, 19) + ' UTC'))}
${row('Times seen', esc(String(g.count)) + (g.count > 1 ? ` (first ${esc(g.firstAt.replace('T', ' ').slice(0, 16))} UTC)` : ''))}
${row('Reference', esc(e.ref))}
${row('Browser', esc(e.ua))}
${row('Detail', e.detail ? `<pre style="margin:0;font-family:Consolas,monospace;font-size:12px;white-space:pre-wrap;word-break:break-word;">${esc(e.detail)}</pre>` : '')}
</table>${link}
</div>`;
}

/** May another email go out this hour? Counts it when it may. */
async function mailBudget(client) {
  const rk = 'mail-' + hourNow();
  let n = 0;
  try { n = Number((await client.getEntity('meta', rk)).count) || 0; } catch (err) { if (err.statusCode !== 404) throw err; }
  if (n >= config.errors.mailsPerHour) return false;
  await client.upsertEntity({ partitionKey: 'meta', rowKey: rk, count: n + 1 }, 'Replace');
  return true;
}

/**
 * Keep one report. entry: { kind, message, detail, where, page, ua, who, ref }; `request` is only
 * used for the site's address in the email. Returns { stored, fp, isNew, mailed }. Never throws.
 */
async function record(entry, request) {
  try {
    if (!store.isConfigured()) return { stored: false };
    const kind = KIND_LABEL[entry.kind] ? entry.kind : 'message';
    const message = oneLine(entry.message, MAX.message);
    if (!message) return { stored: false };
    const fp = fingerprint(kind, message);
    const at = new Date().toISOString();
    const e = {
      at, kind, message,
      who: clean(entry.who, MAX.who).toLowerCase(),
      page: oneLine(entry.page, MAX.page),
      where: oneLine(entry.where, MAX.where),
      detail: clean(entry.detail, MAX.detail),
      ua: oneLine(entry.ua, MAX.ua),
      ref: oneLine(entry.ref, MAX.ref),
    };
    const client = await store.table(TABLE);

    let old = null;
    try { old = await client.getEntity('group', fp); } catch (err) { if (err.statusCode !== 404) throw err; }
    let people = [];
    try { people = JSON.parse((old && old.peopleJson) || '[]'); } catch (err) { /* start again */ }
    if (!Array.isArray(people)) people = [];
    const person = e.who || 'not signed in';
    if (!people.includes(person)) people = people.concat(person).slice(-MAX.people);
    const g = {
      partitionKey: 'group', rowKey: fp, kind, message,
      count: (old ? Number(old.count) || 0 : 0) + 1,
      firstAt: (old && old.firstAt) || at, lastAt: at,
      lastWho: e.who, lastPage: e.page, lastWhere: e.where, lastRef: e.ref,
      peopleJson: JSON.stringify(people),
      mailedAt: (old && old.mailedAt) || '', mailError: (old && old.mailError) || '',
    };
    await client.upsertEntity(g, 'Replace');
    await client.upsertEntity(Object.assign({ partitionKey: 'e-' + fp, rowKey: store.newId() }, e), 'Replace');

    // The email: the first time, and again for a repeat once enough time has passed.
    let mailed = false;
    const admins = config.errors.admins;
    const due = !g.mailedAt || (Date.now() - Date.parse(g.mailedAt)) >= config.errors.mailAgainMinutes * 60000;
    if (admins.length && mail.isConfigured() && due && await mailBudget(client)) {
      let mailError = '';
      try {
        const again = g.count > 1 ? ` (${g.count} times)` : '';
        await mail.send({ to: admins, subject: `Outreach error${again}: ${message.slice(0, 120)}`, html: mailHtml(g, e, request ? mail.siteOf(request) : config.mail.siteUrl) });
        mailed = true;
      } catch (err) {
        mailError = oneLine(err && err.message, 300);
      }
      // mailedAt is set either way, so a mailbox that refuses is not tried again for every report
      await client.upsertEntity({ partitionKey: 'group', rowKey: fp, mailedAt: at, mailError }, 'Merge');
    }
    return { stored: true, fp, isNew: !old, mailed };
  } catch (err) {
    return { stored: false, error: String(err && err.message) };
  }
}

const groupOut = g => {
  let people = [];
  try { people = JSON.parse(g.peopleJson || '[]'); } catch (err) { /* none */ }
  return {
    id: g.rowKey, kind: g.kind, kindLabel: KIND_LABEL[g.kind] || 'Error', message: g.message, count: Number(g.count) || 0,
    firstAt: g.firstAt, lastAt: g.lastAt, lastWho: g.lastWho || '', lastPage: g.lastPage || '', lastWhere: g.lastWhere || '', lastRef: g.lastRef || '',
    people: Array.isArray(people) ? people : [], mailedAt: g.mailedAt || '', mailError: g.mailError || '',
  };
};

/** Every distinct error, the latest first. */
async function list() {
  const client = await store.table(TABLE);
  const out = [];
  for await (const g of client.listEntities({ queryOptions: { filter: "PartitionKey eq 'group'" } })) {
    out.push(groupOut(g));
    if (out.length >= MAX.groups) break;
  }
  return out.sort((a, b) => (a.lastAt < b.lastAt ? 1 : -1));
}

const validId = id => /^[0-9a-f]{24}$/.test(String(id || ''));

/** The times one error happened, the latest first. */
async function events(id) {
  const client = await store.table(TABLE);
  const out = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq 'e-${id}'` } })) {
    out.push({ at: e.at, who: e.who || '', page: e.page || '', where: e.where || '', detail: e.detail || '', ua: e.ua || '', ref: e.ref || '', message: e.message || '' });
    if (out.length >= MAX.events) break;
  }
  return out;
}

/** Take one error off the list, with every time it happened. */
async function clear(id) {
  const client = await store.table(TABLE);
  const keys = [];
  for await (const e of client.listEntities({ queryOptions: { filter: `PartitionKey eq 'e-${id}'` } })) keys.push(e.rowKey);
  for (let i = 0; i < keys.length; i += 100) {
    await client.submitTransaction(keys.slice(i, i + 100).map(rowKey => ['delete', { partitionKey: 'e-' + id, rowKey }]));
  }
  try { await client.deleteEntity('group', id); } catch (err) { if (err.statusCode !== 404) throw err; }
}

async function clearAll() {
  const all = await list();
  for (const g of all) await clear(g.id);
  return all.length;
}

module.exports = {
  record, list, events, clear, clearAll, allow, validId, fingerprint, normalize, CLIENT_KINDS, MAX,
  isAdmin: user => !!(user && user.email && config.errors.admins.includes(user.email)),
  _reset: () => { counts = new Map(); },
};
