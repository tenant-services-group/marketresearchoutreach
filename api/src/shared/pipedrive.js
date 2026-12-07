'use strict';
/**
 * Pipedrive: each person connects their own account, and the people they own are read from it.
 *
 * Connecting is Pipedrive's standard approval flow (OAuth 2.0). The page sends the person to
 * Pipedrive, Pipedrive sends them back with a one-time code, and that code is exchanged here,
 * with the app's secret, for the tokens that let this API read on the person's behalf. The
 * tokens never go to the browser. They are kept per person in the OutreachPipedrive table,
 * encrypted with a key made from the app's secret, and are removed by Disconnect.
 *
 * Requires two App Settings on the Static Web App (from the app registered in Pipedrive's
 * Developer Hub): PIPEDRIVE_CLIENT_ID and PIPEDRIVE_CLIENT_SECRET. The app needs read access
 * to contacts and nothing else; this file only ever reads.
 */
const crypto = require('crypto');
const config = require('./config');
const store = require('./store');
const { HttpError } = require('./http');

const TABLE = process.env.PIPEDRIVE_TABLE || 'OutreachPipedrive';
const PARTITION = 'user';
const EARLY = 2 * 60 * 1000;      // a token this close to its end is renewed before it is used
const ORG_BATCH = 100;            // organization names are looked up this many at a time
const EMAIL_RE = /^[^\s@<>(),;:"]+@[^\s@<>(),;:"]+\.[^\s@<>(),;:"]+$/;

const cfg = () => config.pipedrive;
const isConfigured = () => !!(cfg().clientId && cfg().clientSecret);

const notSetUp = () => new HttpError(503, 'Pipedrive is not set up on this site yet.', 'PIPEDRIVE_CLIENT_ID / PIPEDRIVE_CLIENT_SECRET are missing.');
const reconnect = detail => { const e = new HttpError(409, 'Pipedrive needs to be connected again.', detail); e.code = 'pipedrive_reconnect'; return e; };
const clean = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);

/* ── the stored tokens, encrypted ─────────────────────────────────────────── */
const key = () => crypto.createHash('sha256').update('outreach-pipedrive-tokens:' + cfg().clientSecret).digest();
function seal(obj) {
  const iv = crypto.randomBytes(12);
  const c = crypto.createCipheriv('aes-256-gcm', key(), iv);
  const body = Buffer.concat([c.update(JSON.stringify(obj), 'utf8'), c.final()]);
  return Buffer.concat([iv, c.getAuthTag(), body]).toString('base64');
}
function unseal(text) {
  try {
    const buf = Buffer.from(String(text || ''), 'base64');
    const d = crypto.createDecipheriv('aes-256-gcm', key(), buf.subarray(0, 12));
    d.setAuthTag(buf.subarray(12, 28));
    return JSON.parse(Buffer.concat([d.update(buf.subarray(28)), d.final()]).toString('utf8'));
  } catch (e) {
    return null;   // written under another secret, or damaged: the person connects again
  }
}

/* ── calls to Pipedrive ───────────────────────────────────────────────────── */
async function call(url, opts, what) {
  let res;
  try {
    res = await fetch(url, Object.assign({ signal: AbortSignal.timeout(cfg().timeoutMs) }, opts));
  } catch (err) {
    throw new HttpError(502, 'Pipedrive could not be reached just now. Try again in a minute.', `${what}: ${err && err.message}`);
  }
  const text = await res.text();
  let body = null;
  try { body = JSON.parse(text); } catch (e) { /* not JSON: handled by the caller through status */ }
  return { status: res.status, body, text };
}

/** Where an account's API lives: the address Pipedrive gave for it, and only ever a Pipedrive one. */
function apiDomain(given) {
  if (cfg().apiBase) return cfg().apiBase;
  const m = /^https:\/\/([a-z0-9-]+\.)*pipedrive\.com$/i.exec(String(given || '').trim().replace(/\/+$/, ''));
  return m ? m[0].toLowerCase() : 'https://api.pipedrive.com';
}

async function tokenCall(params, what) {
  const basic = Buffer.from(`${cfg().clientId}:${cfg().clientSecret}`).toString('base64');
  const r = await call(`${cfg().oauthBase}/oauth/token`, {
    method: 'POST',
    headers: { Authorization: `Basic ${basic}`, 'Content-Type': 'application/x-www-form-urlencoded', Accept: 'application/json' },
    body: new URLSearchParams(params).toString(),
  }, what);
  return r;
}

const tokenDetail = r => `HTTP ${r.status} ${clean(r.body && (r.body.error_description || r.body.message || r.body.error) || r.text, 200)}`;

/* ── the connection of one person ─────────────────────────────────────────── */
async function readRow(userId) {
  const client = await store.table(TABLE);
  try {
    return await client.getEntity(PARTITION, userId);
  } catch (err) {
    if (err.statusCode === 404) return null;
    throw err;
  }
}

function account(row) {
  return { name: row.pdName || '', email: row.pdEmail || '', company: row.pdCompany || '', connectedAt: row.connectedAt || '' };
}

/** { connected, account } for the status line. A row that cannot be read counts as not connected. */
async function status(user) {
  if (!isConfigured()) return { configured: false, connected: false };
  const row = await readRow(user.id);
  if (!row || !unseal(row.tok)) return { configured: true, connected: false };
  return { configured: true, connected: true, account: account(row) };
}

async function saveTokens(user, tokens, about) {
  const client = await store.table(TABLE);
  const row = Object.assign({
    partitionKey: PARTITION,
    rowKey: user.id,
    email: user.email,
    tok: seal({ access: tokens.access, refresh: tokens.refresh }),
    expiresAt: tokens.expiresAt,
    apiDomain: tokens.apiDomain,
  }, about || {});
  await client.upsertEntity(row, 'Merge');
  return row;
}

function readTokens(body, keep) {
  const access = String((body && body.access_token) || '');
  const refresh = String((body && body.refresh_token) || (keep && keep.refresh) || '');
  if (!access || !refresh) return null;
  const secs = Number(body.expires_in);
  return {
    access, refresh,
    expiresAt: Date.now() + (Number.isFinite(secs) && secs > 0 ? secs : 3600) * 1000,
    apiDomain: apiDomain(body.api_domain || (keep && keep.apiDomain)),
  };
}

/** The address Pipedrive sends the person back to. It has to be this site's own callback page. */
function checkRedirect(uri) {
  const m = /^(https:\/\/[A-Za-z0-9.-]+(?::\d+)?|http:\/\/(?:localhost|127\.0\.0\.1)(?::\d+)?)\/pipedrive-callback\.html$/.exec(String(uri || ''));
  if (!m) throw new HttpError(400, 'Pipedrive could not be connected from this address.', 'redirect: not the callback page');
  return m[0];
}

/** Finish connecting: trade the one-time code for tokens, and note whose account it is. */
async function connect(user, code, redirectUri) {
  if (!isConfigured()) throw notSetUp();
  code = String(code || '').trim();
  if (!code || code.length > 2000) throw new HttpError(400, 'Pipedrive did not send an approval. Click Connect to Pipedrive and try again.');
  const r = await tokenCall({ grant_type: 'authorization_code', code, redirect_uri: checkRedirect(redirectUri) }, 'token');
  const tokens = r.status === 200 ? readTokens(r.body) : null;
  if (!tokens) {
    if (r.status >= 500) throw new HttpError(502, 'Pipedrive could not be reached just now. Try again in a minute.', 'token: ' + tokenDetail(r));
    throw new HttpError(400, 'Pipedrive did not accept the approval. Click Connect to Pipedrive and try again.', 'token: ' + tokenDetail(r));
  }
  const me = await call(`${tokens.apiDomain}/api/v1/users/me`, { headers: { Authorization: `Bearer ${tokens.access}`, Accept: 'application/json' } }, 'users/me');
  const d = me.status === 200 && me.body && me.body.data;
  const pdUserId = d && Number(d.id);
  if (!pdUserId) throw new HttpError(502, 'Pipedrive was approved, but your account could not be read. Try again in a minute.', `users/me: HTTP ${me.status} ${clean(me.text, 200)}`);
  const row = await saveTokens(user, tokens, {
    pdUserId, pdName: clean(d.name, 120), pdEmail: clean(d.email, 254).toLowerCase(), pdCompany: clean(d.company_name, 120),
    connectedAt: new Date().toISOString(),
  });
  return account(row);
}

async function forget(user) {
  const client = await store.table(TABLE);
  try { await client.deleteEntity(PARTITION, user.id); } catch (err) { if (err.statusCode !== 404) throw err; }
}

/** Disconnect: the tokens are deleted here, and Pipedrive is asked to cancel them (best effort). */
async function disconnect(user) {
  const row = await readRow(user.id);
  const tokens = row && isConfigured() ? unseal(row.tok) : null;
  await forget(user);
  if (tokens && tokens.refresh) {
    const basic = Buffer.from(`${cfg().clientId}:${cfg().clientSecret}`).toString('base64');
    try {
      await call(`${cfg().oauthBase}/oauth/revoke`, {
        method: 'POST',
        headers: { Authorization: `Basic ${basic}`, 'Content-Type': 'application/x-www-form-urlencoded' },
        body: new URLSearchParams({ token: tokens.refresh, token_type_hint: 'refresh_token' }).toString(),
      }, 'revoke');
    } catch (e) { /* the tokens are gone from here either way */ }
  }
}

/** A person's connection, ready to use: { access, apiDomain, pdUserId }. Renews the token when it is due. */
async function session(user, forceRenew) {
  if (!isConfigured()) throw notSetUp();
  const row = await readRow(user.id);
  const tokens = row ? unseal(row.tok) : null;
  if (!row || !tokens || !row.pdUserId) throw reconnect('no stored connection');
  const base = { apiDomain: apiDomain(row.apiDomain), pdUserId: Number(row.pdUserId) };
  if (!forceRenew && Number(row.expiresAt) - Date.now() > EARLY) return Object.assign({ access: tokens.access }, base);

  const r = await tokenCall({ grant_type: 'refresh_token', refresh_token: tokens.refresh }, 'refresh');
  const next = r.status === 200 ? readTokens(r.body, { refresh: tokens.refresh, apiDomain: row.apiDomain }) : null;
  if (!next) {
    if (r.status >= 500 || r.status === 429) throw new HttpError(502, 'Pipedrive could not be reached just now. Try again in a minute.', 'refresh: ' + tokenDetail(r));
    await forget(user);                 // the approval was withdrawn in Pipedrive, or has lapsed
    throw reconnect('refresh: ' + tokenDetail(r));
  }
  await saveTokens(user, next);
  return { access: next.access, apiDomain: next.apiDomain, pdUserId: base.pdUserId };
}

/** GET on the account's API. A token Pipedrive no longer accepts is renewed once and the call repeated. */
async function apiGet(user, s, path, what) {
  const get = sess => call(sess.apiDomain + path, { headers: { Authorization: `Bearer ${sess.access}`, Accept: 'application/json' } }, what);
  let r = await get(s);
  if (r.status === 401) {
    Object.assign(s, await session(user, true));
    r = await get(s);
    if (r.status === 401) { await forget(user); throw reconnect(`${what}: HTTP 401 after renewing`); }
  }
  if (r.status === 429) throw new HttpError(429, 'Pipedrive is limiting requests just now. Wait a minute and try again.', `${what}: HTTP 429`);
  if (r.status === 403) throw new HttpError(403, 'Your Pipedrive account does not allow reading contacts through this app.', `${what}: HTTP 403 ${clean(r.text, 200)}`);
  return r;
}

/* ── a person, as the page shows one ──────────────────────────────────────── */
function emailOf(p) {
  const list = Array.isArray(p.emails) ? p.emails : Array.isArray(p.email) ? p.email : (p.email ? [{ value: p.email, primary: true }] : []);
  const values = list.filter(e => e && typeof e === 'object' ? e.value : e)
    .map(e => (typeof e === 'object' ? { value: clean(e.value, 254), primary: !!e.primary } : { value: clean(e, 254), primary: false }))
    .filter(e => EMAIL_RE.test(e.value));
  const pick = values.find(e => e.primary) || values[0];
  return pick ? pick.value : '';
}
const orgIdOf = p => {
  const o = p.org_id;
  const id = o && typeof o === 'object' ? o.value : o;
  return Number.isInteger(Number(id)) && Number(id) > 0 ? Number(id) : 0;
};
const orgNameOf = p => clean(p.org_name || (p.org_id && typeof p.org_id === 'object' ? p.org_id.name : ''), 200);

function shape(p, orgNames) {
  let first = clean(p.first_name, 80), last = clean(p.last_name, 80);
  if (!first && !last) {
    const bits = clean(p.name, 160).split(' ');
    first = bits[0] || '';
    last = bits.slice(1).join(' ');
  }
  return {
    id: String(p.id),
    firstName: first,
    lastName: last,
    company: orgNameOf(p) || orgNames.get(orgIdOf(p)) || '',
    email: emailOf(p),
  };
}

/** Names of the organizations on one page of people. A lookup that fails leaves the company blank. */
async function organizationNames(user, s, people) {
  const names = new Map();
  const ids = Array.from(new Set(people.filter(p => !orgNameOf(p)).map(orgIdOf).filter(Boolean)));
  let failed = false;
  for (let i = 0; i < ids.length; i += ORG_BATCH) {
    const batch = ids.slice(i, i + ORG_BATCH);
    const r = await apiGet(user, s, `/api/v2/organizations?ids=${batch.join(',')}&limit=${ORG_BATCH}`, 'organizations');
    const list = r.status === 200 && r.body && Array.isArray(r.body.data) ? r.body.data : null;
    if (!list) { failed = true; continue; }
    for (const o of list) if (o && o.id != null) names.set(Number(o.id), clean(o.name, 200));
  }
  return { names, failed };
}

/**
 * One page of the people the connected person owns.
 *   → { people: [{ id, firstName, lastName, company, email }], noEmail, unsubscribed, next, companiesMissing }
 * People without an email address, and people who unsubscribed in Pipedrive, are counted and left out.
 */
async function people(user, cursor) {
  const s = await session(user);
  const q = new URLSearchParams({ owner_id: String(s.pdUserId), limit: String(cfg().pageSize) });
  if (cursor) q.set('cursor', String(cursor).slice(0, 500));
  // The consent field is only there on accounts with Campaigns; an account that refuses it is asked again without.
  let r = await apiGet(user, s, `/api/v2/persons?${q}&include_fields=marketing_status`, 'persons');
  if (r.status === 400) r = await apiGet(user, s, `/api/v2/persons?${q}`, 'persons');
  const list = r.status === 200 && r.body && Array.isArray(r.body.data) ? r.body.data : null;
  if (!list) throw new HttpError(502, 'Pipedrive did not return your contacts. Try again in a minute.', `persons: HTTP ${r.status} ${clean(r.text, 200)}`);

  // Only the connected person's own: a page is never trusted to have been filtered for us.
  const mine = list.filter(p => p && p.id != null && (p.owner_id == null || Number(typeof p.owner_id === 'object' ? p.owner_id.id || p.owner_id.value : p.owner_id) === s.pdUserId));
  const orgs = await organizationNames(user, s, mine);
  const out = [];
  let noEmail = 0, unsubscribed = 0;
  for (const p of mine) {
    if (String(p.marketing_status || '').toLowerCase() === 'unsubscribed') { unsubscribed++; continue; }
    const person = shape(p, orgs.names);
    if (!person.email) { noEmail++; continue; }
    out.push(person);
  }
  const more = r.body.additional_data && r.body.additional_data.next_cursor;
  return { people: out, noEmail, unsubscribed, next: more ? String(more) : null, companiesMissing: orgs.failed };
}

module.exports = { isConfigured, status, connect, disconnect, people, _apiDomain: apiDomain, _checkRedirect: checkRedirect };
