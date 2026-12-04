'use strict';
/**
 * Who is calling: the signed-in TSG user, or a 401.
 *
 * The page signs in with Microsoft (the Entra app registration in ENTRA_CLIENT_ID /
 * ENTRA_TENANT_ID) and sends the ID token it was given with every API call, in the
 * X-TSG-Auth header. (Static Web Apps replaces the Authorization header on its way
 * to a managed function, so the token travels under a name of its own.)
 *
 * The token is checked here, on every call, against the tenant's published signing
 * keys: its signature, that it was issued by the TSG tenant for this app, and that it
 * has not expired. Nothing about the caller is taken from the request body.
 */
const crypto = require('crypto');
const config = require('./config');
const { HttpError } = require('./http');

const SKEW = 300;                       // seconds of clock difference allowed
const KEYS_TTL = 6 * 60 * 60 * 1000;    // signing keys are kept six hours
const KEYS_RETRY = 60 * 1000;           // an unknown key id re-reads them at most once a minute

let keys = { at: 0, byKid: new Map() };

const isConfigured = () => !!(config.entra.clientId && config.entra.tenantId);

async function loadKeys() {
  const url = `${config.entra.authority}/${encodeURIComponent(config.entra.tenantId)}/discovery/v2.0/keys`;
  let res;
  try {
    res = await fetch(url, { signal: AbortSignal.timeout(10000) });
  } catch (err) {
    throw new HttpError(503, 'Sign-in could not be checked just now. Try again in a minute.', `keys: ${err && err.message}`);
  }
  if (!res.ok) throw new HttpError(503, 'Sign-in could not be checked just now. Try again in a minute.', `keys: HTTP ${res.status}`);
  const body = await res.json().catch(() => null);
  const byKid = new Map();
  for (const k of (body && Array.isArray(body.keys) ? body.keys : [])) {
    if (!k || k.kty !== 'RSA' || !k.kid || !k.n || !k.e) continue;
    try { byKid.set(k.kid, crypto.createPublicKey({ key: { kty: 'RSA', n: k.n, e: k.e }, format: 'jwk' })); } catch (e) { /* skip a key that cannot be read */ }
  }
  if (!byKid.size) throw new HttpError(503, 'Sign-in could not be checked just now. Try again in a minute.', 'keys: none usable');
  keys = { at: Date.now(), byKid };
}

async function keyFor(kid) {
  const age = Date.now() - keys.at;
  if (!keys.byKid.size || age > KEYS_TTL) await loadKeys();
  else if (!keys.byKid.has(kid) && age > KEYS_RETRY) await loadKeys();   // the tenant rolled its keys
  return keys.byKid.get(kid) || null;
}

const part = s => JSON.parse(Buffer.from(s, 'base64url').toString('utf8'));
const signedOut = detail => { const e = new HttpError(401, 'Sign in to continue.', detail); e.code = 'signin'; return e; };

/** The verified claims of an ID token, or a 401 saying (in debug) what was wrong with it. */
async function verify(token) {
  const bits = String(token || '').split('.');
  if (bits.length !== 3 || token.length > 8000) throw signedOut('token: not a JWT');
  let header, claims;
  try { header = part(bits[0]); claims = part(bits[1]); } catch (e) { throw signedOut('token: unreadable'); }
  if (!header || header.alg !== 'RS256' || !header.kid) throw signedOut('token: unexpected algorithm');
  const key = await keyFor(String(header.kid));
  if (!key) throw signedOut('token: unknown signing key');
  const good = crypto.verify('RSA-SHA256', Buffer.from(`${bits[0]}.${bits[1]}`), key, Buffer.from(bits[2], 'base64url'));
  if (!good) throw signedOut('token: bad signature');

  const now = Math.floor(Date.now() / 1000);
  const tenant = config.entra.tenantId.toLowerCase();
  if (!claims || claims.aud !== config.entra.clientId) throw signedOut('token: issued for another app');
  if (String(claims.tid || '').toLowerCase() !== tenant) throw signedOut('token: another tenant');
  if (String(claims.iss || '').toLowerCase() !== `https://login.microsoftonline.com/${tenant}/v2.0`) throw signedOut('token: unexpected issuer');
  if (!(claims.exp > now - SKEW)) throw signedOut('token: expired');
  if (claims.nbf && claims.nbf > now + SKEW) throw signedOut('token: not yet valid');
  return claims;
}

/** The signed-in TSG user — { id, email, name } — or a 401/403/503. */
async function requireUser(request) {
  if (!isConfigured()) {
    throw new HttpError(503, 'Microsoft sign-in is not set up yet. Add ENTRA_CLIENT_ID and ENTRA_TENANT_ID in the Static Web App settings.', 'ENTRA_CLIENT_ID / ENTRA_TENANT_ID are missing.');
  }
  const token = String(request.headers.get('x-tsg-auth') || '').replace(/^Bearer\s+/i, '').trim();
  if (!token) throw signedOut('no token');
  const claims = await verify(token);
  const email = String(claims.preferred_username || claims.email || claims.upn || '').trim().toLowerCase().slice(0, 254);
  const id = String(claims.oid || claims.sub || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 80);
  if (!id || !email) throw signedOut('token: no user in it');
  const domains = config.entra.allowedEmailDomains;
  if (domains.length && !domains.includes(email.split('@')[1] || '')) {
    throw new HttpError(403, 'This account is not permitted to use this tool.');
  }
  return { id, email, name: String(claims.name || '').slice(0, 120) };
}

module.exports = { requireUser, verify, isConfigured, _resetKeys: () => { keys = { at: 0, byKid: new Map() }; } };
