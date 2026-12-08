'use strict';
/**
 * Email through Microsoft Graph, sent as an application (no signed-in user): one `sendMail`
 * call from the mailbox named in GRAPH_SENDER_UPN. It needs an app registration with the
 * Application permission Mail.Send (not Delegated) and admin consent. Optional: with any
 * setting missing nothing is sent and nothing fails.
 *
 * A token is kept until shortly before it expires. A send never takes longer than a few
 * seconds; whoever calls decides what a failure means.
 */
const config = require('./config');

const isConfigured = () => !!(config.mail.tenantId && config.mail.clientId && config.mail.clientSecret && config.mail.sender);

let cached = { token: '', until: 0 };

async function timed(url, options, ms) {
  const ctl = new AbortController();
  const tm = setTimeout(() => ctl.abort(), ms);
  try { return await fetch(url, Object.assign({ signal: ctl.signal }, options)); }
  finally { clearTimeout(tm); }
}

async function getToken() {
  if (cached.token && Date.now() < cached.until) return cached.token;
  const m = config.mail;
  const res = await timed(`${m.login}/${encodeURIComponent(m.tenantId)}/oauth2/v2.0/token`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: m.clientId, client_secret: m.clientSecret, scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' }).toString(),
  }, 5000);
  const data = await res.json().catch(() => null);
  if (!res.ok || !data || !data.access_token) {
    throw new Error(`Graph sign-in failed: ${res.status} ${String((data && (data.error_description || data.error)) || '').slice(0, 300)}`);
  }
  cached = { token: data.access_token, until: Date.now() + Math.max(60, (Number(data.expires_in) || 3600) - 300) * 1000 };
  return cached.token;
}

/** Where the tool is on the web, for the link in a message. */
function siteOf(request) {
  if (config.mail.siteUrl) return config.mail.siteUrl;
  try { return new URL(request.headers.get('x-ms-original-url') || request.url).origin; } catch (e) { return ''; }
}

/** Send one message. `to` is a list of addresses; `html` is the whole body. Throws with Graph's own words on failure. */
async function send({ to, subject, html }) {
  if (!isConfigured()) throw new Error('Email is not configured.');
  const list = Array.from(new Set((to || []).map(a => String(a || '').trim().toLowerCase()).filter(Boolean))).slice(0, 20);
  if (!list.length) return { sent: 0 };
  const token = await getToken();
  const res = await timed(`${config.mail.graph}/users/${encodeURIComponent(config.mail.sender)}/sendMail`, {
    method: 'POST',
    headers: { Authorization: `Bearer ${token}`, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      message: {
        subject: String(subject || '').slice(0, 240),
        body: { contentType: 'HTML', content: html },
        toRecipients: list.map(address => ({ emailAddress: { address } })),
      },
      saveToSentItems: false,
    }),
  }, 6000);
  if (!res.ok) {
    if (res.status === 401) cached = { token: '', until: 0 };
    throw new Error(`Graph sendMail failed: ${res.status} ${(await res.text().catch(() => '')).slice(0, 300)}`);
  }
  return { sent: list.length };
}

module.exports = { isConfigured, send, siteOf };
