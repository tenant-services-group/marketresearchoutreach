'use strict';
/**
 * Response helpers and the shared error wrapper.
 *
 * SWA managed functions have no log stream, so every error response carries a
 * reference ID and — when DEBUG_RESPONSE=true — the underlying error text.
 */
const crypto = require('crypto');
const config = require('./config');

class HttpError extends Error {
  constructor(status, message, detail) {
    super(message);
    this.status = status;
    this.detail = detail;
  }
}

const refId = () => 'MR-' + crypto.randomBytes(4).toString('hex').toUpperCase();

function json(status, body, headers) {
  return {
    status,
    headers: Object.assign({ 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }, headers || {}),
    body: JSON.stringify(body),
  };
}

/**
 * A request that ended in a 5xx goes on the Errors list (shared/errorlog.js) with what went wrong
 * underneath, under the same reference the person is shown. It never changes the answer, and it
 * never holds the answer up for long. The routes written before `handle` call it from their own
 * catch, with the message they show (`shown`) and no reference.
 */
async function track(request, status, ref, err, shown) {
  try {
    let route = '';
    try { route = new URL(request.url).pathname.replace(/\/\d{13}-[a-z0-9]{6}/g, '/:id').replace(/\/[A-Za-z0-9_-]{16,}/g, '/:id'); } catch (e) { /* unknown */ }
    if (/^\/api\/errors(\/|$)/.test(route)) return;   // the list's own failures do not go on the list
    const errorlog = require('./errorlog');
    let who = '';
    if (request.headers.get('x-tsg-auth')) { try { who = (await require('./auth').requireUser(request)).email; } catch (e) { /* not signed in */ } }
    const work = errorlog.record({
      kind: 'server',
      message: `${request.method} ${route} answered ${status}: ${shown || (err instanceof HttpError || status === 503 ? err.message : 'Something went wrong.')}`,
      detail: String((err && (err.stack || err.detail || err.message)) || err),
      ref, who, ua: request.headers.get('user-agent'), where: route,
    }, request);
    await Promise.race([work, new Promise(resolve => setTimeout(resolve, 6000))]);
  } catch (e) { /* tracking never gets in the way */ }
}

/** Wrap a handler: uniform JSON errors with a reference ID and optional debug detail. */
function handle(fn) {
  return async (request, context) => {
    try {
      return await fn(request, context);
    } catch (err) {
      // Storage and Monday helpers written before this wrapper mark "not set up" with statusCode 503.
      const status = err instanceof HttpError ? err.status : (err && err.statusCode === 503 ? 503 : 500);
      const ref = refId();
      if (status >= 500) context.error(`[${ref}] ${err && err.stack ? err.stack : err}`);
      if (status >= 500) await track(request, status, ref, err);
      const plain = err instanceof HttpError || status === 503;
      return json(status, {
        ok: false,
        error: plain ? `${err.message}${status >= 500 ? ` Reference ${ref}.` : ''}` : `Something went wrong. Reference ${ref}.`,
        code: err && err.code && typeof err.code === 'string' ? err.code : undefined,
        ref,
        debug: config.debug ? String((err && (err.detail || err.message)) || err).slice(0, 600) : undefined,
      });
    }
  };
}

/** Read the raw body with a hard size cap. */
async function readBody(request, maxBytes) {
  const declared = parseInt(request.headers.get('content-length') || '0', 10);
  if (declared && declared > maxBytes) throw new HttpError(413, `File exceeds the ${Math.round(maxBytes / 1048576)} MB limit.`);
  const buf = Buffer.from(await request.arrayBuffer());
  if (buf.length > maxBytes) throw new HttpError(413, `File exceeds the ${Math.round(maxBytes / 1048576)} MB limit.`);
  if (!buf.length) throw new HttpError(400, 'The file is empty.');
  return buf;
}

async function readJson(request, maxBytes) {
  const buf = await readBody(request, maxBytes);
  try {
    const data = JSON.parse(buf.toString('utf8'));
    if (!data || typeof data !== 'object') throw new Error('not an object');
    return data;
  } catch (e) {
    throw new HttpError(400, 'Invalid request body.');
  }
}

module.exports = { HttpError, json, handle, readBody, readJson, refId, track };
