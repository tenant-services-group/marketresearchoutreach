'use strict';
/**
 * /api/errors — error tracking (shared/errorlog.js).
 *
 *   POST   /api/errors            { kind, message, detail?, where?, page? } → { ok }
 *          What the page sends when a person runs into an error. Open, because a failed
 *          sign-in is one of the errors: the person is named when the page sends its sign-in,
 *          and "not signed in" otherwise. Small, and limited per sender per hour.
 *   GET    /api/errors/access     → { ok, admin, mail }        (signed in) may this person open the list?
 *   GET    /api/errors            → { ok, errors: [...], mail } (ADMIN_EMAILS) every distinct error, latest first
 *   GET    /api/errors/{id}       → { ok, events: [...] }       (ADMIN_EMAILS) the times one error happened
 *   DELETE /api/errors/{id}       → { ok }                      (ADMIN_EMAILS) take one off the list
 *   DELETE /api/errors            → { ok, cleared }             (ADMIN_EMAILS) clear the list
 */
const { app } = require('@azure/functions');
const config = require('../shared/config');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');
const errorlog = require('../shared/errorlog');
const mail = require('../shared/mail');
const store = require('../shared/store');

const mailState = () => ({ configured: mail.isConfigured(), to: config.errors.admins.length });

async function admin(request) {
  const user = await requireUser(request);
  if (!errorlog.isAdmin(user)) throw new HttpError(403, 'The Errors list is open only to the people named in the site’s ADMIN_EMAILS setting.');
  return user;
}

app.http('errors', {
  route: 'errors/{id?}',
  methods: ['GET', 'POST', 'DELETE'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const id = String(request.params.id || '');

    if (request.method === 'POST') {
      if (id) throw new HttpError(404, 'Unknown action.');
      // A header of the page's own: another site cannot send one without asking first.
      if (request.headers.get('x-tsg-report') !== '1') throw new HttpError(400, 'Not a report from the page.');
      let body;
      try { body = await readJson(request, 8 * 1024); } catch (err) { throw new HttpError(400, 'Invalid report.'); }
      if (!errorlog.CLIENT_KINDS.includes(body.kind)) throw new HttpError(400, 'Unknown kind of report.');
      if (typeof body.message !== 'string' || !body.message.trim()) throw new HttpError(400, 'A report needs a message.');
      // Who it is, when the page sent its sign-in with the report. A report is taken without one.
      let user = null;
      if (request.headers.get('x-tsg-auth')) { try { user = await requireUser(request); } catch (err) { /* not signed in */ } }
      const sender = user ? 'u:' + user.id : 'a:' + String(request.headers.get('x-forwarded-for') || '').split(',')[0].trim().slice(0, 60);
      if (!errorlog.allow(sender)) throw new HttpError(429, 'Too many reports this hour.');
      const result = await errorlog.record({
        kind: body.kind, message: body.message, detail: body.detail, where: body.where, page: body.page,
        ua: request.headers.get('user-agent'), who: user ? user.email : '',
      }, request);
      return json(200, { ok: true, stored: !!result.stored });
    }

    if (request.method === 'GET' && id === 'access') {
      const user = await requireUser(request);
      return json(200, { ok: true, admin: errorlog.isAdmin(user) && store.isConfigured(), mail: mailState() });
    }

    await admin(request);
    if (request.method === 'GET' && !id) return json(200, { ok: true, errors: await errorlog.list(), mail: mailState() });
    if (id && !errorlog.validId(id)) throw new HttpError(404, 'No such error.');
    if (request.method === 'GET') return json(200, { ok: true, events: await errorlog.events(id) });
    if (request.method === 'DELETE' && id) { await errorlog.clear(id); return json(200, { ok: true }); }
    if (request.method === 'DELETE') return json(200, { ok: true, cleared: await errorlog.clearAll() });
    throw new HttpError(404, 'Unknown action.');
  }),
});
