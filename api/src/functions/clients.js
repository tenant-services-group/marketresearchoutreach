'use strict';
/**
 * /api/clients — the Client Profiles (signed-in TSG users only): what the team knows about each client,
 * kept by an admin in the Market Survey tool and read from that tool's storage (shared/surveylink.js).
 * Read only: nothing is written there, and nothing of a profile is stored here.
 *
 *   GET /api/clients        → { ok, connected, clients: [{ id, name, aka, asset, updatedAt }] }
 *   GET /api/clients/{id}   → { ok, client: { id, name, aka, asset, notes, comments, req, updatedAt } }
 *
 * /api/templates — the team's outreach email templates, kept with the profiles (shared/emailtemplates.js):
 *
 *   GET  /api/templates     → { ok, connected, canSave, general: [template], clients: [{ key, name, templates }] }
 *   POST /api/templates     { client, type, body, fields?, replace? } → { ok, template, client: { key, name } }
 *                           An email a person pasted or uploaded, kept as that client's template for a project type.
 *                           The one thing this tool writes to that storage. 409 with code `exists` when the client
 *                           has one for the type (send `replace: true` to put this one in its place; the old one is
 *                           kept as its earlier version), and with code `readonly` when this site's connection to
 *                           that storage may only read. Changing and removing templates is an admin's, in that tool.
 *
 * `comments` is what the client's survey Comments should include: the page shows it over a property's
 * Notes. Without SURVEY_STORAGE_CONNECTION_STRING: { ok, connected: false, clients: [] }, and the page
 * has no Client Profile button.
 */
const { app } = require('@azure/functions');
const surveylink = require('../shared/surveylink');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle } = require('../shared/http');

const unread = err => new HttpError(502, 'The client profiles could not be read from the Market Survey tool. Check SURVEY_STORAGE_CONNECTION_STRING and SURVEY_CONTAINER.', String((err && err.message) || err));

app.http('clientsList', {
  route: 'clients',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    if (!surveylink.isConfigured()) return json(200, { ok: true, connected: false, clients: [] });
    let clients;
    try { clients = await surveylink.profiles(); } catch (err) { throw unread(err); }
    return json(200, { ok: true, connected: true, clients });
  }),
});

app.http('clientsItem', {
  route: 'clients/{id}',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    if (!surveylink.isConfigured()) throw new HttpError(404, 'Client profile not found.');
    let client;
    try { client = await surveylink.profile(String(request.params.id || '').toLowerCase()); } catch (err) { throw unread(err); }
    if (!client) throw new HttpError(404, 'Client profile not found.');
    return json(200, { ok: true, client });
  }),
});

/** A refusal of shared/emailtemplates.js, as this API answers one. */
function answer(err) {
  if (!err || err instanceof HttpError || !err.status) return err;
  const out = new HttpError(err.status, err.message);
  out.code = err.code || '';
  return out;
}

app.http('emailTemplates', {
  route: 'templates',
  methods: ['GET', 'POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    if (request.method === 'GET') {
      if (!surveylink.isConfigured()) return json(200, { ok: true, connected: false, canSave: false, general: [], clients: [] });
      let all;
      try { all = await surveylink.emailTemplates(); } catch (err) { throw new HttpError(502, 'The email templates could not be read from the Market Survey tool. Check SURVEY_STORAGE_CONNECTION_STRING and SURVEY_CONTAINER.', String((err && err.message) || err)); }
      return json(200, Object.assign({ ok: true, connected: true, canSave: surveylink.canWrite() }, all));
    }
    if (!surveylink.isConfigured()) throw new HttpError(409, 'This site is not connected to the Market Survey tool, so a template cannot be saved.');
    let body = {};
    try { body = await request.json(); } catch (err) { /* refused below */ }
    let saved;
    try {
      saved = await surveylink.saveEmailTemplate({ client: body && body.client, template: { type: body && body.type, body: body && body.body, fields: body && body.fields }, replace: !!(body && body.replace === true), by: user.email });
    } catch (err) {
      if (err && err.status) throw answer(err);
      throw new HttpError(502, 'The template could not be saved to the Market Survey tool. Check SURVEY_STORAGE_CONNECTION_STRING and SURVEY_CONTAINER.', String((err && err.message) || err));
    }
    return json(200, Object.assign({ ok: true }, saved));
  }),
});
