'use strict';
/**
 * /api/pipedrive — each person's own Pipedrive account, as a source of contacts.
 *
 *   GET  /api/pipedrive/status      → { ok, configured, connected, account?: { name, email, company, connectedAt } }
 *   POST /api/pipedrive/connect     { code, redirectUri } → { ok, connected: true, account }
 *        (the one-time code Pipedrive handed the page after the person approved)
 *   GET  /api/pipedrive/people?cursor=  → { ok, people: [{ id, firstName, lastName, company, email }],
 *                                           noEmail, unsubscribed, next, companiesMissing }
 *        (one page of the people the connected person owns; `next` is the cursor of the page after)
 *   POST /api/pipedrive/disconnect  → { ok, connected: false }
 *
 * Every route needs a signed-in TSG user (shared/auth.js). The connection belongs to that
 * person alone: nobody reads Pipedrive through somebody else's approval. Nothing read from
 * Pipedrive is stored here; only the tokens are (shared/pipedrive.js).
 */
const { app } = require('@azure/functions');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');
const pipedrive = require('../shared/pipedrive');

app.http('pipedrive', {
  route: 'pipedrive/{action}',
  methods: ['GET', 'POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const action = String(request.params.action || '').toLowerCase();

    if (request.method === 'GET' && action === 'status') {
      return json(200, Object.assign({ ok: true }, await pipedrive.status(user)));
    }
    if (request.method === 'POST' && action === 'connect') {
      const body = await readJson(request, 16 * 1024);
      const account = await pipedrive.connect(user, body.code, body.redirectUri);
      return json(200, { ok: true, configured: true, connected: true, account });
    }
    if (request.method === 'GET' && action === 'people') {
      const page = await pipedrive.people(user, request.query.get('cursor') || '');
      return json(200, Object.assign({ ok: true }, page));
    }
    if (request.method === 'POST' && action === 'disconnect') {
      await pipedrive.disconnect(user);
      return json(200, { ok: true, configured: pipedrive.isConfigured(), connected: false });
    }
    throw new HttpError(404, 'Unknown action.');
  }),
});
