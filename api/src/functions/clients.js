'use strict';
/**
 * /api/clients — the Client Profiles (signed-in TSG users only): what the team knows about each client,
 * kept by an admin in the Market Survey tool and read from that tool's storage (shared/surveylink.js).
 * Read only: nothing is written there, and nothing of a profile is stored here.
 *
 *   GET /api/clients        → { ok, connected, clients: [{ id, name, aka, asset, updatedAt }] }
 *   GET /api/clients/{id}   → { ok, client: { id, name, aka, asset, notes, comments, req, updatedAt } }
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
