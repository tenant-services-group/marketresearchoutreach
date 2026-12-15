'use strict';
/**
 * /api/survey/options — what the Survey box at Generate offers (signed-in TSG users only):
 * the Market Survey tool's client templates and its Team Directory, read from that tool's storage
 * (shared/surveylink.js). Read only.
 *
 *   GET /api/survey/options → { ok, connected, templates: [{ owner, id, name, title, client, industry, ownerName, updatedAt }],
 *                                 people: [{ name, title, phone, email }] }
 *
 * Without SURVEY_STORAGE_CONNECTION_STRING: { ok, connected: false, templates: [], people: [] },
 * and the box takes the survey's details typed, with the template chosen later in the Market Survey tool.
 */
const { app } = require('@azure/functions');
const surveylink = require('../shared/surveylink');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle } = require('../shared/http');

app.http('surveyOptions', {
  route: 'survey/options',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    if (!surveylink.isConfigured()) return json(200, { ok: true, connected: false, templates: [], people: [] });
    let templates, people;
    try {
      [templates, people] = await Promise.all([surveylink.templates(), surveylink.people()]);
    } catch (err) {
      throw new HttpError(502, 'The Market Survey tool’s client templates could not be read. Check SURVEY_STORAGE_CONNECTION_STRING and SURVEY_CONTAINER.', String((err && err.message) || err));
    }
    return json(200, { ok: true, connected: true, templates, people });
  }),
});
