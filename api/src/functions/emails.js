'use strict';
/**
 * /api/projects/{id}/emails — the reply emails kept with a project's properties for the Broker View
 * (signed-in TSG users only, like the property records). What is kept, and when, is set out in
 * shared/replyemails.js.
 *
 *   GET  /api/projects/{id}/emails          → { ok, emails: [{ pid, fromName, fromEmail, subject, receivedAt, keptAt, keptByName }] }
 *                                             which properties have an email, without the text
 *   PUT  /api/projects/{id}/emails          body: { emails: [{ pid, fromName, fromEmail, subject, receivedAt, text }] }
 *                                             → { ok, kept }     sent by the page when a project is shared
 *   GET  /api/projects/{id}/emails/{pid}    → { ok, email: { …the same, text, cut } }   404 when none is kept
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const replyEmails = require('../shared/replyemails');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');
const { projectOf } = require('../shared/project');

app.http('projectEmails', {
  route: 'projects/{id}/emails',
  methods: ['GET', 'PUT'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (request.method === 'GET') return json(200, { ok: true, emails: Array.from((await replyEmails.heads(project.id)).values()) });
    const body = await readJson(request, 1024 * 1024);
    const pids = new Set((await records.list(project.id)).map(r => r.pid));
    return json(200, { ok: true, kept: await replyEmails.keep(project.id, body && body.emails, user, pids) });
  }),
});

app.http('projectEmail', {
  route: 'projects/{id}/emails/{pid}',
  methods: ['GET'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    await requireUser(request);
    const project = await projectOf(request.params.id);
    const email = await replyEmails.get(project.id, String(request.params.pid || ''));
    if (!email) throw new HttpError(404, 'No email is kept for this property.');
    return json(200, { ok: true, email });
  }),
});
