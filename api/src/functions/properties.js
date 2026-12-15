'use strict';
/**
 * /api/projects/{id}/properties — the property records of an outreach project
 * (signed-in TSG users only; shared by the team, whoever ran the outreach).
 *
 *   GET   /api/projects/{id}/properties          → { ok, project: { id, name, owner }, properties: [record…] }
 *   PUT   /api/projects/{id}/properties          save the list the project was sent to
 *                                                body: { properties: [{ pid?, row, data?, extra?, source? }] }
 *                                                → { ok, saved, kept, removed }
 *   POST  /api/projects/{id}/properties          add properties that are not on file yet; nothing
 *                                                on file is replaced or removed
 *                                                body: { properties: [{ row, data?, extra?, source? }] }
 *                                                → { ok, added, already, propertyCount }
 *   PATCH /api/projects/{id}/properties/{pid}    correct one record
 *                                                body: { row?: { column: text }, data?: { key: text }, status?, elimination? }
 *                                                (elimination: why a Non-affirmative property is out; one of the boards' labels, or '')
 *                                                → { ok, property: record }
 *
 * What a record holds, and how a re-send is combined with what the team has changed since, is
 * set out in shared/records.js.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const { getClient, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');

const { projectOf } = require('../shared/project');

app.http('projectProperties', {
  route: 'projects/{id}/properties',
  methods: ['GET', 'PUT', 'POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (request.method === 'GET') {
      return json(200, { ok: true, project, properties: await records.list(project.id) });
    }
    const body = await readJson(request, 8 * 1024 * 1024);
    if (!Array.isArray(body.properties)) throw new HttpError(400, 'Send the list of properties.');
    if (request.method === 'POST') {
      const added = await records.addSet(project.id, body.properties, user);
      await getClient().updateEntity({ partitionKey: PARTITION, rowKey: project.id, propertyCount: added.total }, 'Merge');
      return json(200, { ok: true, added: added.added, already: added.already, propertyCount: added.total });
    }
    const result = await records.saveSet(project.id, body.properties, user);
    // The count on the project is what the Saved projects list shows.
    await getClient().updateEntity({ partitionKey: PARTITION, rowKey: project.id, propertyCount: result.saved + result.kept }, 'Merge');
    return json(200, Object.assign({ ok: true }, result));
  }),
});

app.http('projectProperty', {
  route: 'projects/{id}/properties/{pid}',
  methods: ['PATCH'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const body = await readJson(request, 256 * 1024);
    const property = await records.patch(project.id, request.params.pid, body, user);
    return json(200, { ok: true, property });
  }),
});
