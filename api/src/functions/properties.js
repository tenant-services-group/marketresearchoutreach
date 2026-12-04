'use strict';
/**
 * /api/projects/{id}/properties — the property records of an outreach project
 * (signed-in TSG users only; shared by the team, whoever ran the outreach).
 *
 *   GET   /api/projects/{id}/properties          → { ok, project: { id, name, owner }, properties: [record…] }
 *   PUT   /api/projects/{id}/properties          save the list the project was sent to
 *                                                body: { properties: [{ pid?, row, data?, extra?, source? }] }
 *                                                → { ok, saved, kept, removed }
 *   PATCH /api/projects/{id}/properties/{pid}    correct one record
 *                                                body: { row?: { column: text }, data?: { key: text }, status? }
 *                                                → { ok, property: record }
 *
 * What a record holds, and how a re-send is combined with what the team has changed since, is
 * set out in shared/records.js.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const { getClient, ensureTable, PARTITION } = require('../shared/store');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readJson } = require('../shared/http');

const ID_RE = /^[0-9]{13}-[a-z0-9]{1,12}$/;      // a project's id, as store.newId() makes it

async function projectOf(id) {
  if (!ID_RE.test(String(id || ''))) throw new HttpError(404, 'Project not found.');
  await ensureTable();
  try {
    const e = await getClient().getEntity(PARTITION, id);
    return { id: e.rowKey, name: e.name || '(unnamed)', owner: e.owner || '' };
  } catch (err) {
    if (err.statusCode === 404) throw new HttpError(404, 'Project not found.');
    throw err;
  }
}

app.http('projectProperties', {
  route: 'projects/{id}/properties',
  methods: ['GET', 'PUT'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (request.method === 'GET') {
      return json(200, { ok: true, project, properties: await records.list(project.id) });
    }
    const body = await readJson(request, 8 * 1024 * 1024);
    if (!Array.isArray(body.properties)) throw new HttpError(400, 'Send the list of properties.');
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
