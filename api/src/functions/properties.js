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
 *                                                body: { row?: { column: text }, data?: { key: text }, status?, elimination?, statusNote?, confirmContact? }
 *                                                (elimination: why a Non-affirmative property is out; one of the boards' labels, or '')
 *                                                (statusNote: a note in the person's own words on a Non-affirmative or a Possible
 *                                                 property's status, or '' to clear it; it goes when the status moves to any other)
 *                                                (confirmContact: true — the contact of the property, as it stands after this change,
 *                                                 was checked by the person: the record notes who and when in `contact`)
 *                                                → { ok, property: record }
 *   DELETE /api/projects/{id}/properties/{pid}   remove one record: a property added by hand or from a
 *                                                reply (a duplicate, one that does not belong). Its files
 *                                                and the reply email kept for the Team View go with it.
 *                                                A property of the list the project was sent to is refused.
 *                                                → { ok, removed: pid, propertyCount }
 *
 * What a record holds, and how a re-send is combined with what the team has changed since, is
 * set out in shared/records.js.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const files = require('../shared/files');
const replyEmails = require('../shared/replyemails');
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
  methods: ['PATCH', 'DELETE'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    if (request.method === 'DELETE') {
      const gone = await records.remove(project.id, request.params.pid);
      // What was kept with the property goes with it. The record is already gone, so a failure
      // here is not reported as a failed removal (as when a whole project is deleted).
      for (const f of gone.files) { try { await files.remove(project.id, gone.pid, f.id); } catch (err) { /* left behind; nothing lists it */ } }
      try { await replyEmails.remove(project.id, gone.pid); } catch (err) { /* likewise */ }
      const propertyCount = await records.count(project.id);
      await getClient().updateEntity({ partitionKey: PARTITION, rowKey: project.id, propertyCount }, 'Merge');
      return json(200, { ok: true, removed: gone.pid, propertyCount });
    }
    const body = await readJson(request, 256 * 1024);
    const property = await records.patch(project.id, request.params.pid, body, user);
    return json(200, { ok: true, property });
  }),
});
