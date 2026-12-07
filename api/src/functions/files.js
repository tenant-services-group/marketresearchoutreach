'use strict';
/**
 * /api/projects/{id}/properties/{pid}/files — the files kept with a property record
 * (signed-in TSG users only; shared by the team like the records themselves).
 *
 *   POST   …/files            keep a file: the raw bytes as the body, its name in x-file-name.
 *                             ?from=&date= when it came with a broker's reply (whose, and when).
 *                             → { ok, file, files, already }   `already`: the same file was on record
 *   GET    …/files/{fid}      the file, as a download
 *   DELETE …/files/{fid}      → { ok, files }
 *
 * Which kinds of file are kept, the size limit and where the bytes live: shared/files.js.
 * What a record says about its files: shared/records.js.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const files = require('../shared/files');
const { projectOf } = require('../shared/project');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readBody } = require('../shared/http');
const { sanitizeFilename, sanitizeText, fileExtension } = require('../shared/validate');

const FID_RE = /^[A-Za-z0-9_-]{6,40}$/;

app.http('propertyFiles', {
  route: 'projects/{id}/properties/{pid}/files',
  methods: ['POST'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const pid = request.params.pid;
    let raw = request.headers.get('x-file-name') || '';
    try { raw = decodeURIComponent(raw); } catch (e) { /* keep raw */ }
    const name = sanitizeFilename(raw);
    const ext = fileExtension(name);
    if (!files.TYPES[ext]) throw new HttpError(415, `"${name}" is not a kind of file that is kept. ${files.KINDS} are.`);
    const before = await records.filesOf(project.id, pid);          // 404 when the property is not there
    const buf = await readBody(request, files.MAX_BYTES);
    if (!files.looksLike(buf, ext)) throw new HttpError(415, `"${name}" is not a valid .${ext} file.`);

    const hash = files.hashOf(buf);
    const same = before.find(f => f.hash === hash);
    if (same) return json(200, { ok: true, file: same, files: before, already: true });
    if (before.length >= files.MAX_PER_PROPERTY) throw new HttpError(400, `A property holds up to ${files.MAX_PER_PROPERTY} files. Remove one first.`);

    const from = sanitizeText(request.query.get('from'), 254).toLowerCase();
    const file = { id: files.newId(), name, type: files.TYPES[ext], size: buf.length, hash, src: from ? 'reply' : 'upload', by: user.email, at: new Date().toISOString() };
    if (from) { file.from = from; file.date = sanitizeText(request.query.get('date'), 40); }
    await files.put(project.id, pid, file.id, buf, file.type);
    let after;
    try {
      after = await records.changeFiles(project.id, pid, user, list => {
        if (list.some(f => f.hash === hash)) return null;           // kept by someone else a moment ago
        if (list.length >= files.MAX_PER_PROPERTY) throw new HttpError(400, `A property holds up to ${files.MAX_PER_PROPERTY} files. Remove one first.`);
        return list.concat(file);
      });
    } catch (err) {
      await files.remove(project.id, pid, file.id).catch(() => {});
      throw err;
    }
    const kept = after.find(f => f.id === file.id);
    if (!kept) await files.remove(project.id, pid, file.id).catch(() => {});
    return json(200, { ok: true, file: kept || after.find(f => f.hash === hash), files: after, already: !kept });
  }),
});

app.http('propertyFile', {
  route: 'projects/{id}/properties/{pid}/files/{fid}',
  methods: ['GET', 'DELETE'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const { pid, fid } = request.params;
    if (!FID_RE.test(String(fid || ''))) throw new HttpError(404, 'That file was not found.');

    if (request.method === 'DELETE') {
      let found = false;
      const after = await records.changeFiles(project.id, pid, user, list => {
        found = list.some(f => f.id === fid);
        return found ? list.filter(f => f.id !== fid) : null;
      });
      if (!found) throw new HttpError(404, 'That file was not found.');
      await files.remove(project.id, pid, fid);
      return json(200, { ok: true, files: after });
    }

    const file = (await records.filesOf(project.id, pid)).find(f => f.id === fid);
    const buf = file && await files.get(project.id, pid, fid);
    if (!buf) throw new HttpError(404, 'That file was not found.');
    return {
      status: 200,
      headers: {
        'Content-Type': files.TYPES[fileExtension(file.name)] || 'application/octet-stream',
        // Always a download: a stored file is never opened as a page of this site.
        'Content-Disposition': `attachment; filename="${file.name.replace(/[^\w.\-() ]/g, '_')}"`,
        'X-Content-Type-Options': 'nosniff',
        'Cache-Control': 'no-store',
      },
      body: buf,
    };
  }),
});
