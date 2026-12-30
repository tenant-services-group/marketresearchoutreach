'use strict';
/**
 * /api/projects/{id}/properties/{pid}/files — the files kept with a property record
 * (signed-in TSG users only; shared by the team like the records themselves).
 *
 *   POST   …/files            keep a file: the raw bytes as the body, its name in x-file-name.
 *                             ?from=&date= when it came with a broker's reply (whose, and when).
 *                             ?label= what the file is listed as ("Flyer", "Floor Plan", …).
 *                             ?pages=&of= for a PDF that had pages taken out before it was kept.
 *                             → { ok, file, files, already }   `already`: the same file was on record
 *   GET    …/files/{fid}      the file, as a download
 *   PATCH  …/files/{fid}      body: { label } → { ok, file, files }   what the file is listed as; '' clears it
 *   PUT    …/files/{fid}      a PDF with pages taken out: the raw bytes as the body, put in the place of the
 *                             file's own. ?pages=&of= how many pages it now has, of how many before.
 *                             → { ok, file, files, same }   `same`: what was sent is the file as it is
 *   DELETE …/files/{fid}      → { ok, files }
 *
 * A file's `label` is the name it goes by where the property is shown: in Property data, in the
 * Team View and, in the Market Survey tool, as the link's name. A file with none goes by its
 * own file name.
 *
 * Which kinds of file are kept, the size limit and where the bytes live: shared/files.js.
 * What a record says about its files: shared/records.js.
 */
const { app } = require('@azure/functions');
const records = require('../shared/records');
const files = require('../shared/files');
const { projectOf } = require('../shared/project');
const { requireUser } = require('../shared/auth');
const { HttpError, json, handle, readBody, readJson } = require('../shared/http');
const { sanitizeFilename, sanitizeText, fileExtension } = require('../shared/validate');

const FID_RE = /^[A-Za-z0-9_-]{6,40}$/;
/** ?pages=&of= → { pages, of }: how many pages a PDF has, of how many it had. null when they are not given, or do not add up. */
function pageCounts(request) {
  const count = name => { const n = parseInt(request.query.get(name) || '', 10); return n > 0 && n < 100000 ? n : 0; };
  return count('pages') && count('of') >= count('pages') ? { pages: count('pages'), of: count('of') } : null;
}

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
    const label = files.cleanLabel(request.query.get('label'));
    if (label) file.label = label;
    // A PDF that had pages taken out before it was kept (the Pages box, from the preview of a reply's attachment):
    // `edited` says so from the start, as it does for one that has pages taken out later.
    const pages = pageCounts(request);
    if (ext === 'pdf' && pages && pages.of > pages.pages) file.edited = Object.assign({ by: user.email, at: file.at }, pages);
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
  methods: ['GET', 'PATCH', 'PUT', 'DELETE'],
  authLevel: 'anonymous',
  handler: handle(async request => {
    const user = await requireUser(request);
    const project = await projectOf(request.params.id);
    const { pid, fid } = request.params;
    if (!FID_RE.test(String(fid || ''))) throw new HttpError(404, 'That file was not found.');

    if (request.method === 'PATCH') {
      const body = await readJson(request, 8 * 1024);
      if (typeof body.label !== 'string') throw new HttpError(400, 'Nothing to change: give the name the file is listed as.');
      const label = files.cleanLabel(body.label);
      let found = false;
      const after = await records.changeFiles(project.id, pid, user, list => {
        const f = list.find(x => x.id === fid);
        found = !!f;
        if (!f || (f.label || '') === label) return null;
        if (label) f.label = label; else delete f.label;
        return list;
      });
      if (!found) throw new HttpError(404, 'That file was not found.');
      return json(200, { ok: true, file: after.find(f => f.id === fid), files: after });
    }

    // A PDF with pages taken out (the Pages box of a file): its bytes take the place of the file's. The file keeps
    // its id, its name, what it is listed as and where it came from; `edited` says who took pages out and when.
    // Only a PDF is taken, and only as a PDF: this is not a way to put another kind of file in a file's place.
    if (request.method === 'PUT') {
      const before = await records.filesOf(project.id, pid);          // 404 when the property is not there
      const was = before.find(f => f.id === fid);
      if (!was) throw new HttpError(404, 'That file was not found.');
      if (fileExtension(was.name) !== 'pdf') throw new HttpError(415, 'Only a PDF has pages to take out.');
      const buf = await readBody(request, files.MAX_BYTES);
      if (!files.looksLike(buf, 'pdf')) throw new HttpError(415, 'What was sent is not a valid .pdf file.');
      const hash = files.hashOf(buf);
      if (hash === was.hash) return json(200, { ok: true, file: was, files: before, same: true });
      const edited = Object.assign({ by: user.email, at: new Date().toISOString() }, pageCounts(request));
      await files.put(project.id, pid, fid, buf, was.type);
      const after = await records.changeFiles(project.id, pid, user, list => {
        const f = list.find(x => x.id === fid);
        if (!f) return null;
        Object.assign(f, { size: buf.length, hash, edited });
        return list;
      });
      const file = after.find(f => f.id === fid);
      if (!file) {                                                    // removed by someone else meanwhile
        await files.remove(project.id, pid, fid).catch(() => {});
        throw new HttpError(404, 'That file was not found.');
      }
      return json(200, { ok: true, file, files: after });
    }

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
