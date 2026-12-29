'use strict';
/**
 * The files kept with a property record: a broker's flyer from a reply, or a file attached by hand.
 *
 * The bytes live in Blob Storage, in one private container of the storage account the tables are
 * in (STORAGE_CONNECTION_STRING; the container is created on first use):
 *
 *   {projectId}/{propertyId}/{fileId}
 *
 * What a record says about each of its files is in records.js (`files`). Nothing here is public:
 * a file is only handed out through the API, to a signed-in TSG user, and always as a download.
 */
const crypto = require('crypto');
const { HttpError } = require('./http');

const CONTAINER = process.env.FILES_CONTAINER || 'outreach-files';
const MAX_BYTES = 20 * 1024 * 1024;       // one file; the same line the response report draws for attachments, and the reader for a report
const MAX_PER_PROPERTY = 10;

// The kinds of file that are kept, and the type each is handed back as. The type comes from this
// list, never from the upload, and nothing a browser would run (HTML, SVG, scripts) is on it.
const TYPES = {
  pdf: 'application/pdf',
  jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', webp: 'image/webp',
  tif: 'image/tiff', tiff: 'image/tiff', bmp: 'image/bmp', heic: 'image/heic', heif: 'image/heif',
  doc: 'application/msword', docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel', xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  ppt: 'application/vnd.ms-powerpoint', pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  csv: 'text/csv; charset=utf-8', txt: 'text/plain; charset=utf-8',
};
const KINDS = 'PDFs, images, Word, Excel, PowerPoint, CSV and text files';

/** The bytes are what the name says they are. */
function looksLike(buf, ext) {
  const at = (s, o = 0) => buf.subarray(o, o + s.length).equals(Buffer.from(s, 'latin1'));
  switch (ext) {
    case 'pdf': return buf.subarray(0, 1024).includes('%PDF');
    case 'jpg': case 'jpeg': return at('\xff\xd8\xff');
    case 'png': return at('\x89PNG');
    case 'gif': return at('GIF8');
    case 'webp': return at('RIFF') && at('WEBP', 8);
    case 'tif': case 'tiff': return at('II*\x00') || at('MM\x00*');
    case 'bmp': return at('BM');
    case 'heic': case 'heif': return at('ftyp', 4);
    case 'docx': case 'xlsx': case 'xlsm': case 'pptx': return at('PK\x03\x04');
    case 'doc': case 'xls': case 'ppt': return at('\xd0\xcf\x11\xe0');
    case 'csv': case 'txt': return !buf.subarray(0, 4096).includes(0);
    default: return false;
  }
}

/** What a file is listed as: a short name on one line ("Flyer", "Floor Plan - Suite 300"). */
/* A building's photo goes by "Building Photo", the name the Market Survey tool takes for the photo on a property's
   card: "Photo" alone, as it was listed before, is written as that. */
const PHOTO_LABEL = 'Building Photo';
const cleanLabel = v => {
  const s = String(v == null ? '' : v).replace(/[\u0000-\u001F|<>]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60);
  return /^photo$/i.test(s) ? PHOTO_LABEL : s;
};

const newId = () => crypto.randomBytes(9).toString('base64url');
const hashOf = buf => crypto.createHash('sha256').update(buf).digest('hex').slice(0, 32);
const pathOf = (projectId, pid, fid) => `${projectId}/${pid}/${fid}`;
const isConfigured = () => !!process.env.STORAGE_CONNECTION_STRING;

let containerPromise = null;
function container() {
  const conn = process.env.STORAGE_CONNECTION_STRING;
  if (!conn) throw new HttpError(503, 'File storage is not set up yet.', 'STORAGE_CONNECTION_STRING is missing.');
  if (!containerPromise) {
    const { BlobServiceClient } = require('@azure/storage-blob');
    const client = BlobServiceClient.fromConnectionString(conn).getContainerClient(CONTAINER);
    containerPromise = client.createIfNotExists().then(() => client).catch(err => {
      containerPromise = null;
      throw err;
    });
  }
  return containerPromise;
}
const notFound = err => err && (err.statusCode === 404 || err.code === 'BlobNotFound');

async function put(projectId, pid, fid, buffer, contentType) {
  const c = await container();
  await c.getBlockBlobClient(pathOf(projectId, pid, fid)).uploadData(buffer, { blobHTTPHeaders: { blobContentType: contentType } });
}

/** The file's bytes, or null when it is not there. */
async function get(projectId, pid, fid) {
  const c = await container();
  try {
    return await c.getBlockBlobClient(pathOf(projectId, pid, fid)).downloadToBuffer();
  } catch (err) {
    if (notFound(err)) return null;
    throw err;
  }
}

async function remove(projectId, pid, fid) {
  const c = await container();
  await c.getBlockBlobClient(pathOf(projectId, pid, fid)).deleteIfExists();
}

/** Every file of a project (when the project is deleted). */
async function removeProject(projectId) {
  const c = await container();
  let n = 0;
  for await (const b of c.listBlobsFlat({ prefix: `${projectId}/` })) {
    await c.getBlockBlobClient(b.name).deleteIfExists();
    n++;
  }
  return n;
}

module.exports = { TYPES, KINDS, MAX_BYTES, MAX_PER_PROPERTY, PHOTO_LABEL, looksLike, cleanLabel, newId, hashOf, isConfigured, put, get, remove, removeProject };
