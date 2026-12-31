'use strict';
/**
 * What an outreach needs from the Market Survey tool to name the survey it is collecting for: the
 * team's client templates and the Team Directory (the brokers a survey is from).
 *
 * Read straight from that tool's storage, read-only, the same way it reads this tool's property
 * records (README, "Hand-off to the Market Survey tool"). Nothing is ever written there.
 *
 *   SURVEY_STORAGE_CONNECTION_STRING   the Market Survey tool's STORAGE_CONNECTION_STRING, or a
 *                                      read-only SAS connection string that can list and read blobs
 *   SURVEY_CONTAINER                   its STORAGE_CONTAINER (default market-surveys)
 *
 * It reads two things there, in the layout that tool keeps:
 *   templates/{owner}/{id}.json   listed with their metadata (name, title, client, industry, owner,
 *                                 updated), values URI-encoded as that tool writes them; the template
 *                                 itself is not opened
 *   settings/people.json          { people: [{ name, title?, phone, email }] }
 *   profiles/{id}.json            a Client Profile, kept by an admin of that tool: listed with its metadata
 *                                 (name, aka: its other spellings parted by "|", asset, updated), and opened
 *                                 one at a time for the client's cheat sheet. The layout is set out in that
 *                                 tool's api/src/shared/profiles.js.
 */

const CONTAINER = () => process.env.SURVEY_CONTAINER || 'market-surveys';
const OWNER_RE = /^[A-Za-z0-9_-]{1,80}$/;
const ID_RE = /^[A-Za-z0-9_-]{1,80}$/;
const INDUSTRIES = ['office', 'retail', 'industrial', 'healthcare', 'land'];
const MAX_TEMPLATES = 2000;

const isConfigured = () => !!(process.env.SURVEY_STORAGE_CONNECTION_STRING || '').trim();

let containerClient = null;
function container() {
  if (!containerClient) {
    const { BlobServiceClient } = require('@azure/storage-blob');
    containerClient = BlobServiceClient.fromConnectionString(process.env.SURVEY_STORAGE_CONNECTION_STRING.trim())
      .getContainerClient(CONTAINER());
  }
  return containerClient;
}

const decode = v => { try { return decodeURIComponent(String(v == null ? '' : v)); } catch (e) { return String(v == null ? '' : v); } };
const text = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);

/** Every client template, by name: { owner, id, name, title, client, industry, ownerName, updatedAt }. */
async function templates() {
  const out = [];
  for await (const b of container().listBlobsFlat({ prefix: 'templates/', includeMetadata: true })) {
    const m = /^templates\/([^/]+)\/([^/]+)\.json$/.exec(b.name || '');
    if (!m || !OWNER_RE.test(m[1]) || !ID_RE.test(m[2])) continue;
    const meta = b.metadata || {};
    const industry = decode(meta.industry).toLowerCase();
    const client = text(decode(meta.client), 160);
    const title = text(decode(meta.title), 160);
    out.push({
      owner: m[1],
      id: m[2],
      name: text(decode(meta.name), 240) || [client, title].filter(Boolean).join(' | ') || 'Untitled template',
      title,
      client,
      industry: INDUSTRIES.includes(industry) ? industry : '',
      ownerName: text(decode(meta.owner), 120),
      updatedAt: parseInt(decode(meta.updated), 10) || (b.properties && b.properties.lastModified ? new Date(b.properties.lastModified).getTime() : 0),
    });
    if (out.length >= MAX_TEMPLATES) break;
  }
  out.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }) || b.updatedAt - a.updatedAt);
  return out;
}

/** The Team Directory: [{ name, title, phone, email }], A to Z. Empty when nobody is in it yet. */
async function people() {
  let doc;
  try {
    const buf = await container().getBlockBlobClient('settings/people.json').downloadToBuffer();
    doc = JSON.parse(buf.toString('utf8'));
  } catch (err) {
    if (err && (err.statusCode === 404 || err.code === 'BlobNotFound')) return [];
    if (err instanceof SyntaxError) return [];
    throw err;
  }
  return (Array.isArray(doc && doc.people) ? doc.people : [])
    .map(p => ({ name: text(p && p.name, 120), title: text(p && p.title, 120), phone: text(p && p.phone, 40), email: text(p && p.email, 254).toLowerCase() }))
    .filter(p => p.name)
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}

/* ── Client Profiles ── */
const PROFILE_RE = /^profiles\/([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\.json$/;
const MAX_PROFILES = 600;
const FILES = ['flyer', 'floorplan', 'photos'], CURRENT = ['none', 'current', 'subject'], PAGES = ['financial', 'demographics', 'selections'];
const listOf = (v, max, each) => (Array.isArray(v) ? v : []).map(x => text(x, each)).filter(Boolean).slice(0, max);

/** Every client profile, by name: { id, name, aka, asset, updatedAt }. The profiles themselves are not opened. */
async function profiles() {
  const out = [];
  for await (const b of container().listBlobsFlat({ prefix: 'profiles/', includeMetadata: true })) {
    const m = PROFILE_RE.exec(b.name || '');
    if (!m) continue;
    const meta = b.metadata || {};
    const name = text(decode(meta.name), 120);
    if (!name) continue;
    out.push({
      id: m[1],
      name,
      aka: decode(meta.aka).split('|').map(s => text(s, 120)).filter(Boolean).slice(0, 12),
      asset: text(decode(meta.asset), 160),
      updatedAt: parseInt(decode(meta.updated), 10) || (b.properties && b.properties.lastModified ? new Date(b.properties.lastModified).getTime() : 0),
    });
    if (out.length >= MAX_PROFILES) break;
  }
  return out.sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}

/** One client profile as the cheat sheet shows it, or null when there is none under that id. Only what is known is passed on. */
async function profile(id) {
  if (!PROFILE_RE.test(`profiles/${id}.json`)) return null;
  let doc;
  try {
    doc = JSON.parse((await container().getBlockBlobClient(`profiles/${id}.json`).downloadToBuffer()).toString('utf8'));
  } catch (err) {
    if (err && (err.statusCode === 404 || err.code === 'BlobNotFound')) return null;
    if (err instanceof SyntaxError) return null;
    throw err;
  }
  if (!doc || typeof doc !== 'object' || !text(doc.name, 120)) return null;
  const r = doc.req && typeof doc.req === 'object' ? doc.req : {};
  return {
    id,
    name: text(doc.name, 120),
    aka: listOf(doc.aka, 12, 120),
    asset: text(doc.asset, 160),
    notes: listOf(doc.notes, 40, 400),
    comments: String(doc.comments == null ? '' : doc.comments).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim().slice(0, 2000),
    req: {
      files: FILES.filter(k => Array.isArray(r.files) && r.files.includes(k)),
      filesNote: text(r.filesNote, 200),
      current: CURRENT.includes(r.current) ? r.current : '',
      currentNote: text(r.currentNote, 200),
      comp: r.comp === 'none' || r.comp === 'yes' ? r.comp : '',
      national: listOf(r.national, 30, 120),
      local: text(r.local, 300),
      unmet: r.unmet === 'yes' || r.unmet === 'no' ? r.unmet : '',
      unmetNote: text(r.unmetNote, 200),
      pages: PAGES.filter(k => Array.isArray(r.pages) && r.pages.includes(k)),
    },
    updatedAt: Number(doc.updatedAt) || 0,
  };
}

module.exports = { isConfigured, templates, people, profiles, profile, INDUSTRIES };
