'use strict';
/**
 * The team's outreach email templates: the general ones (by industry) and each client's (by project type).
 * An admin keeps them on the Client Profiles page of the Market Survey tool; the Outreach tool lists them on
 * Start Outreach and saves one there when a person asks it to keep an email they pasted or uploaded.
 *
 * THIS FILE IS THE SAME IN BOTH TOOLS (cremarket and marketresearchoutreach, api/src/shared/emailtemplates.js):
 * keep the two copies identical. It depends on nothing else, so it can be.
 *
 *   settings/emailtemplates.json      one document, in the Market Survey tool's container
 *
 *   { v: 1, updatedAt,
 *     general: [template],                              by industry: Office, Retail, ...
 *     clients: { [key]: { name, templates: [template] } }   key: the client's name as keyOf() gives it }
 *
 *   template: { id, type, body, fields: [{ key, label, blank, options?: [{ label, value }] }],
 *               source: 'admin' | 'outreach' | 'import', updatedAt, updatedBy,
 *               prev?: { body, fields, source, updatedAt, updatedBy } }
 *
 * `type` names the template within its list and is its own there: a client's project type (Market Survey,
 * Fair Market Value, ...), or a general template's industry. `body` is the email as it is sent, with NAME and
 * ADDRESS where a contact's first name and addresses go and {key} where a fill-in field goes; it is kept as
 * written, line for line. `prev` is the template as it was before it was last replaced, so that an admin can
 * bring it back. A client's templates are kept under the client's name: a client with a profile under the
 * profile's name (whichever of its spellings was used), a client without one under the name as typed.
 */
const crypto = require('crypto');

const LIMITS = { type: 80, body: 8000, fields: 12, label: 60, blank: 120, options: 8, name: 120, perClient: 12, general: 40, clients: 600, bytes: 3 * 1024 * 1024 };
const SOURCES = ['admin', 'outreach', 'import'];
const KEY_RE = /^[a-z][a-z0-9_]{0,23}$/;

/** A refusal the caller turns into an answer: `status` is the HTTP status, `code` a word for the page. */
function refuse(status, message, code) {
  const err = new Error(message);
  err.status = status;
  if (code) err.code = code;
  return err;
}
const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);
/** One line of words: no control characters or line breaks, its spaces single. */
const line = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
/** Words kept as they are but for control characters: a blank's reminder may begin with a space. */
const asIs = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, '').slice(0, max);
/** A name as two spellings of it are compared: letters and figures only, in lower case. */
const keyOf = v => String(v == null ? '' : v).toLowerCase().replace(/[^a-z0-9]+/g, '');
const newId = () => crypto.randomBytes(9).toString('base64url');

function cleanFields(input) {
  const out = [], seen = new Set();
  for (const raw of Array.isArray(input) ? input : []) {
    if (!isObj(raw)) continue;
    const key = String(raw.key || '').trim().toLowerCase();
    if (!KEY_RE.test(key) || seen.has(key)) continue;
    seen.add(key);
    const f = { key, label: line(raw.label, LIMITS.label) || key, blank: asIs(raw.blank, LIMITS.blank) };
    const options = (Array.isArray(raw.options) ? raw.options : []).filter(isObj)
      .map(o => ({ label: line(o.label, LIMITS.label), value: asIs(o.value, LIMITS.blank) })).filter(o => o.label).slice(0, LIMITS.options);
    if (options.length) f.options = options;
    out.push(f);
    if (out.length >= LIMITS.fields) break;
  }
  return out;
}
/** The email as it was written: line ends made one kind, nothing else changed. */
const cleanBody = v => String(v == null ? '' : v).replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '').slice(0, LIMITS.body);

/** What a person sent as a template → { type, body, fields }, or a refusal. */
function cleanTemplate(input) {
  const d = isObj(input) ? input : {};
  const type = line(d.type, LIMITS.type);
  if (!type) throw refuse(400, 'Say which project type the template is for.', 'type');
  const body = cleanBody(d.body);
  if (!body.trim()) throw refuse(400, 'The template has no text.', 'body');
  return { type, body, fields: cleanFields(d.fields) };
}
/** A stored template as it is handed out: only what is known of it. */
function shown(t) {
  const part = x => ({ body: cleanBody(x.body), fields: cleanFields(x.fields), source: SOURCES.includes(x.source) ? x.source : 'admin', updatedAt: Number(x.updatedAt) || 0, updatedBy: line(x.updatedBy, 254) });
  const out = Object.assign({ id: String(t.id || ''), type: line(t.type, LIMITS.type) }, part(t));
  if (isObj(t.prev) && String(t.prev.body || '').trim()) out.prev = part(t.prev);
  return out;
}
/** The stored document, made whole: a missing or damaged part reads as empty. */
function read(doc) {
  const d = isObj(doc) ? doc : {};
  const list = v => (Array.isArray(v) ? v : []).filter(t => isObj(t) && t.id && line(t.type, LIMITS.type) && String(t.body || '').trim()).map(shown);
  const clients = {};
  for (const [key, c] of Object.entries(isObj(d.clients) ? d.clients : {})) {
    if (!isObj(c) || keyOf(key) !== key || !key) continue;
    const templates = list(c.templates);
    if (templates.length) clients[key] = { name: line(c.name, LIMITS.name) || key, templates };
  }
  return { v: 1, updatedAt: Number(d.updatedAt) || 0, general: list(d.general), clients };
}

/**
 * Where a client's templates are kept, and the templates there: { key, name, templates }.
 * `profile` is the client's profile when it has one ({ name, aka }): its templates are under its name, and any
 * kept under one of its other spellings (saved before the profile was made) are gathered there.
 */
function clientScope(doc, client, profile) {
  const name = line(profile ? profile.name : client, LIMITS.name);
  const key = keyOf(name);
  if (!key) throw refuse(400, 'Say which client the template is for.', 'client');
  const also = profile ? [client].concat(profile.aka || []).map(keyOf).filter(k => k && k !== key) : [];
  const here = doc.clients[key] || { name, templates: [] };
  here.name = name;
  for (const k of also) {
    const other = doc.clients[k];
    if (!other) continue;
    for (const t of other.templates) if (!here.templates.some(x => keyOf(x.type) === keyOf(t.type))) here.templates.push(t);
    delete doc.clients[k];
  }
  doc.clients[key] = here;
  return { key, name, templates: here.templates };
}
/** After a change: a client left with no templates is not kept, and the document says when it changed. */
function tidy(doc, now) {
  for (const key of Object.keys(doc.clients)) if (!doc.clients[key].templates.length) delete doc.clients[key];
  doc.updatedAt = now;
  return doc;
}

/**
 * Keep a template in a list (`templates`: the general ones, or a client's).
 *   incoming   { id?, type, body, fields } as cleanTemplate gives it, with the id of the one being changed, if any
 *   opts       { by, source, now, replace, max }
 * A template is known by its type: a second one of a type is refused (409, code `exists`) unless `replace` is
 * set, when it takes the first one's place and the first is kept as `prev`.
 */
function save(templates, incoming, opts) {
  const now = opts.now || Date.now();
  const stamp = { source: SOURCES.includes(opts.source) ? opts.source : 'admin', updatedAt: now, updatedBy: line(opts.by, 254) };
  const same = templates.find(t => keyOf(t.type) === keyOf(incoming.type));
  let target = incoming.id ? templates.find(t => t.id === incoming.id) : null;
  if (incoming.id && !target) throw refuse(404, 'That template is no longer there. Open the list again.', 'gone');
  if (target && same && same !== target) throw refuse(409, `There is already a template for ${same.type}. A project type has one template.`, 'exists');
  if (!target && same) {
    if (!opts.replace) throw refuse(409, `There is already a template for ${same.type}.`, 'exists');
    target = same;
    incoming = Object.assign({}, incoming, { type: same.type });       // it keeps the name it has, however the type was typed this time
  }
  if (!target) {
    if (templates.length >= (opts.max || LIMITS.perClient)) throw refuse(409, 'That is as many templates as can be kept here. Remove one first.', 'full');
    const made = Object.assign({ id: newId(), type: incoming.type, body: incoming.body, fields: incoming.fields }, stamp);
    templates.push(made);
    return made;
  }
  const changed = target.body !== incoming.body || JSON.stringify(target.fields) !== JSON.stringify(incoming.fields);
  if (changed) target.prev = { body: target.body, fields: target.fields, source: target.source, updatedAt: target.updatedAt, updatedBy: target.updatedBy };
  Object.assign(target, { type: incoming.type, body: incoming.body, fields: incoming.fields }, stamp);
  return target;
}
function remove(templates, id) {
  const at = templates.findIndex(t => t.id === id);
  if (at === -1) throw refuse(404, 'That template is no longer there. Open the list again.', 'gone');
  templates.splice(at, 1);
}
/** Bring back the template as it was before it was last replaced; what it is now becomes what can be brought back. */
function restore(templates, id, opts) {
  const t = templates.find(x => x.id === id);
  if (!t) throw refuse(404, 'That template is no longer there. Open the list again.', 'gone');
  if (!t.prev) throw refuse(409, 'There is no earlier version of this template to bring back.', 'noprev');
  const was = { body: t.body, fields: t.fields, source: t.source, updatedAt: t.updatedAt, updatedBy: t.updatedBy };
  Object.assign(t, { body: t.prev.body, fields: t.prev.fields, source: t.prev.source, updatedAt: opts.now || Date.now(), updatedBy: line(opts.by, 254) });
  t.prev = was;
  return t;
}
/** A profile was renamed: its templates go with it. */
function rename(doc, fromName, toName) {
  const from = keyOf(fromName), to = keyOf(toName);
  if (!from || !to || from === to || !doc.clients[from]) return false;
  const moved = doc.clients[from];
  delete doc.clients[from];
  if (doc.clients[to]) for (const t of moved.templates) { if (!doc.clients[to].templates.some(x => keyOf(x.type) === keyOf(t.type))) doc.clients[to].templates.push(t); }
  else doc.clients[to] = moved;
  doc.clients[to].name = line(toName, LIMITS.name);
  return true;
}

module.exports = { PATH: 'settings/emailtemplates.json', LIMITS, keyOf, cleanTemplate, read, clientScope, tidy, save, remove, restore, rename, refuse };
