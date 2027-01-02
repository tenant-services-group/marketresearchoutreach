'use strict';
/**
 * What an outreach is collecting, saved with its project at Generate:
 *
 *   checklist   what the initial email asked each landlord for, one item per line of its list:
 *               [{ text, keys, high }]
 *                 text   the item as the email asks it ("Rental Rate and estimate of any additional expenses")
 *                 keys   the property fields that answer it, under the Market Survey tool's keys
 *                        (fields.js); none for an item no field holds ("Co-tenancy concerns")
 *                 high   a priority item, always confirmed however little a landlord says: the rate,
 *                        the size of the space, the expenses, and a flyer or floor plan
 *   survey      the survey the outreach is for, as the Market Survey tool names one:
 *               { template, title, market, client, size, brokers }
 *                 template  the client template it starts from, { owner, id, name, client, title,
 *                           industry }, or null to choose there
 *                 brokers   [{ name, title, phone, email }], from the Team Directory or typed
 *
 *   anonymous   the client is not to be named in any email of this outreach: { names }, the client's
 *               business name and any other names to keep out (brands, abbreviations); null when the
 *               outreach is not anonymous. The page checks the email at Generate and every follow-up
 *               before it is sent; the follow-up drafts are checked against the names too.
 *
 * The follow-ups ask for what is still missing from the checklist; the survey is built from the
 * template and filled from what is confirmed. Both are optional: a project saved without them
 * (and every project saved before them) works as before.
 */
const { FIELDS } = require('./fields');

const LIMITS = { items: 40, itemText: 200, keysPerItem: 6, text: 160, size: 120, brokers: 6 };
const FIELD_KEYS = new Set(FIELDS.map(f => f.key));
const PRIORITY_KEYS = ['rate', 'price', 'sf', 'expenses'];
const INDUSTRIES = ['office', 'retail', 'industrial', 'healthcare', 'land'];
const TOKEN_RE = /^[A-Za-z0-9_-]{1,80}$/;
// The files a client wants of each property: the whole flyer, the floor plan alone, the two as separate files,
// or photos only. Asked with the Project Details, and shown where files are attached and their pages taken out.
// (and, since a client's profile says which of the three it prefers: the flyer with photos, the floor plan with photos, all three)
// The last four are what more than one tick on a profile comes to: what the client likes to see, which one file can cover.
const FILE_WANTS = ['flyer', 'floorplan', 'both', 'photos', 'flyerfloorplan', 'flyerphotos', 'floorplanphotos', 'all'];

const clean = (v, max) => String(v == null ? '' : v).replace(/[\u0000-\u001f\u007f]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, max);
const isObj = v => !!v && typeof v === 'object' && !Array.isArray(v);

/** A checklist as the page sent it, made safe to keep. Unknown keys are dropped; the same text twice is kept once. */
function cleanChecklist(input) {
  if (!Array.isArray(input)) return [];
  const out = [];
  const seen = new Set();
  for (const raw of input) {
    if (!isObj(raw)) continue;
    const text = clean(raw.text, LIMITS.itemText);
    if (!text || seen.has(text.toLowerCase())) continue;
    seen.add(text.toLowerCase());
    const keys = Array.from(new Set((Array.isArray(raw.keys) ? raw.keys : []).map(k => String(k || '')).filter(k => FIELD_KEYS.has(k)))).slice(0, LIMITS.keysPerItem);
    out.push({ text, keys, high: raw.high === true });
    if (out.length >= LIMITS.items) break;
  }
  return out;
}

function cleanBroker(raw) {
  if (!isObj(raw)) return null;
  const name = clean(raw.name, 120);
  if (!name) return null;
  return { name, title: clean(raw.title, 120), phone: clean(raw.phone, 40), email: clean(raw.email, 254).toLowerCase() };
}

/** Survey details as the page sent them; null when nothing was given. */
/** { want, note } as it was sent → the same, cleaned; null when it says nothing. */
function cleanFiles(input) {
  if (!isObj(input)) return null;
  const want = FILE_WANTS.includes(String(input.want || '')) ? String(input.want) : '';
  const note = clean(input.note, LIMITS.text);
  return want || note ? { want, note } : null;
}
function cleanSurvey(input) {
  if (!isObj(input)) return null;
  let template = null;
  if (isObj(input.template) && TOKEN_RE.test(String(input.template.owner || '')) && TOKEN_RE.test(String(input.template.id || ''))) {
    const industry = String(input.template.industry || '').toLowerCase();
    template = {
      owner: String(input.template.owner),
      id: String(input.template.id),
      name: clean(input.template.name, 240),
      client: clean(input.template.client, LIMITS.text),
      title: clean(input.template.title, LIMITS.text),
      industry: INDUSTRIES.includes(industry) ? industry : '',
    };
  }
  const brokers = (Array.isArray(input.brokers) ? input.brokers : []).map(cleanBroker).filter(Boolean)
    .filter((b, i, all) => all.findIndex(o => o.name.toLowerCase() === b.name.toLowerCase()) === i)
    .slice(0, LIMITS.brokers);
  const survey = {
    template,
    title: clean(input.title, LIMITS.text),
    market: clean(input.market, LIMITS.text),
    client: clean(input.client, LIMITS.text),
    size: clean(input.size, LIMITS.size),
    brokers,
  };
  // The client's current location (its address), when it was given: a survey places it on its map.
  const current = clean(input.current, LIMITS.text);
  if (current) survey.current = current;
  // The files the client wants of each property, when that was said.
  const files = cleanFiles(input.files);
  if (files) survey.files = files;
  const empty = !template && !survey.title && !survey.market && !survey.client && !survey.size && !brokers.length && !current && !files;
  return empty ? null : survey;
}

/** Whether the checklist asks for each of the three the team always confirms. */
function priorities(checklist) {
  const asked = new Set();
  for (const item of checklist || []) for (const k of item.keys || []) asked.add(k);
  return { rate: asked.has('rate') || asked.has('price'), sf: asked.has('sf'), expenses: asked.has('expenses') };
}

/**
 * Anonymous outreach as the page sent it: { names, describe } or null when it is not. names: up to
 * 10, each up to 80 characters. describe: how to describe the client when a landlord asks who it is
 * ("a national discount clothing retailer"), up to 160 characters; used in the confidential-client
 * answer (shared/followup.js).
 */
function cleanAnonymous(input) {
  if (!input) return null;
  const raw = isObj(input) && Array.isArray(input.names) ? input.names : [];
  const names = [];
  const seen = new Set();
  for (const n of raw) {
    const name = clean(n, 80);
    if (name.length < 2 || seen.has(name.toLowerCase())) continue;
    seen.add(name.toLowerCase());
    names.push(name);
    if (names.length >= 10) break;
  }
  const describe = isObj(input) ? clean(input.describe, 160) : '';
  return describe ? { names, describe } : { names };
}

/**
 * The email a project's drafts were made from, as the page sent it: { source, kind, name, type, saved }, or null.
 *   source   'saved' (a saved template, changed or not), 'pasted' or 'uploaded' (an email of the person's own)
 *   kind     for a saved one, 'industry' or 'client'; name: the template's name in the list
 *   saved    for a pasted or uploaded one, whether the person saved it as the client's template; type: under which project type
 * The email's text is never part of it.
 */
const TEMPLATE_SOURCES = ['saved', 'pasted', 'uploaded'];
function cleanTemplateUse(input) {
  if (!isObj(input) || !TEMPLATE_SOURCES.includes(input.source)) return null;
  const saved = input.source === 'saved';
  return { source: input.source, kind: saved && (input.kind === 'industry' || input.kind === 'client') ? input.kind : '', name: saved ? clean(input.name, 200) : '',
    type: clean(input.type, 80), saved: !saved && input.saved === true };
}

/**
 * What a project took from its client's profile (the Market Survey tool's Client Profiles), as the page sent it:
 *   { id, at, took: { files, size, brokers, anon }, said: [{ item, kind, was, now, at }] }, or null.
 *   id, at   the profile, and the time it was last saved when the project last took from it
 *   took     what the profile said then, in the project's own terms: the files the client wants ({ want, note } or
 *            null), the size requirement, the brokers, and anonymous outreach ({ names, describe } or null). A
 *            value of the project that is still what was taken has not been changed by hand, and follows the profile.
 *   said     what the person opening the project is told of a change to the profile: an item that followed it
 *            (`followed`, with what it was, to undo) or one changed by hand that the profile now differs from
 *            (`offer`). Kept until it is answered.
 */
const PROFILE_ITEMS = ['files', 'size', 'brokers', 'anon'];
const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
function cleanStart(item, v) {
  if (item === 'files') return cleanFiles(v);
  if (item === 'size') return clean(v, LIMITS.size);
  if (item === 'brokers') return (Array.isArray(v) ? v : []).map(cleanBroker).filter(Boolean).slice(0, LIMITS.brokers);
  return v ? cleanAnonymous(v) : null;
}
function cleanProfileUse(input) {
  if (!isObj(input) || !UUID_RE.test(String(input.id || ''))) return null;
  const took = {};
  for (const item of PROFILE_ITEMS) took[item] = cleanStart(item, isObj(input.took) ? input.took[item] : undefined);
  const said = [];
  for (const raw of Array.isArray(input.said) ? input.said : []) {
    if (!isObj(raw) || !PROFILE_ITEMS.includes(raw.item) || said.some(s => s.item === raw.item)) continue;
    said.push({ item: raw.item, kind: raw.kind === 'offer' ? 'offer' : 'followed', was: cleanStart(raw.item, raw.was), now: cleanStart(raw.item, raw.now), at: Number(raw.at) || 0 });
  }
  return { id: String(input.id), at: Number(input.at) || 0, took, said };
}

module.exports = { cleanChecklist, cleanSurvey, cleanFiles, cleanAnonymous, cleanTemplateUse, cleanProfileUse, priorities, PRIORITY_KEYS, LIMITS, FILE_WANTS };
