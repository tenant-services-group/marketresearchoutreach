'use strict';
/**
 * What a reply writes to a board row that may already hold something.
 *
 * Three columns carry a reply's own data: Notes, Square footage and Flyer Link. When the row
 * already holds something different in one of them, the person has chosen what happens:
 *
 *   'replace'  the reply's value goes over what is there
 *   'keep'     what is there stays; only a blank column is filled
 *   'add'      what is there stays and the reply's value is put with it:
 *                Notes           the new note under the earlier ones, with the reply's date before it
 *                Square footage  "5,000 SF; 7,200 SF"
 *                Flyer Link      both links in a text column. A link column holds one link: it
 *                                takes the new one, and the earlier link is kept in Notes.
 *              Nothing is added twice: a value the row already carries is left as it is.
 *
 * mergeRow(held, incoming, { mode, types, has, when })
 *   held, incoming   { notes, squareFootage, flyerLink } as text
 *   types            the board's column type for each key ('link', 'text', 'numbers', …)
 *   has              which of the three columns the board has
 *   when             the reply's date (YYYY-MM-DD), put before a note that is added
 *   → { write: { key: text }, replaced: [titles], kept: [titles], added: [titles] }
 */

const DATA_COLUMNS = [['notes', 'Notes'], ['squareFootage', 'Square footage'], ['flyerLink', 'Flyer Link']];
const FILE_NOTE = '*File Attached*';
const MAX_NOTES = 2000;                  // what a Monday.com long text column holds
const EARLIER_LINK = 'Earlier flyer link: ';

const flat = v => String(v || '').replace(/\s+/g, ' ').trim().toLowerCase();
// A link column reads as "Flyer - https://…": the same link is the same value.
const same = (a, b, key) => flat(a) === flat(b) || (key === 'flyerLink' && !!flat(b) && flat(a).includes(flat(b)));
const bare = v => String(v || '').replace(FILE_NOTE, '').trim();
/** "12/09/2026" for "2026-12-09": the date a note is added under. */
const day = iso => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || '')); return m ? m[2] + '/' + m[3] + '/' + m[1] : ''; };
const urlIn = v => (/https?:\/\/[^\s"'<>]+/i.exec(String(v || '')) || [''])[0];

/** Earlier notes with more under them, inside what the column holds: the oldest text gives way first. */
function notesWith(earlier, more, filed) {
  const tail = filed ? ' ' + FILE_NOTE : '';
  const under = more.join('\n\n');
  const room = MAX_NOTES - tail.length - under.length - 2;
  let top = earlier;
  if (top.length > room) top = room > 20 ? '…' + top.slice(top.length - room + 1) : '';
  return ([top, under].filter(Boolean).join('\n\n') + tail).slice(0, MAX_NOTES);
}

function mergeRow(held, incoming, opts) {
  const mode = opts && opts.mode === 'keep' ? 'keep' : opts && opts.mode === 'add' ? 'add' : 'replace';
  const types = (opts && opts.types) || {}, has = (opts && opts.has) || {};
  const write = {}, said = { replaced: new Set(), kept: new Set(), added: new Set() };
  const differs = key => !!incoming[key] && !!held[key] && !same(held[key], incoming[key], key);

  // Square footage and Flyer Link first: a link column that takes a new link hands the earlier one to Notes.
  let earlierLink = '';
  for (const key of ['squareFootage', 'flyerLink']) {
    const value = incoming[key], there = held[key] || '';
    if (!value || !has[key]) continue;
    if (!there) { write[key] = value; continue; }
    if (!differs(key)) continue;                                  // the row already says this
    if (mode === 'keep') { said.kept.add(key); continue; }
    if (mode === 'replace') { said.replaced.add(key); write[key] = value; continue; }
    if (key === 'flyerLink' && types[key] === 'link') {
      write[key] = value;
      earlierLink = has.notes ? urlIn(there) : '';
      said[earlierLink ? 'added' : 'replaced'].add(key);
    } else if (key === 'squareFootage' && types[key] === 'numbers') {
      write[key] = value; said.replaced.add(key);                 // a number column holds one figure
    } else {
      const between = key === 'flyerLink' ? ' | ' : '; ';
      if (there.split(between).some(part => flat(part) === flat(value))) continue;   // already there, from an earlier reply
      write[key] = there.trim() + between + value;
      said.added.add(key);
    }
  }

  if (has.notes) {
    const value = incoming.notes || '', there = held.notes || '';
    if (mode === 'add' && there) {
      const earlier = bare(there), mine = bare(value);
      const more = [];
      const isNew = !!mine && !flat(earlier).includes(flat(mine));
      if (isNew) more.push((day(opts.when) ? day(opts.when) + ': ' : '') + mine);
      if (earlierLink && !earlier.includes(earlierLink)) more.push(EARLIER_LINK + earlierLink);
      const filed = there.includes(FILE_NOTE) || value.includes(FILE_NOTE);
      if (isNew) said.added.add('notes');
      if (more.length || (filed && !there.includes(FILE_NOTE))) write.notes = notesWith(earlier, more, filed);
    } else if (value || earlierLink) {
      const full = earlierLink ? notesWith(bare(value), [EARLIER_LINK + earlierLink], value.includes(FILE_NOTE)) : value;
      if (!there) { if (full) write.notes = full; }
      else if (!differs('notes')) { /* the row already says this */ }
      else if (mode === 'keep') said.kept.add('notes');
      else { said.replaced.add('notes'); write.notes = full; }
    }
  }

  const titles = set => DATA_COLUMNS.filter(([key]) => set.has(key)).map(([, title]) => title);
  return { write, replaced: titles(said.replaced), kept: titles(said.kept), added: titles(said.added) };
}

module.exports = { mergeRow, same, flat, DATA_COLUMNS, FILE_NOTE, MAX_NOTES };
