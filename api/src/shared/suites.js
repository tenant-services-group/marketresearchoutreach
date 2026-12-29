'use strict';
/**
 * The space on offer and its rate, held the way the Market Survey tool holds them
 * (cremarket: suiteRows, composeSuites, perSuite and composePerSuite in src/index.html).
 *
 *   sf    one size ("4,200 SF"), or a line per suite: "Suite 100 | 2,000 SF". The suite or floor
 *         is part of this value: the survey fills its Suite / Floor box from it and from nowhere
 *         else, so a suite kept apart (the "Suite / Floor" detail) is written into it (`foldSuite`):
 *         with its size, or as "Suite 100 |" while the size is still to come. A suite written where
 *         a size goes, with no size, is put in that form too (`nameAlone`)
 *   rate  one figure for the property ("$32.00 + NNN"), or a line per suite IN THE SAME ORDER as
 *         sf: "Suite 100 | $32.00 + NNN", with "—" where a suite has no rate
 *
 * The survey reads the rate lines by their place, not by their name, so a rate that lists fewer
 * suites than sf, or lists them in another order, is read against the wrong suite there. What is
 * saved here is put in that form first (`alignSuites`). The page writes the two the same way
 * (suiteRows and suiteValues in src/index.html): keep the two the same.
 *
 * The NNN estimate (expenses) can hold a line per suite too. It is left as it is given: the
 * survey reads one NNN figure for a property.
 */
const mapping = require('./mapping');

const lines = text => String(text || '').split('\n').map(l => l.trim()).filter(Boolean);

/** "Suite 100 | 2,000 SF" → { name: 'Suite 100', sf: '2,000 SF' }; "4,200 SF" → { name: '', sf: '4,200 SF' } */
function suiteRows(sf) {
  return lines(sf).map(line => {
    const k = line.indexOf('|');
    return k < 0 ? { name: '', sf: line } : { name: line.slice(0, k).trim(), sf: line.slice(k + 1).trim() };
  });
}
const suiteLabel = (r, k) => r.name || `Space ${k + 1}`;
/** "Suite 100", "Ste. 100", "#100" and "100" are the same suite. */
const suiteKey = s => String(s || '').toLowerCase().replace(/^(?:suite|ste|unit)\b\.?\s*/, '').replace(/^#\s*/, '').replace(/\s+/g, ' ').trim();

/** A rate's lines: [{ name, value }], "—" read as no rate. */
function rateLines(rate) {
  return lines(rate).map(line => {
    const k = line.lastIndexOf('|');
    const value = (k < 0 ? line : line.slice(k + 1)).trim();
    return { name: k < 0 ? '' : line.slice(0, k).trim(), value: value === '—' || value === '-' ? '' : value };
  });
}

/**
 * The rate of each suite, in the suites' order: under the suite's name where the rate names one,
 * else by its place. → { rates: [text], extra: [{ name, value }] }, `extra` being the rate lines
 * that name a suite the list does not have.
 */
function ratesBySuite(suites, rate) {
  const given = rateLines(rate);
  const n = suites.length;
  if (given.length <= 1 && !(given[0] && given[0].name)) return { rates: suites.map(() => (given[0] ? given[0].value : '')), extra: [] };
  const rates = new Array(n).fill(null);
  const left = [];
  given.forEach((g, i) => {
    if (!g.name) { left.push([g, i]); return; }
    const at = suites.findIndex((r, k) => rates[k] === null && suiteKey(suiteLabel(r, k)) === suiteKey(g.name));
    if (at === -1) left.push([g, i]); else rates[at] = g.value;
  });
  const extra = [];
  for (const [g, i] of left) {
    if (g.name) { extra.push(g); continue; }
    // a line that names no suite: the suite in the same place, or else the next one without a rate
    const at = i < n && rates[i] === null ? i : rates.indexOf(null);
    if (at !== -1) rates[at] = g.value;
  }
  return { rates: rates.map(r => r || ''), extra };
}

/** The rates of a list of suites, as one value: said once when every suite has the same, else a line per suite. */
function composeRates(suites, rates, extra) {
  const clean = rates.map(v => String(v || '').trim());
  const more = (extra || []).filter(x => x.value).map(x => `${x.name} | ${x.value}`);
  if (!more.length && clean.every(v => v === clean[0])) return clean[0] || '';
  return suites.map((r, k) => `${suiteLabel(r, k)} | ${clean[k] || '—'}`).concat(more).join('\n');
}

// "$32.00/SF NNN" is a rate; "$1,250,000" on a size line is a price and is left where it is.
const MONEY = /\$\s*(\d[\d,]*(?:\.\d+)?)/;
function looksLikeRate(s) {
  const m = MONEY.exec(s);
  if (!m) return false;
  return parseFloat(m[1].replace(/,/g, '')) < 1000 || /\b(?:p?sf|nnn|fsg?|mg|gross|net|yr|year|annual(?:ly)?|mo|month(?:ly)?)\b/i.test(s);
}
const SIZE_THEN_RATE = /^(.*?\d[\d,.]*\s*(?:r?sf|sq\.?\s*ft\.?|square\s+f(?:ee|oo)t))\s*(?:[@,;:–-]|\bat\b|\bfor\b)?\s*(\$\s*\d.*)$/i;
/**
 * A size line that carries the suite's rate ("Suite 100 | 2,000 SF | $32.00 NNN",
 * "2,000 SF at $32.00/SF NNN") → { line: the size alone, rate: the rate, or '' }.
 */
function splitSizeLine(line) {
  const parts = line.split('|').map(p => p.trim());
  if (parts.length >= 3) {
    const at = parts.findIndex((p, i) => i > 0 && looksLikeRate(p) && !/\d[\d,]*\s*(?:r?sf|sq)/i.test(p));
    if (at !== -1 && parts.some((p, i) => i !== at && i > 0 && /\d/.test(p))) {
      return { line: parts.filter((p, i) => i !== at).join(' | '), rate: parts[at] };
    }
  }
  const head = parts.length > 1 ? parts.slice(0, -1).join(' | ') + ' | ' : '';
  const m = SIZE_THEN_RATE.exec(parts[parts.length - 1]);
  if (m && looksLikeRate(m[2])) return { line: head + m[1].trim(), rate: m[2].trim() };
  return { line, rate: '' };
}

/**
 * { sf, rate } as given → { sf, rate } in the form both tools read:
 *   - a rate written on a size line is moved to the rate (kept only where that suite has none);
 *   - with two or more suites, the rate is one figure, or a line per suite in the suites' order.
 * Nothing else is reworded, and a value that is already in that form comes back as it was.
 */
function alignSuites({ sf, rate }) {
  let sizes = lines(sf);
  let rateText = lines(rate).join('\n');
  // a rate that sits in the size field
  const moved = sizes.map(splitSizeLine);
  if (moved.some(x => x.rate)) {
    sizes = moved.map(x => x.line);
    const rows = suiteRows(sizes.join('\n'));
    const had = ratesBySuite(rows, rateText);
    const found = moved.map(x => (x.rate ? mapping.normalizeRate(x.rate) : ''));
    const rates = rows.map((r, k) => had.rates[k] || found[k] || '');
    rateText = rows.length > 1 ? composeRates(rows, rates, had.extra) : rates[0] || rateText;
  }
  const sfOut = sizes.join('\n');
  const suites = suiteRows(sfOut);
  // (one rate line that names its suite is that suite's rate alone, not the rate of them all)
  const given = rateLines(rateText);
  if (suites.length > 1 && (given.length > 1 || (given[0] && given[0].name))) {
    const { rates, extra } = ratesBySuite(suites, rateText);
    rateText = composeRates(suites, rates, extra);
  }
  return { sf: sfOut, rate: rateText };
}

/** "200" → "Suite 200"; "Suite 200", "2nd Floor", "Bldg B" stay as written (as replymap.js names a suite). */
const LABEL_WORD = /^(?:suites?|ste|units?|floors?|levels?|bldg|building|bay|pad|lot)\b/;
/** "suite 500" → "Suite 500": the word a reader wrote in small letters, as it is written everywhere else. */
const capName = s => s.replace(LABEL_WORD, w => w[0].toUpperCase() + w.slice(1));
function asSuite(raw) {
  const s = String(raw || '').replace(/\s+/g, ' ').trim();
  return /^(?:#\s*)?[\w-]{1,6}$/.test(s) && !/^(?:suite|ste|unit|floor|bldg)$/i.test(s) ? 'Suite ' + s.replace(/^#\s*/, '') : capName(s);
}
/**
 * A suite or floor kept apart from the size it belongs to → { sf, suite }, the suite written with
 * the size ("Suite 502 | 940 SF") and no longer kept apart. Only where it is clear which size it
 * is the suite of: one size, with no suite of its own (or with this same suite), or no size yet
 * ("Suite 502 |"). With another suite's size, or with several sizes, both come back as they were.
 */
function foldSuite({ sf, suite }) {
  const name = asSuite(suite);
  const sizes = lines(sf);
  // With no size at all, the suite is a space whose size is still to come ("Suite 502 |", as the page
  // writes a suite typed without one): kept apart, it would never reach a survey.
  if (name && !sizes.length && !/^(?:suites?|ste|units?|floors?|bldg)\.?$/i.test(name)) return { sf: `${name} |`, suite: '' };
  if (!name || sizes.length !== 1) return { sf: sf || '', suite: suite || '' };
  const k = sizes[0].indexOf('|');
  if (k < 0) return { sf: `${name} | ${sizes[0]}`, suite: '' };
  return suiteKey(sizes[0].slice(0, k)) === suiteKey(name) ? { sf: sizes[0], suite: '' } : { sf: sizes[0], suite: suite || '' };
}
/**
 * A space value that is a suite or floor and nothing else ("Suite 500", "ste 500", "#500",
 * "5th Floor"), written where a size goes: the suite, its size still to come ("Suite 500 |").
 * Left as it stood, the survey reads the words as the size and its Suite / Floor box stays empty.
 * A figure alone ("500") is a size, and any other line is left as it is.
 */
// A suite, unit or floor with its number or letter, and nothing after it. ("Space available" and "Floor plan" are not names.)
const NAME_ALONE = /^(?:(?:suites?|ste|units?|spaces?|floors?|fl|levels?|bldg|building|bay|pad|lot)\b\.?\s*#?\s*(?=[\w-]*\d|[a-z]\b)[\w-]+(?:\s*(?:&|and|\/)\s*[\w-]+)*|#\s*[\w-]*\d[\w-]*|\d+(?:st|nd|rd|th)\s+(?:floor|fl|level)\b\.?|(?:first|second|third|fourth|fifth|sixth|ground|lower|upper|main|top|mezzanine|basement)\s+(?:floor|level))$/i;
function nameAlone(sf) {
  return lines(sf).map(line => (line.indexOf('|') < 0 && NAME_ALONE.test(line) ? `${capName(line)} |` : line)).join('\n');
}

/* ── a size as a reply words it ─────────────────────────────────────────────────
 * A reply does not write "Floor 1 | 19,319 SF". It writes "Floor 1 – 19,319 SF (two suites)", and
 * often the total first: "28,093 SF building: Floor 1 – 19,319 SF, Floor 2 – 8,774 SF". Read as
 * they stand, the floor is taken for part of the size, the remark with it, and the total for a
 * third space. `tidySizes` puts each line in the one form (the suite or floor, a bar, the size
 * alone) and gives back what it took out, as lines for the notes.
 */
const SIZE_IN = /(?:[±~]\s*|\b(?:approx(?:imately)?\.?|about|up to)\s+)?\d[\d,]*(?:\.\d+)?(?:\s*(?:-|–|—|to)\s*\d[\d,]*(?:\.\d+)?)?\s*(?:r?sf|sq\.?\s*ft\.?|square\s+f(?:ee|oo)t)\b\.?/i;
// What names a space: "Suite 300", "Ste. 300-310", "#200", "Unit B", "Floor 1", "2nd Floor", "Ground Floor", "Bldg A", "Bay 4"
const NAME_SRC = '(?:(?:suites?|ste|units?|spaces?|floors?|fl|levels?|bldg|building|bay|pad|lot)\\b\\.?\\s*#?\\s*[\\w-]+(?:\\s*(?:&|and|\\/)\\s*[\\w-]+)*|#\\s*[\\w-]+|\\d+(?:st|nd|rd|th)\\s+(?:floor|fl|level)\\b\\.?|(?:first|second|third|fourth|fifth|sixth|ground|lower|upper|main|top|mezzanine|basement)\\s+(?:floor|level))';
const SPACE_NAME = new RegExp('^' + NAME_SRC + '$', 'i');
// "Floor 1 – 19,319 SF": the name, what parts it from its size, and the rest. Tried first, so that "1 – 19,319 SF" is not read as a range.
const NAME_THEN = new RegExp('^(' + NAME_SRC + ')\\s*(?:[:;,–—-]\\s*)?(?=[±~]?\\s*(?:approx|about|up to|\\d))(.*)$', 'i');
const TOTAL_NAME = /^(?:total|in total|total available|total size|total sf|building|whole building|entire building|building total|building size|combined)$/i;
const trimEnds = s => String(s || '').replace(/^[\s:;,–—-]+|[\s:;,–—-]+$/g, '').trim();
/** "19,319 SF" → 19319; a range, or no figure → 0 */
function oneFigure(size) {
  const nums = String(size || '').match(/\d[\d,]*(?:\.\d+)?/g) || [];
  return nums.length === 1 ? parseFloat(nums[0].replace(/,/g, '')) : 0;
}
/** A line with no name at its start (or its name before a bar): the size, what is written before it, and after. */
function sizePartsPlain(name, rest, m) {
  const head = trimEnds(rest.slice(0, m.index)), tail = rest.slice(m.index + m[0].length).trim();
  if (looksLikeRate(tail)) return null;
  if (head) {
    if (name || !(SPACE_NAME.test(head) || TOTAL_NAME.test(head))) return null;
    name = head;
  }
  const inner = /^\((.*)\)\.?$/.exec(tail);
  return { name, size: m[0].replace(/\.$/, '').trim(), remark: trimEnds(inner ? inner[1] : tail) };
}
/** One size line → { name, size, remark }, or null when it is not a size this can take apart. */
function sizeParts(line) {
  const k = line.indexOf('|');
  let name = k < 0 ? '' : line.slice(0, k).trim();
  const rest = k < 0 ? line : line.slice(k + 1).trim();
  if (rest.indexOf('|') !== -1) return null;                    // "Suite 100 | 2,000 SF | $32.00": splitSizeLine's
  // the name first, where the line starts with one: what follows it is the size
  const led = name ? null : NAME_THEN.exec(rest);
  const after = led ? led[2] : rest;
  const m = SIZE_IN.exec(after);
  if (!m || (led && trimEnds(after.slice(0, m.index)))) return led ? null : (m ? sizePartsPlain(name, rest, m) : null);
  if (led) name = led[1].trim();
  const head = led ? '' : trimEnds(after.slice(0, m.index)), tail = after.slice(m.index + m[0].length).trim();
  if (looksLikeRate(tail)) return null;                         // "2,000 SF at $32.00 NNN": the rate is moved by alignSuites
  if (head) {
    if (name || !(SPACE_NAME.test(head) || TOTAL_NAME.test(head))) return null;      // words this does not know: left as written
    name = head;
  }
  const inner = /^\((.*)\)\.?$/.exec(tail);
  return { name, size: m[0].replace(/\.$/, '').trim(), remark: trimEnds(inner ? inner[1] : tail) };
}
/**
 * sf as read → { sf, notes }: each line as "Floor 1 | 19,319 SF"; a remark written after a size
 * ("(two suites)") and a total that the spaces listed add up to are taken out of it and come back
 * in `notes`. A value already in that form, or one this cannot take apart, comes back as it was.
 */
function tidySizes(sf) {
  const notes = [];
  const rows = lines(sf).map(line => ({ line, p: sizeParts(line) }));
  for (const r of rows) {
    if (!r.p) continue;
    if (r.p.remark) notes.push(`${r.p.name || r.p.size}: ${r.p.remark.replace(/\.$/, '')}.`);
    r.out = TOTAL_NAME.test(r.p.name) ? r.p.size : r.p.name ? `${r.p.name} | ${r.p.size}` : r.p.size;
  }
  // A total is not another space: the one line whose figure is the sum of all the others'.
  if (rows.length >= 3 && rows.every(r => r.p && oneFigure(r.p.size))) {
    const figs = rows.map(r => oneFigure(r.p.size)), sum = figs.reduce((a, b) => a + b, 0);
    const at = rows.findIndex((r, i) => (!r.p.name || TOTAL_NAME.test(r.p.name)) && Math.abs(figs[i] * 2 - sum) < 0.5);
    if (at !== -1 && rows.filter((r, i) => i !== at && r.p.name && !TOTAL_NAME.test(r.p.name)).length === rows.length - 1) {
      notes.unshift(`Total: ${rows[at].p.size}.`);
      rows.splice(at, 1);
    }
  }
  return { sf: rows.map(r => r.out || r.line).join('\n'), notes };
}

/**
 * A size given for a property that holds one suite whose size was still to come ("Suite 502 |"):
 * the size of that suite ("Suite 502 | 940 SF"), so the suite is not lost when its size arrives.
 * Anything else given (a suite of its own, several lines, nothing) comes back as it was.
 */
function sizeForSuite(stored, given) {
  const had = lines(stored), now = lines(given);
  if (had.length !== 1 || now.length !== 1 || now[0].indexOf('|') >= 0) return given;
  const k = had[0].indexOf('|');
  if (k <= 0 || had[0].slice(k + 1).trim() || NAME_ALONE.test(now[0])) return given;
  return `${had[0].slice(0, k).trim()} | ${now[0]}`;
}

/** `data` (a record's values, changed in place) with its suite, space and rate put in that form. → the keys changed */
function alignData(data) {
  if (!data || (data.sf === undefined && data.rate === undefined && data.suite === undefined)) return [];
  const folded = foldSuite({ sf: nameAlone(data.sf), suite: data.suite });
  const out = Object.assign({ suite: folded.suite }, alignSuites({ sf: folded.sf, rate: data.rate }));
  const changed = [];
  for (const key of ['suite', 'sf', 'rate']) {
    if (out[key] === (data[key] || '')) continue;
    if (out[key]) data[key] = out[key]; else delete data[key];
    changed.push(key);
  }
  return changed;
}

module.exports = { suiteRows, suiteLabel, suiteKey, rateLines, ratesBySuite, composeRates, splitSizeLine, asSuite, foldSuite, nameAlone, sizeForSuite, alignSuites, alignData, tidySizes };
