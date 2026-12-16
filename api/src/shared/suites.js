'use strict';
/**
 * The space on offer and its rate, held the way the Market Survey tool holds them
 * (cremarket: suiteRows, composeSuites, perSuite and composePerSuite in src/index.html).
 *
 *   sf    one size ("4,200 SF"), or a line per suite: "Suite 100 | 2,000 SF"
 *   rate  one figure for the property ("$32.00 + NNN"), or a line per suite IN THE SAME ORDER as
 *         sf: "Suite 100 | $32.00 + NNN", with "—" where a suite has no rate
 *
 * The survey reads the rate lines by their place, not by their name, so a rate that lists fewer
 * suites than sf, or lists them in another order, is read against the wrong suite there. What is
 * saved here is put in that form first (`alignSuites`). The page holds the same rules
 * (suiteRows, ratesBySuite and suiteValues in src/index.html): keep the two the same.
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
  if (suites.length > 1 && lines(rateText).length > 1) {
    const { rates, extra } = ratesBySuite(suites, rateText);
    rateText = composeRates(suites, rates, extra);
  }
  return { sf: sfOut, rate: rateText };
}

/** `data` (a record's values, changed in place) with its space and rate put in that form. → the keys changed */
function alignData(data) {
  if (!data || (data.sf === undefined && data.rate === undefined)) return [];
  const out = alignSuites({ sf: data.sf, rate: data.rate });
  const changed = [];
  for (const key of ['sf', 'rate']) {
    if (out[key] === (data[key] || '')) continue;
    if (out[key]) data[key] = out[key]; else delete data[key];
    changed.push(key);
  }
  return changed;
}

module.exports = { suiteRows, suiteLabel, suiteKey, rateLines, ratesBySuite, composeRates, splitSizeLine, alignSuites, alignData };
