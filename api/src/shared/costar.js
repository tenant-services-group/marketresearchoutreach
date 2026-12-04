'use strict';
/**
 * CoStar spreadsheet exports.
 *
 * CoStar's column titles are stable, so a recognized export is mapped by title
 * with fixed rules — no AI matching, nothing guessed. Columns are found by
 * name, so any subset in any order works. House rules applied here:
 *
 *   Property Name   blank → the street address becomes the name
 *   Address         "Street, City, ST 75041" (5-digit ZIP)
 *   Asking Rate     blank when CoStar shows an estimate, "Not Disclosed" or "Withheld"
 *   Expenses        left blank (CoStar's "operating expenses" column is a tax line only)
 *   Lease Type      not imported
 *   SF Available    blank when nothing is available; the row is flagged for review
 *   Demographics    columns titled "2025 Avg Age(1m)" are read by year, measure and radius
 *                   (see DEMOGRAPHICS below)
 */

const norm = s => String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim();

const SIGNATURE = [
  'propertyid', 'property address', 'total available space (sf)', 'rent/sf/yr', 'rba',
  'submarket name', 'submarket cluster', 'leasing company name', 'building class', 'percent leased',
];

/** True when the header row looks like a CoStar export. */
function isCoStarExport(headers) {
  const set = new Set(headers.map(norm));
  if (SIGNATURE.filter(h => set.has(h)).length >= 5) return true;
  // a short export of addresses plus demographics columns is CoStar too
  return set.has('property address') && headers.some(h => demoColumn(h));
}

/* ── DEMOGRAPHICS ────────────────────────────────────────────────────────────
 * CoStar titles these columns "<year> <measure>(<miles>m)": "2025 Avg Age(1m)",
 * "2030 Med HH Inc(3m)". An export can hold hundreds of them (age bands, by sex,
 * income brackets). Only these are read: average or median age, average or median
 * household income, households, and population.
 *
 * A survey field asks for one by its name: "Average Age (1-Mile)" reads the 1-mile
 * average age. Without a radius in the name it is 3 miles. Without a year in the
 * name it is the current estimate (the first year from last year on), else the
 * latest year the export has.
 */
const DEMO_COL = /^(20\d{2})\s+(.+?)\s*\((\d+)\s*m\)$/i;
function demoColumn(header) {
  const m = DEMO_COL.exec(String(header == null ? '' : header).trim());
  if (!m) return null;
  const what = norm(m[2]);
  const raw = canon(m[2]);
  const stat = /\b(avg|average)\b/.test(what) ? 'avg' : /\b(med|median)\b/.test(what) ? 'med' : '';
  let measure = '';
  if (/^(avg|average|med|median) age$/.test(what)) measure = 'age';
  else if (/^(avg|average|med|median) (hh|household) inc(ome)?$/.test(what)) measure = 'income';
  else if (/^(total )?pop(ulation)?$/.test(what)) measure = 'pop';
  else if (/^(total )?(households|hhs)$/.test(what)) measure = 'hh';
  // any other measure ("Avg HH Size", "Pop Age 25-29") can still be read by a field named after it
  return { year: +m[1], measure, stat: measure === 'age' || measure === 'income' ? stat : '', radius: +m[3], raw };
}

/** A measure's name reduced to the words CoStar uses, so "Average Household Size" meets "Avg HH Size". */
function canon(text) {
  return norm(text).replace(/\bhouseholds?\b|\bhhs\b/g, 'hh').replace(/\baverage\b/g, 'avg').replace(/\bmedian\b/g, 'med')
    .replace(/\bpopulation\b/g, 'pop').replace(/\bincome\b/g, 'inc').replace(/[^a-z0-9<>$+]+/g, ' ').trim();
}
const DEMO_KEYS = { population: 'pop', households: 'hh', income: 'income', avgincome: 'income', avgage: 'age', medage: 'age' };
/** What a survey field asks of the demographics columns, or null when it is not a demographics field. */
function demoField(f) {
  const label = norm(f.label);
  const mile = /(\d+)\s*-?\s*(?:miles?|mi)\b/.exec(label);
  let measure = DEMO_KEYS[f.key] || '';
  if (!measure && mile) {
    if (/\binc(ome)?\b/.test(label)) measure = 'income';
    else if (/\bage\b/.test(label)) measure = 'age';
    else if (/\bpop(ulation)?\b/.test(label)) measure = 'pop';
    else if (/\b(households|hhs)\b/.test(label)) measure = 'hh';
  }
  const year = /\b(20\d{2})\b/.exec(label);
  if (!measure) {
    // a field named after any other CoStar measure, with its radius: "Avg HH Size (1-Mile)"
    if (!mile) return null;
    const raw = canon(label.replace(mile[0], ' ').replace(/\b20\d{2}\b/, ' '));
    return raw ? { measure: '', raw, stats: [''], radius: +mile[1], year: year ? +year[1] : null } : null;
  }
  const said = /\b(avg|average)\b/.test(label) ? 'avg' : /\b(med|median)\b/.test(label) ? 'med' : '';
  return {
    measure,
    stats: measure === 'pop' || measure === 'hh' ? [''] : said ? [said]
      : f.key === 'medage' ? ['med', 'avg'] : f.key === 'avgincome' ? ['avg', 'med'] : (measure === 'age' ? ['avg', 'med'] : ['med', 'avg']),
    radius: mile ? +mile[1] : 3,
    year: year ? +year[1] : null,
  };
}
/** The one column a demographics field reads, or null. */
function pickDemoColumn(spec, cols, thisYear) {
  for (const stat of spec.stats) {
    const fit = cols.filter(c => c.radius === spec.radius && (!spec.year || c.year === spec.year)
      && (spec.measure ? c.measure === spec.measure && c.stat === stat : c.raw === spec.raw));
    if (!fit.length) continue;
    fit.sort((a, b) => a.year - b.year);
    return fit.find(c => c.year >= thisYear - 1) || fit[fit.length - 1];
  }
  return null;
}
function demoValue(measure, raw) {
  const n = num(raw);
  if (!(n > 0)) return '';
  if (measure === 'age') return String(Math.round(n * 10) / 10);
  if (measure === 'income') return '$' + Math.round(n).toLocaleString('en-US');
  if (!measure && n < 1000) return String(Math.round(n * 10) / 10);         // a size, a share, an age
  return Math.round(n).toLocaleString('en-US');
}

const blank = v => v == null || String(v).trim() === '';
const text = v => (blank(v) ? '' : String(v).trim());
const num = v => {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const n = parseFloat(String(v == null ? '' : v).replace(/[$,\s]/g, ''));
  return Number.isFinite(n) ? n : null;
};
const commas = n => Math.round(n).toLocaleString('en-US');

/** 9722367645 → 972.236.7645 */
function phone(v) {
  const d = String(v == null ? '' : v).replace(/\D/g, '').replace(/^1(?=\d{10}$)/, '');
  return d.length === 10 ? `${d.slice(0, 3)}.${d.slice(3, 6)}.${d.slice(6)}` : text(v);
}

/** 20'0" → 20'   ·   17'6" stays   ·   12'0"w x 14'0"h → 12'w x 14'h */
const feet = s => text(s).replace(/(\d)'0"/g, "$1'");

/** "2/12'0"w x 14'0"h" → "2 (12'w x 14'h)" */
function doors(v) {
  const s = feet(v);
  const m = /^(\d+)\s*\/\s*(.+)$/.exec(s);
  return m ? `${m[1]} (${m[2]})` : s;
}

const GENERIC_NAME = /^(building|bldg|phase|unit)\s+[\w-]{1,4}$/i;
const RATE_WITHHELD = /\(est\.?\)|estimate|not disclosed|withheld/i;

/**
 * Field builders. Each receives get(columnTitle) and returns the raw value for
 * that survey field (or '' / null to leave it blank). `uses` lists the CoStar
 * columns the builder reads, for the "column matches" summary shown to the user.
 */
const textOf = col => ({ uses: [col], build: get => text(get(col)) });
const sizeOf = col => ({ uses: [col], build(get) { const n = num(get(col)); return n && n > 0 ? commas(n) : ''; } });
const firstOf = (cols, shape) => ({ uses: cols, build(get) { for (const c of cols) { const v = shape ? shape(get(c)) : text(get(c)); if (v) return v; } return ''; } });
const countOf = col => ({ uses: [col], build(get) { const n = num(get(col)); return n && n > 0 ? String(Math.round(n)) : ''; } });
const BUILDERS = {
  name: {
    uses: ['Property Name', 'Building Park', 'Property Address'],
    build(get) {
      const name = text(get('Property Name'));
      const park = text(get('Building Park'));
      if (name && GENERIC_NAME.test(name) && park && norm(park) !== norm(name)) return `${park} – ${name}`;
      return name || text(get('Property Address'));
    },
  },
  address: {
    uses: ['Property Address', 'City', 'State', 'Zip'],
    build(get) {
      const street = text(get('Property Address'));
      const zip = (/\d{5}/.exec(text(get('Zip'))) || [''])[0];
      const cityState = [text(get('City')), [text(get('State')), zip].filter(Boolean).join(' ')].filter(Boolean).join(', ');
      // Always the full address, even when the street also serves as the property name: the
      // Lease Tracker reads this field when a property moves on to negotiation. The survey
      // pages drop the repeated street when they print the name above it.
      return [street, cityState].filter(Boolean).join(', ');
    },
  },
  sf: {
    uses: ['Total Available Space (SF)'],
    build(get) { const n = num(get('Total Available Space (SF)')); return n && n > 0 ? n : ''; },
  },
  // The asking rent as CoStar writes it. "Average Weighted Rent" is CoStar's own average for the
  // building, not an asking rent, and is deliberately not used: the rate is left for the researcher.
  rate: {
    uses: ['Rent/SF/Yr'],
    build(get) {
      const s = text(get('Rent/SF/Yr'));
      if (!s || RATE_WITHHELD.test(s)) return '';
      return s.replace(/\s*-\s*/g, '-');
    },
  },
  // A total asking price, for land or a building for sale. Written as dollars with no cents.
  price: {
    uses: ['For Sale Price'],
    build(get) {
      const raw = get('For Sale Price');
      const n = num(raw);
      if (n && n > 0) return '$' + Math.round(n).toLocaleString('en-US');
      const s = text(raw);
      return !s || RATE_WITHHELD.test(s) || /^0+(\.0+)?$/.test(s) ? '' : s;
    },
  },
  expenses: { uses: [], build: () => '' },   // deliberately blank
  ltype: { uses: [], build: () => '' },      // deliberately not imported
  contact: {
    uses: ['Leasing Company Contact', 'Primary Agent Name', 'Leasing Company Name', 'Leasing Company Phone', 'Owner Name'],
    build(get) {
      const who = [text(get('Leasing Company Contact')) || text(get('Primary Agent Name')), text(get('Leasing Company Name'))].filter(Boolean).join(', ');
      const tel = phone(get('Leasing Company Phone'));
      if (who) return [who, tel].filter(Boolean).join(' · ');
      return text(get('True Owner Name')) || text(get('Owner Name'));
    },
  },
  submarket: { uses: ['Submarket Name'], build: get => text(get('Submarket Name')) },
  // the rest of what a CoStar report carries, each to a field of its own
  proptype: textOf('Property Type'),
  bldgstatus: textOf('Building Status'),
  cluster: textOf('Submarket Cluster'),
  county: textOf('County Name'),
  stories: countOf('Number of Stories'),
  parkingspaces: countOf('Number of Parking Spaces'),
  typfloor: sizeOf('Typical Floor Size'),
  maxcontig: sizeOf('Max Building Contiguous Space'),
  maxfloorcontig: sizeOf('Max Floor Contiguous Space'),
  smallest: sizeOf('Smallest Available Space'),
  directavail: sizeOf('Direct Available Space'),
  directvacant: sizeOf('Direct Vacant Space'),
  subletavail: sizeOf('Sublet Available Space'),
  subletvacant: sizeOf('Sublet Vacant Space'),
  taxes: textOf('Building Tax Expenses'),
  // who owns it, who lists it, who manages it: collected for the Lease Tracker, each part to its own field
  owner: firstOf(['True Owner Name', 'Owner Name', 'Recorded Owner Name']),
  ownercontact: firstOf(['True Owner Contact', 'Owner Contact', 'Recorded Owner Contact']),
  ownerphone: firstOf(['True Owner Phone', 'Owner Phone', 'Recorded Owner Phone'], phone),
  owneraddr: {
    uses: ['True Owner Address', 'True Owner City State Zip', 'Owner Address', 'Owner City State Zip', 'Recorded Owner Address', 'Recorded Owner City State Zip'],
    build(get) {
      for (const who of ['True Owner', 'Owner', 'Recorded Owner']) {
        const a = [text(get(`${who} Address`)), text(get(`${who} City State Zip`))].filter(Boolean).join(', ');
        if (a) return a;
      }
      return '';
    },
  },
  brokerco: textOf('Leasing Company Name'),
  brokername: firstOf(['Leasing Company Contact', 'Primary Agent Name']),
  brokerphone: firstOf(['Leasing Company Phone'], phone),
  brokeremail: textOf('Leasing Company Email'),
  brokeraddr: {
    uses: ['Leasing Company Address', 'Leasing Company City State Zip'],
    build: get => [text(get('Leasing Company Address')), text(get('Leasing Company City State Zip'))].filter(Boolean).join(', '),
  },
  propmanager: textOf('Property Manager Name'),
  pmcontact: textOf('Property Manager Contact'),
  pmphone: firstOf(['Property Manager Phone'], phone),
  developer: textOf('Developer Name'),
  architect: textOf('Architect Name'),
  crossstreet: textOf('Cross Street'),
  cranes: textOf('Number of Cranes'),
  construction: textOf('Construction Material'),
  heating: textOf('Heating'),
  sewer: textOf('Sewer'),
  water: textOf('Water'),
  gas: textOf('Gas'),
  class: { uses: ['Building Class'], build: get => text(get('Building Class')) },
  bldgsf: { uses: ['RBA'], build(get) { const n = num(get('RBA')); return n && n > 0 ? n : ''; } },
  yearbuilt: {
    uses: ['Year Built', 'Year Renovated'],
    build(get) {
      const built = num(get('Year Built')), reno = num(get('Year Renovated'));
      if (!built) return '';
      return reno && reno > built ? `${built} / ${reno}` : String(built);
    },
  },
  parking: {
    uses: ['Parking Ratio'],
    build(get) { const n = num(get('Parking Ratio')); return n && n > 0 ? `${Math.round(n * 100) / 100}/1,000 SF` : ''; },
  },
  occupancy: {
    uses: ['Percent Leased'],
    build(get) {
      const v = get('Percent Leased');
      if (blank(v)) return '';
      return typeof v === 'number' ? `${Math.round(v * 100) / 100}%` : text(v);
    },
  },
  amenities: { uses: ['Amenities', 'Features'], build: get => text(get('Amenities')) || text(get('Features')) },
  clearheight: { uses: ['Ceiling Ht', 'Clear Height'], build: get => feet(get('Ceiling Ht')) || feet(get('Clear Height')) },
  docks: {
    uses: ['Number of Loading Docks'],
    build(get) { const v = get('Number of Loading Docks'); return typeof v === 'number' ? String(v) : doors(v); },
  },
  drivein: { uses: ['Drive Ins'], build: get => doors(get('Drive Ins')) },
  power: { uses: ['Power'], build: get => text(get('Power')) },
  officepct: {
    uses: ['Office Space'],
    build(get) { const n = num(get('Office Space')); return n && n > 0 ? `${commas(n)} SF` : ''; },
  },
  columns: { uses: ['Column Spacing'], build: get => text(get('Column Spacing')) },
  sprinkler: { uses: ['Sprinklers'], build: get => text(get('Sprinklers')) },
  rail: { uses: ['Rail Lines'], build: get => (blank(get('Rail Lines')) ? '' : 'Yes') },
  centertype: {
    uses: ['Property Type', 'Secondary Type'],
    build(get) {
      const m = /\(([^)]+)\)/.exec(text(get('Property Type')));
      return m ? m[1] : text(get('Secondary Type'));
    },
  },
  anchors: { uses: ['Anchor Tenants'], build: get => text(get('Anchor Tenants')) },
  acreage: {
    uses: ['Land Area (AC)'],
    build(get) { const n = num(get('Land Area (AC)')); return n && n > 0 ? String(Math.round(n * 100) / 100) : ''; },
  },
  zoning: { uses: ['Zoning'], build: get => text(get('Zoning')) },
  zoninguse: { uses: ['Zoning'], build: get => text(get('Zoning')) },
  notes: {
    uses: ['Building Status', 'Rail Lines'],
    build(get) {
      const out = [];
      const status = text(get('Building Status'));
      if (status && !/^existing$/i.test(status)) out.push(status);
      const rail = text(get('Rail Lines'));
      if (rail) out.push(`Rail: ${rail}`);
      return out.join('. ');
    },
  },
};

/**
 * Build survey properties from a CoStar export.
 * `normalize(field, raw)` conforms each value to its field type.
 * `fallback` maps remaining fields (custom or unrecognized) to columns by title.
 */
function buildProperties({ headers, rows, fields, maxProps, normalize, fallback }) {
  const index = new Map();
  headers.forEach((h, i) => { const k = norm(h); if (k && !index.has(k)) index.set(k, i); });
  const has = title => index.has(norm(title));

  // demographics fields read their own column; a field with no such column is matched the usual way
  const demoCols = headers.map((h, i) => { const d = demoColumn(h); return d ? Object.assign(d, { i }) : null; }).filter(Boolean);
  const demo = new Map();
  if (demoCols.length) {
    const thisYear = new Date().getFullYear();
    for (const f of fields) {
      const spec = demoField(f);
      const col = spec && pickDemoColumn(spec, demoCols, thisYear);
      if (col) demo.set(f.key, col);
    }
  }

  const handled = fields.filter(f => BUILDERS[f.key] && !demo.has(f.key));
  const others = fields.filter(f => !BUILDERS[f.key] && !demo.has(f.key));
  const extra = fallback(headers, others);                 // { fieldKey: [columnIndex…] }

  const properties = [];
  let skipped = 0;
  for (const row of rows) {
    const get = title => { const i = index.get(norm(title)); return i === undefined ? null : row[i]; };
    const values = {};
    for (const f of handled) {
      let raw = BUILDERS[f.key].build(get);
      // A count-only field keeps just the leading number of "2 (12'w x 14'h)".
      if (f.type === 'number' && typeof raw === 'string') raw = (/^\d+/.exec(raw) || [''])[0];
      const v = normalize(f, raw);
      if (v) values[f.key] = v;
    }
    for (const f of fields) {
      const col = demo.get(f.key);
      if (!col) continue;
      const v = demoValue(col.measure, row[col.i]);
      if (v) values[f.key] = v;
    }
    for (const f of others) {
      const cols = extra[f.key];
      if (!cols) continue;
      const v = normalize(f, cols.length === 1 ? row[cols[0]] : cols.map(c => row[c]).filter(x => !blank(x)).join(', '));
      if (v) values[f.key] = v;
    }
    if (!values.name && !values.address) { skipped++; continue; }
    if (properties.length >= maxProps) { skipped++; continue; }
    const flags = [];
    const avail = num(get('Total Available Space (SF)'));
    if (has('Total Available Space (SF)') && !(avail > 0)) flags.push('no-availability');
    properties.push({ values, page: null, flags });
  }

  const matched = [];
  const unmatched = [];
  const blankByRule = [];
  for (const f of fields) {
    if (demo.has(f.key)) { matched.push({ key: f.key, label: f.label, columns: [String(headers[demo.get(f.key).i])] }); continue; }
    const b = BUILDERS[f.key];
    if (b && !b.uses.length) { blankByRule.push(f.label); continue; }
    const cols = b ? b.uses.filter(has) : (extra[f.key] || []).map(i => headers[i]);
    if (cols.length) matched.push({ key: f.key, label: f.label, columns: cols });
    else unmatched.push(f.label);
  }
  return { properties, skipped, matched, unmatched, blankByRule };
}

module.exports = { isCoStarExport, buildProperties, demoColumn, demoField, demoValue, phone, feet, doors };
