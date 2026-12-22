/*
 * populate_new_interruptions.js
 * --------------------------------------------------------------------------
 * Fills the redesigned "33KV DAILY INTERRUPTION" and "11KV DAILY INTERRUPTION"
 * tables on the "Offtake and interruption" sheet of the new
 * KE_Network_Dashboard_Updated workbook layout.
 *
 * Table design (both tables identical, 33kV rows 5..68, 11kV rows 74..182):
 *   A REGION | B Affected feeder | C count due to TCN | D count due to KE
 *   E downtime due to TCN | F downtime due to KE | G undistributed energy MWh
 *   ...one row per affected feeder, grouped in KADUNA / SOKOTO / KEBBI /
 *   ZAMFARA blocks, each block closed by an AVERAGE AFFECTED FEEDER row, and
 *   the whole table closed by the AVERAGE AFFECTED FEEDERS KE row.
 *
 * Sources
 *   33kV : sources/interruptions.xlsx        (export of "33kV Interruption <Month> <Year>")
 *   11kV : sources/area_sheets/<AREA>.xlsx   (exports of the 25 area sheets;
 *                                             refresh with ./fetch_area_sheets.sh)
 *
 * Rules (identical to update_interruptions.js / populate_dashboard.js):
 *   - an event belongs to the day of its Date Out
 *   - events with no restoration date/time recorded are EXCLUDED (incomplete)
 *   - TCN vs KE comes from the RESPONSIBLE column of the workbook's own
 *     "Interruption Type Code" tab, falling back to the code's TCN/KE suffix
 *   - duration = (Date In + Time In) - (Date Out + Time Out), rolling over a
 *     day when the recorded restoration stamp precedes the outage stamp
 *   - undistributed energy = SUM(load loss MW x duration hours) over the
 *     feeder's events, both causes together
 *
 * Because the workbook carries charts and pivot tables, only the worksheet XML
 * inside the .xlsx zip is edited (JSZip) - nothing else is re-serialised.
 *
 * Usage:
 *   node populate_new_interruptions.js [day] [MONTH] [YEAR] [options]
 *     --in  <file>   workbook to fill   (default output/KE_Network_Dashboard_Updated.xlsx)
 *     --out <file>   workbook to write  (default <in> with the date in the name)
 *     --keep-hhmm    leave the downtime columns on the template's hh:mm format
 *                    (default: switch them to [h]:mm so sums past 24 h show in full)
 *     --sum-overlaps add overlapping entries for the same feeder and cause
 *                    instead of taking the union of their outage windows
 *     --truncate     publish what fits instead of stopping when a day needs
 *                    more feeder rows than the table holds
 *     --design <f>   workbook to take the table's styles and labels from
 *                    (default template/KE_Network_Dashboard_Updated_TEMPLATE.xlsx)
 *   e.g. node populate_new_interruptions.js 10 SEPTEMBER 2026
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const ROOT = __dirname;
const SRC_33 = path.join(ROOT, 'sources', 'interruptions.xlsx');
const AREA_DIR = path.join(ROOT, 'sources', 'area_sheets');
const DEFAULT_IN = path.join(ROOT, 'output', 'KE_Network_Dashboard_Updated.xlsx');
const DESIGN = path.join(ROOT, 'template', 'KE_Network_Dashboard_Updated_TEMPLATE.xlsx');
const SHEET_OFF = 'xl/worksheets/sheet4.xml';   // Offtake and interruption

const MONTHS = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY',
  'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];

const RC = require('./regions_config');
// ZARIA (carved out of Kaduna) only has rows for report dates from RC.ZARIA_FROM.
const REGIONS = ['KADUNA', 'ZARIA', 'SOKOTO', 'KEBBI', 'ZAMFARA'];

// Area office -> region. The area office is the reliable field: the Region
// column in the raw sheets is free-typed and can carry mistakes.
const AREA_REGION = {
  BARNAWA: 'KADUNA', DOKA: 'KADUNA', 'GONIN GORA': 'KADUNA', JAJI: 'KADUNA',
  KAFANCHAN: 'KADUNA', KAWO: 'KADUNA', MAKERA: 'KADUNA', MANDO: 'KADUNA',
  'MILLENNIUM CITY': 'KADUNA', 'NEW MILLENIUM': 'KADUNA', 'MILLENIUM CITY': 'KADUNA',
  RIGASA: 'KADUNA', 'SABON GARI': 'KADUNA', SAMARU: 'KADUNA', SAMINAKA: 'KADUNA',
  'TUDUN WADA': 'KADUNA', 'ZARIA CITY': 'KADUNA',
  'KEBBI CENTRAL': 'KEBBI', 'KEBBI EAST': 'KEBBI', 'KEBBI NORTH': 'KEBBI', 'KEBBI SOUTH': 'KEBBI',
  'SOKOTO CENTRAL': 'SOKOTO', 'SOKOTO EAST': 'SOKOTO', 'SOKOTO NORTH': 'SOKOTO', 'SOKOTO SOUTH': 'SOKOTO',
  'ZAMFARA CENTRAL': 'ZAMFARA', 'ZAMFARA NORTH': 'ZAMFARA', 'ZAMFARA WEST': 'ZAMFARA',
};
const REGION_ALIAS = { GUSAU: 'ZAMFARA' };

// Transmission station -> region, used to place a 33kV feeder from the
// workbook's own offtake table (rows 189+). The feeder is the only field that
// is never mistyped, so it takes precedence over Area Office and Region.
const STATION_REGION = [
  [/TOWN 1|TOWN 2|MANDO|ZARIA|JOS|KAFANCHAN|TEGINA/, 'KADUNA'],
  [/TALATA MAFARA|ZAMFARA/, 'ZAMFARA'],
  [/BIRNIN KEBBI|YAURI/, 'KEBBI'],
  [/SOKOTO/, 'SOKOTO'],
];

// feeder name -> region, read from the offtake table of the workbook being filled
async function readFeederRegions(file) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const ws = wb.getWorksheet('Offtake and interruption');
  const map = {};
  if (!ws) return map;
  let region = null;
  for (let r = 190; r <= ws.rowCount; r++) {
    const station = norm(cVal(ws.getCell(r, 1)));
    const feeder = norm(cVal(ws.getCell(r, 2)));
    if (station) {
      const hit = STATION_REGION.find(([re]) => re.test(station));
      region = hit ? hit[1] : null;
    }
    if (feeder && region && !/^TOTAL/.test(feeder)) map[feeder] = region;
  }
  return map;
}

// Table geometry in the Updated workbook. `span` is every row the table may
// use for feeder rows + the four region-average rows; `keAvg` is the fixed
// closing row. Block sizes inside the span are recomputed from the data, so a
// heavy Kaduna day borrows rows from the quieter regions instead of truncating.
const TABLES = {
  '33KV': {
    spanStart: 5, spanEnd: 67, keAvg: 68,
    blocks: [
      { region: 'KADUNA', first: 5, last: 19, avg: 20 },
      { region: 'ZARIA', first: 5, last: 19, avg: 20, relabel: 'KADUNA' },   // styled like Kaduna
      { region: 'SOKOTO', first: 21, last: 37, avg: 38 },
      { region: 'KEBBI', first: 39, last: 51, avg: 52 },
      { region: 'ZAMFARA', first: 53, last: 66, avg: 67 },
    ],
    cols: ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'],
    mergeAvg: false,      // the 33kV region-average labels sit in column A alone
  },
  '11KV': {
    // The ceiling runs to 188, six rows past the design's own total row: rows
    // 183-188 are the blank spacer above the offtake table, and unused rows are
    // hidden anyway, so borrowing them costs nothing on a normal day and keeps
    // a heavy day from truncating.
    spanStart: 74, spanEnd: 187, keAvg: 188,
    blocks: [
      { region: 'KADUNA', first: 74, last: 120, avg: 121 },
      { region: 'ZARIA', first: 74, last: 120, avg: 121, relabel: 'KADUNA' },
      { region: 'SOKOTO', first: 122, last: 146, avg: 147 },
      { region: 'KEBBI', first: 148, last: 159, avg: 160 },
      { region: 'ZAMFARA', first: 161, last: 180, avg: 181 },
    ],
    cols: ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'],
    mergeAvg: true,       // the 11kV region-average labels span A:B
  },
};

// ---------------------------------------------------------------- helpers --
const ZERO_DAY = Date.UTC(1899, 11, 30);
const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
const xmlEsc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const round = (n, d) => Math.round(n * 10 ** d) / 10 ** d;

const cVal = (cell) => {
  const v = cell.value;
  if (v instanceof Date) return v;
  if (v && typeof v === 'object') {
    if ('result' in v) return v.result;
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    if ('text' in v) return v.text;
    return null;
  }
  return v;
};
const missingDT = v => v == null || v === '' ||
  (v instanceof Date && v.getTime() === ZERO_DAY) || (typeof v === 'number' && v === 0);
const serial = v => v instanceof Date ? (v.getTime() - ZERO_DAY) / 86400000 : (+v || 0);
const isoOf = v => v instanceof Date ? v.toISOString().slice(0, 10) : null;

// --------------------------------------------------------- source reading --
// CODE -> RESPONSIBLE ("TCN" / "KE") from a workbook's own code tab.
function readCodeMap(wb, into) {
  const ws = wb.getWorksheet('Interruption Type Code');
  if (!ws) return into;
  for (let r = 1; r <= ws.rowCount; r++) {
    const code = norm(cVal(ws.getCell(r, 1)));
    const resp = norm(cVal(ws.getCell(r, 4)));
    if (!code || code === 'CODE') continue;
    if (resp === 'TCN' || resp === 'KE') into[code] = resp;
  }
  return into;
}
// Codes typed outside the lookup table still resolve: anything carrying TCN,
// a /T suffix, or a system-wide event (S/C, F/C) is TCN, everything else KE.
function inducedBy(code, map) {
  const c = norm(code);
  if (map[c]) return map[c];
  if (/\bTCN\b|\/T$/.test(c) || c === 'S/C' || c === 'F/C') return 'TCN';
  return 'KE';
}

function readRecords(ws, codeMap, tag, opts = {}) {
  const out = [], skipped = { incomplete: 0, noDate: 0, invalid: 0 }, invalid = [];
  for (let r = 2; r <= ws.rowCount; r++) {
    const feeder = cVal(ws.getCell(r, 4)), code = cVal(ws.getCell(r, 5));
    if (!feeder || !code) continue;
    const dOut = cVal(ws.getCell(r, 7)), tOut = cVal(ws.getCell(r, 8));
    const dIn = cVal(ws.getCell(r, 9)), tIn = cVal(ws.getCell(r, 10));
    if (!(dOut instanceof Date)) { skipped.noDate++; continue; }
    if (missingDT(dIn) || missingDT(tIn) || tOut == null) { skipped.incomplete++; continue; }
    // A time-of-day cell must be a fraction of a day. When a full date gets
    // typed into Time Out/Time In instead of a clock time, its serial is a day
    // count (~46,000) and the outage comes out tens of thousands of days long,
    // which then swamps the region's downtime and undistributed energy. Treat
    // that stamp as unusable rather than carrying the number through.
    const loadRaw = cVal(ws.getCell(r, 6));
    if (serial(tOut) >= 1 || serial(tIn) >= 1) {
      skipped.invalid++;
      invalid.push({ where: opts.label || tag, row: r, feeder: String(feeder).trim(),
        iso: isoOf(dOut), hrs: null,
        why: `a date was typed into ${serial(tOut) >= 1 ? 'Time Out' : 'Time In'} instead of a clock time` });
      continue;
    }
    const pOut = serial(dOut) + serial(tOut);
    const pIn = serial(dIn) + serial(tIn);
    const dur = (pOut > pIn ? 1 + pIn : pIn) - pOut;     // day fraction
    if (dur < 0) {                                       // restoration typed days before the outage
      skipped.invalid++;
      invalid.push({ where: opts.label || tag, row: r, feeder: String(feeder).trim(),
        iso: isoOf(dOut), hrs: dur * 24,
        why: 'restoration stamped before the outage' });
      continue;
    }
    // Sustained outages legitimately run for days or weeks, so duration alone is
    // not suspicious - but a restoration still more than a year out is a mistyped
    // year, not an outage (e.g. 20226 typed for 2026).
    if (dur > 366) {
      skipped.invalid++;
      invalid.push({ where: opts.label || tag, row: r, feeder: String(feeder).trim(),
        iso: isoOf(dOut), hrs: dur * 24,
        why: `restoration stamped ${Math.round(dur / 365)} year(s) later - check the year in Date In` });
      continue;
    }
    const area = norm(cVal(ws.getCell(r, 3)));
    const typed = REGION_ALIAS[norm(cVal(ws.getCell(r, 2)))] || norm(cVal(ws.getCell(r, 2)));
    const name = norm(feeder);
    // fixed region (11kV: the area sheet the row lives in) wins, then the
    // feeder's own station, then the typed Area Office, then the typed Region
    // From 9 Dec 2026 the Zaria TS 33kV feeders and the Sabon Gari / Zaria City /
    // Samaru area offices belong to ZARIA (regions_config.js).
    const region = RC.zariaRegionOf(isoOf(dOut), name, opts.zariaArea) ||
      opts.region ||
      (opts.feederRegion && opts.feederRegion[name]) ||
      AREA_REGION[area] ||
      (REGIONS.includes(typed) ? typed : null);
    out.push({
      src: tag,
      iso: isoOf(dOut),
      region,
      area,
      feeder: String(feeder).trim(),
      code: String(code).trim(),
      cause: inducedBy(code, codeMap),
      load: loadRaw instanceof Date ? 0 : (Number(loadRaw) || 0),
      dur,
      hrs: dur * 24,
      start: pOut,
      end: pOut + dur,
      dOut: serial(dOut), tOut: serial(tOut), dIn: serial(dIn), tIn: serial(tIn),
      pOut, pIn,
      reason: cVal(ws.getCell(r, 15)), resolution: cVal(ws.getCell(r, 16)),
      weather: cVal(ws.getCell(r, 17)),
    });
  }
  return { out, skipped, invalid };
}

async function load33(codeMap, feederRegion) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(SRC_33);
  readCodeMap(wb, codeMap);
  const ws = wb.getWorksheet('data');
  if (!ws) throw new Error(`no "data" sheet in ${SRC_33}`);
  return readRecords(ws, codeMap, '33KV', { feederRegion, label: path.basename(SRC_33) });
}

async function load11(codeMap) {
  if (!fs.existsSync(AREA_DIR)) throw new Error(`missing ${AREA_DIR} - run ./fetch_area_sheets.sh`);
  const files = fs.readdirSync(AREA_DIR).filter(f => f.endsWith('.xlsx')).sort();
  const all = [], invalid = [], skipped = { incomplete: 0, noDate: 0, invalid: 0 };
  for (const f of files) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(path.join(AREA_DIR, f));
    readCodeMap(wb, codeMap);
    const ws = wb.getWorksheet('data');
    if (!ws) { console.warn(`  ! ${f}: no "data" tab, skipped`); continue; }
    const area = path.basename(f, '.xlsx').replace(/_/g, ' ');
    const region = AREA_REGION[area];
    if (!region) console.warn(`  ! ${f}: area "${area}" is not mapped to a region`);
    const { out, skipped: s, invalid: bad } = readRecords(ws, codeMap, '11KV', { region, label: area, zariaArea: area });
    all.push(...out);
    invalid.push(...bad);
    skipped.incomplete += s.incomplete; skipped.noDate += s.noDate; skipped.invalid += s.invalid;
  }
  return { out: all, skipped, invalid, files: files.length };
}

// ------------------------------------------------------------ aggregation --
// A feeder is either energised or not, so overlapping entries for the same
// feeder and the same cause are NOT additive: the operators' logs routinely
// carry duplicate or overlapping shift entries (e.g. one feeder logged twice
// for the same load-shedding window), and adding them produces daily downtime
// past 24 h and impossible undistributed energy.
//
// Downtime is therefore the union of the outage intervals, and undistributed
// energy integrates the highest load loss recorded across each segment of that
// union. --sum-overlaps restores the plain additive behaviour.
function unionOf(intervals) {
  if (!intervals.length) return { dur: 0, mwh: 0 };
  const bounds = [...new Set(intervals.flatMap(i => [i.s, i.e]))].sort((a, b) => a - b);
  let dur = 0, mwh = 0;
  for (let i = 0; i < bounds.length - 1; i++) {
    const a = bounds[i], b = bounds[i + 1];
    const active = intervals.filter(x => x.s <= a && x.e >= b);
    if (!active.length) continue;
    dur += b - a;
    mwh += Math.max(...active.map(x => x.load)) * (b - a) * 24;
  }
  return { dur, mwh };
}

// region -> feeder -> {tcnC,tcnD,keC,keD,mwh,overlap}
function aggregate(recs, sumOverlaps) {
  const byRegion = new Map(REGIONS.map(r => [r, new Map()]));
  const orphans = [];
  for (const x of recs) {
    if (!byRegion.has(x.region)) { orphans.push(x); continue; }
    const fmap = byRegion.get(x.region);
    const key = norm(x.feeder);
    if (!fmap.has(key)) fmap.set(key, { name: x.feeder, tcnC: 0, keC: 0, TCN: [], KE: [] });
    const a = fmap.get(key);
    if (x.cause === 'TCN') a.tcnC++; else a.keC++;
    a[x.cause].push({ s: x.start, e: x.end, load: x.load });
  }
  let overlapped = 0;
  for (const fmap of byRegion.values()) {
    for (const a of fmap.values()) {
      const tcn = unionOf(a.TCN), ke = unionOf(a.KE);
      const rawD = [...a.TCN, ...a.KE].reduce((t, i) => t + (i.e - i.s), 0);
      const rawE = [...a.TCN, ...a.KE].reduce((t, i) => t + i.load * (i.e - i.s) * 24, 0);
      a.overlap = round((rawD - (tcn.dur + ke.dur)) * 24, 2);
      if (a.overlap > 1 / 60) overlapped++;
      if (sumOverlaps) {
        a.tcnD = a.TCN.reduce((t, i) => t + (i.e - i.s), 0);
        a.keD = a.KE.reduce((t, i) => t + (i.e - i.s), 0);
        a.mwh = rawE;
      } else {
        a.tcnD = tcn.dur; a.keD = ke.dur; a.mwh = tcn.mwh + ke.mwh;
      }
    }
  }
  return { byRegion, orphans, overlapped };
}



// worksheet part for a sheet name, resolved through the workbook rels
async function sheetPart(zip, name) {
  const wb = await zip.file('xl/workbook.xml').async('string');
  const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const byId = {};
  for (const m of rels.matchAll(/<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)) {
    byId[m[1]] = 'xl/' + m[2].replace(/^\/?xl\//, '').replace(/^\.\//, '');
  }
  const m = wb.match(new RegExp(`<sheet[^>]*name="${name}"[^>]*r:id="([^"]+)"`));
  return m ? byId[m[1]] : null;
}

// ---- 11kV long-duration table on the "Long Duration" sheet ----------------
// The sheet already carries the 33kV forced outages over 3 hours (written by
// populate_dashboard.js). The 11kV equivalent goes underneath it, separated by
// five blank rows, using the sheet's own header and row styles.
//
// Same filter as the 33kV table: Forced outages longer than 3 hours. Load
// shedding and planned work on KE's side (L/S, P/O, O/S and 11kV's SBT
// "service based tariff" shedding) are not forced outages and are left out;
// TCN-induced events are kept, as they are in the 33kV table.
const LD_GAP = 5;
const isForced = (rec) => !(rec.cause === 'KE' && /^(L\/S|P\/O|O\/S|SBT)/i.test(rec.code));

// the text of a cell, whether it is inline or a shared string
function cellText(cell, sst) {
  if (!cell) return '';
  if (cell.t === 's') {
    const i = +((cell.inner.match(/<v>(\d+)<\/v>/) || [])[1]);
    return sst && sst[i] !== undefined ? sst[i] : '';
  }
  const m = cell.inner.match(/<t[^>]*>([\s\S]*?)<\/t>/);
  return m ? m[1] : '';
}

function writeLongDuration11(xml, designXml, recs, sst) {
  const design = parseRows(designXml);
  const target = parseRows(xml);
  const hdr = design.get(1);
  const mid = design.get(2) || hdr;
  const cols = [...hdr.cells.keys()];

  // where the 33kV table ends: the last row above any previously written 11kV
  // block, so re-running never stacks one table on top of another
  const headerC = cellText(hdr.cells.get('C'), sst).trim().toUpperCase();
  let last33 = 1;
  for (const r of [...target.keys()].sort((a, b) => a - b)) {
    if (r < 2) continue;
    const c = cellText(target.get(r).cells.get('C'), sst).trim().toUpperCase();
    // a repeated header row or an 11kV feeder marks a block this script wrote
    // on an earlier run: everything from there down is ours to rewrite
    if (c.startsWith('11KV') || (c && c === headerC)) break;
    if (c) last33 = r;
  }
  const lastDesign = [...design.keys()].filter(r => r >= 2).sort((a, b) => b - a)[0];
  const lastS = design.get(lastDesign) || mid;

  const rows = [];
  for (let r = last33 + 1; r <= Math.max(...target.keys()); r++) rows.push({ r, xml: `<row r="${r}"/>` });

  const hdrRow = last33 + 1 + LD_GAP;
  rows.push({
    r: hdrRow,
    xml: design.get(1) && designXml.match(new RegExp('<row r="1"(?:[^>]*?)(?:/>|>[\\s\\S]*?</row>)'))[0]
      .replace(/<row r="1"/, `<row r="${hdrRow}"`)
      .replace(/<c r="([A-Z]+)1"/g, (m, col) => `<c r="${col}${hdrRow}"`),
  });

  const sorted = recs.slice().sort((a, b) => a.pOut - b.pOut);
  sorted.forEach((x, i) => {
    const r = hdrRow + 1 + i;
    const st = i === sorted.length - 1 ? lastS : mid;
    const val = {
      A: x.region, B: x.area, C: x.feeder, D: x.code, E: 'Forced', F: x.cause, G: x.load,
      H: x.dOut, I: x.tOut, J: x.dIn, K: x.tIn, L: x.pOut, M: x.pIn, N: x.dur, O: x.hrs,
      P: x.reason, Q: x.resolution, R: x.weather,
    };
    const cells = cols.map(col => {
      const sId = (st.cells.get(col) || {}).s || '0';
      const v = val[col];
      if (v == null || v === '') return `<c r="${col}${r}" s="${sId}"/>`;
      if (typeof v === 'number') return `<c r="${col}${r}" s="${sId}" t="n"><v>${v}</v></c>`;
      return `<c r="${col}${r}" s="${sId}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    }).join('');
    rows.push({ r, xml: `<row r="${r}"${(st.attrs || '')}>${cells}</row>` });
  });

  let out = xml;
  for (const { r, xml: rowXml } of rows) {
    const re = new RegExp(`<row r="${r}"(?:[^>]*?)(?:/>|>[\\s\\S]*?</row>)`);
    if (re.test(out)) out = out.replace(re, rowXml);
    else out = out.replace('</sheetData>', rowXml + '</sheetData>');
  }
  const lastRow = hdrRow + sorted.length;
  out = out.replace(/<dimension ref="A1:([A-Z]+)\d+"/, `<dimension ref="A1:$1${lastRow}"`);
  return { xml: out, count: sorted.length, headerRow: hdrRow, last33 };
}

// ------------------------------------------------------------ xml editing --
// Minimal worksheet-XML row model: keeps each row's opening tag and its cells
// so new rows can be emitted with the template's own styles.
function parseRows(xml) {
  const rows = new Map();
  const re = /<row r="(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
  let m;
  while ((m = re.exec(xml))) {
    const cells = new Map();
    if (m[3]) {
      const cre = /<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      let c;
      while ((c = cre.exec(m[3]))) {
        const attrs = c[2];
        const s = (attrs.match(/ s="(\d+)"/) || [])[1] || '0';
        const t = (attrs.match(/ t="([^"]+)"/) || [])[1] || null;
        cells.set(c[1], { s, t, inner: c[3] || '' });
      }
    }
    rows.set(+m[1], { attrs: m[2], cells });
  }
  return rows;
}

function replaceRow(xml, r, rowXml) {
  const re = new RegExp(`<row r="${r}"(?:[^>]*?)(?:/>|>[\\s\\S]*?</row>)`);
  if (!re.test(xml)) throw new Error(`row ${r} not found in worksheet XML`);
  return xml.replace(re, rowXml);
}

const cellXml = (col, r, s, value) => {
  if (value == null || value === '') return `<c r="${col}${r}" s="${s}"/>`;
  if (typeof value === 'number') return `<c r="${col}${r}" s="${s}" t="n"><v>${value}</v></c>`;
  if (value.f !== undefined) {
    const t = typeof value.v === 'number' ? ' t="n"' : '';
    return `<c r="${col}${r}" s="${s}"${t}><f aca="false">${xmlEsc(value.f)}</f><v>${value.v}</v></c>`;
  }
  if (value.sharedString !== undefined) return `<c r="${col}${r}" s="${s}" t="s"><v>${value.sharedString}</v></c>`;
  return `<c r="${col}${r}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(value)}</t></is></c>`;
};

function buildRow(r, attrs, cols, styles, values) {
  const cells = cols.map(col => cellXml(col, r, styles[col] != null ? styles[col] : '0', values[col]))
    .join('');
  return `<row r="${r}"${attrs}>${cells}</row>`;
}

// style id of a column in a template row (falls back to the row's first style)
const stylesOf = (row, cols) => {
  const o = {};
  for (const col of cols) o[col] = row && row.cells.has(col) ? row.cells.get(col).s : '0';
  return o;
};
const rowAttrs = r => (r ? r.attrs : ' customFormat="false" ht="14.25" hidden="false" customHeight="false" outlineLevel="0" collapsed="false"');
// The design's own label for a block's average row, resolved to TEXT and written
// back as an inline string: a shared-string INDEX is only valid against the
// workbook it came from, and LibreOffice re-indexes the table on every save.
const labelOf = (row, sst) => {
  if (!row) return null;
  const a = row.cells.get('A');
  if (!a) return null;
  if (a.t === 's') {
    const i = +((a.inner.match(/<v>(\d+)<\/v>/) || [])[1]);
    return sst && sst[i] !== undefined ? sst[i] : null;
  }
  if (a.t === 'inlineStr') return (a.inner.match(/<t[^>]*>([\s\S]*?)<\/t>/) || [])[1] || null;
  return null;
};

// shared strings of a workbook, for resolving the design's labels
function readSst(xml) {
  const out = [];
  for (const m of xml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
    out.push([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join('')
      .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'));
  }
  return out;
}

// ---- number format: hh:mm wraps at 24 h, so a feeder that was out for 35 h
// reads as 11:00. Clone the downtime styles onto [h]:mm (numFmtId 178) unless
// --keep-hhmm was passed.
function makeElapsedStyles(stylesXml, ids) {
  const head = stylesXml.indexOf('<cellXfs');
  const open = stylesXml.indexOf('>', head) + 1;
  const close = stylesXml.indexOf('</cellXfs>');
  const body = stylesXml.slice(open, close);
  const xfs = body.match(/<xf [^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) || [];
  const map = {};
  const added = [];
  for (const id of ids) {
    const src = xfs[+id];
    if (!src) continue;
    let clone = src.replace(/numFmtId="\d+"/, 'numFmtId="178"');
    if (!/applyNumberFormat=/.test(clone)) {
      clone = clone.replace(/^<xf /, '<xf applyNumberFormat="true" ');
    } else {
      clone = clone.replace(/applyNumberFormat="[^"]*"/, 'applyNumberFormat="true"');
    }
    map[id] = String(xfs.length + added.length);
    added.push(clone);
  }
  if (!added.length) return { xml: stylesXml, map };
  const out = stylesXml.slice(0, close) + added.join('') + stylesXml.slice(close);
  return {
    xml: out.replace(/<cellXfs count="\d+"/, `<cellXfs count="${xfs.length + added.length}"`),
    map,
  };
}

// ------------------------------------------------------------------ build --
function buildTable(key, tpl, rows, byRegion, elapsedMap, truncate, sst) {
  const cols = tpl.cols;
  // capacity check first: the table holds the feeder rows, one average row per
  // region and the closing KE average row, which sits directly under the last
  // block - any rows left over are hidden so the total never floats away from
  // the table.
  const capacity = tpl.keAvg - tpl.spanStart + 1;
  const need = tpl.blocks.reduce((t, b) => t + Math.max(1, byRegion.get(b.region).size), 0)
    + tpl.blocks.length + 1;
  const dropped = [];
  if (need > capacity && !truncate) {
    throw new Error(`${key} DAILY INTERRUPTION needs ${need} rows but the table holds ${capacity}. ` +
      `Insert ${need - capacity} rows above row ${tpl.keAvg} on the Offtake sheet (and re-run), ` +
      `or pass --truncate to publish the rows that fit.`);
  }
  let spare = capacity - need;              // negative only when --truncate
  const lines = [];                 // {r, xml}
  const merges = [];                // A:B merges for the region-average rows
  const ranges = [];                // {first,last} per region, for the KE row
  const warn = [];
  const EL = s => (elapsedMap && elapsedMap[s]) || s;

  let r = tpl.spanStart;
  for (const blk of tpl.blocks) {
    const tFirst = rows.get(blk.first);
    const tMid = rows.get(blk.first + 1) || tFirst;
    const tLast = rows.get(blk.last);
    const tAvg = rows.get(blk.avg);
    const sFirst = stylesOf(tFirst, cols), sMid = stylesOf(tMid, cols),
      sLast = stylesOf(tLast, cols), sAvg = stylesOf(tAvg, cols);
    for (const st of [sFirst, sMid, sLast]) { st.E = EL(st.E); st.F = EL(st.F); }
    sAvg.E = EL(sAvg.E); sAvg.F = EL(sAvg.F);

    const fmap = byRegion.get(blk.region);
    const feeders = [...fmap.values()].sort((a, b) => a.name.localeCompare(b.name));
    if (spare < 0 && feeders.length > 1) {   // --truncate: shed rows from the biggest blocks first
      const shed = Math.min(-spare, feeders.length - 1);
      dropped.push(...feeders.slice(feeders.length - shed).map(f => `${blk.region}/${f.name}`));
      feeders.length = feeders.length - shed;
      spare += shed;
    }
    const n = Math.max(1, feeders.length);
    const first = r, last = r + n - 1, avg = last + 1;

    const tot = { tcnC: 0, tcnD: 0, keC: 0, keD: 0, mwh: 0 };
    for (let i = 0; i < n; i++) {
      const a = feeders[i];
      const st = n === 1 ? sLast : i === 0 ? sFirst : i === n - 1 ? sLast : sMid;
      const attrs = rowAttrs(i === 0 ? tFirst : i === n - 1 ? tLast : tMid);
      const v = {};
      if (a) {
        // The energy cell is published rounded to 2dp and the block total is a
        // SUM over those cells, so accumulate what the cell actually says.
        // Totalling the unrounded figures instead left the cached subtotal up to
        // a penny away from its own column, and Excel changed the number the
        // moment it recalculated.
        const gMwh = round(a.mwh, 2);
        tot.tcnC += a.tcnC; tot.tcnD += a.tcnD; tot.keC += a.keC; tot.keD += a.keD; tot.mwh += gMwh;
        v.A = blk.region; v.B = a.name;
        v.C = a.tcnC || null; v.D = a.keC || null;
        v.E = a.tcnC ? round(a.tcnD, 10) : null;
        v.F = a.keC ? round(a.keD, 10) : null;
        v.G = gMwh;
      }
      lines.push({ r: first + i, xml: buildRow(first + i, attrs, cols, st, v) });
    }

    const cnt = feeders.length;                       // COUNTA(B) of the block
    const avgV = {
      A: (blk.relabel
        ? (labelOf(tAvg, sst) || '').replace(new RegExp(blk.relabel, 'gi'), blk.region)
        : labelOf(tAvg, sst)) || `AVERAGE AFFECTED FEEDER ${blk.region}`,
      B: null,
      C: { f: `IFERROR(ROUND(SUM(C${first}:C${last})/COUNTA(B${first}:B${last}),1),0)`, v: cnt ? round(tot.tcnC / cnt, 1) : 0 },
      D: { f: `IFERROR(ROUND(SUM(D${first}:D${last})/COUNTA(B${first}:B${last}),1),0)`, v: cnt ? round(tot.keC / cnt, 1) : 0 },
      E: { f: `IFERROR(SUM(E${first}:E${last})/COUNTA(B${first}:B${last}),0)`, v: cnt ? round(tot.tcnD / cnt, 10) : 0 },
      F: { f: `IFERROR(SUM(F${first}:F${last})/COUNTA(B${first}:B${last}),0)`, v: cnt ? round(tot.keD / cnt, 10) : 0 },
      G: { f: `SUM(G${first}:G${last})`, v: round(tot.mwh, 2) },
    };
    lines.push({ r: avg, xml: buildRow(avg, rowAttrs(tAvg), cols, sAvg, avgV) });
    if (tpl.mergeAvg) merges.push(`A${avg}:B${avg}`);
    ranges.push({ region: blk.region, first, last, avg, count: cnt, tot });
    r = avg + 1;
  }

  // closing "AVERAGE AFFECTED FEEDERS KE" row - same shape as the template's,
  // but placed right under the last region block, with the ranges refreshed
  // (and the template's COUNT(...) typo in the E/F denominators corrected).
  const tKe = rows.get(tpl.keAvg);
  const sKe = stylesOf(tKe, cols);
  // When a table's ceiling was raised into the sheet's spare rows, the row now
  // sitting at `keAvg` is a blank spacer rather than the design's own total row,
  // and its formats are whatever those spare rows happened to carry - which put
  // the interruption COUNT average under an hh:mm format (0.4 displayed as
  // "09:36") and the energy total under an accounting format. A spacer has no
  // label, so in that case take the formats from the region-average row, which
  // has the same columns and the same meaning for each of them.
  if (!labelOf(tKe, sst)) {
    const sRegionAvg = stylesOf(rows.get(tpl.blocks[0].avg), cols);
    for (const col of cols) sKe[col] = sRegionAvg[col];
  }
  sKe.E = EL(sKe.E); sKe.F = EL(sKe.F);
  const S = col => ranges.map(x => `SUM(${col}${x.first}:${col}${x.last})`).join('+');
  const CA = ranges.map(x => `COUNTA(B${x.first}:B${x.last})`).join('+');
  const tot = ranges.reduce((a, x) => ({
    tcnC: a.tcnC + x.tot.tcnC, keC: a.keC + x.tot.keC,
    tcnD: a.tcnD + x.tot.tcnD, keD: a.keD + x.tot.keD, mwh: a.mwh + x.tot.mwh,
  }), { tcnC: 0, keC: 0, tcnD: 0, keD: 0, mwh: 0 });
  const nAll = ranges.reduce((a, x) => a + x.count, 0);
  const keV = {
    A: labelOf(tKe, sst) || 'AVERAGE AFFECTED FEEDERS KE',
    B: null,
    C: { f: `IFERROR(ROUND((${S('C')})/(${CA}),1),0)`, v: nAll ? round(tot.tcnC / nAll, 1) : 0 },
    D: { f: `IFERROR(ROUND((${S('D')})/(${CA}),1),0)`, v: nAll ? round(tot.keC / nAll, 1) : 0 },
    E: { f: `IFERROR((${S('E')})/(${CA}),0)`, v: nAll ? round(tot.tcnD / nAll, 10) : 0 },
    F: { f: `IFERROR((${S('F')})/(${CA}),0)`, v: nAll ? round(tot.keD / nAll, 10) : 0 },
    G: { f: ranges.map(x => `G${x.avg}`).join('+'), v: round(tot.mwh, 2) },
  };
  const keRow = r;
  lines.push({ r: keRow, xml: buildRow(keRow, rowAttrs(tKe), cols, sKe, keV) });
  merges.push(`A${keRow}:B${keRow}`);

  // spare rows are hidden, not just blanked: an empty bordered run between the
  // last block and the total is what made the total look detached.
  for (let b = keRow + 1; b <= tpl.keAvg; b++) {
    lines.push({ r: b, xml: `<row r="${b}" customFormat="false" ht="15" hidden="true" customHeight="false" outlineLevel="0" collapsed="false"/>` });
  }
  if (keRow < tpl.keAvg) warn.push(`${key}: total row at ${keRow}; spare rows ${keRow + 1}-${tpl.keAvg} hidden`);

  if (dropped.length) warn.push(`${key}: ${dropped.length} feeder row(s) dropped for want of space: ${dropped.join(', ')}`);
  return { lines, merges, ranges, tot, nAll, warn };
}

// rewrite the A:B merges that belong to the interruption tables, keep the rest
function rewriteMerges(xml, keep, add) {
  const m = xml.match(/<mergeCells count="\d+">([\s\S]*?)<\/mergeCells>/);
  if (!m) return xml;
  const refs = (m[1].match(/<mergeCell ref="[^"]+"\/>/g) || [])
    .map(s => s.match(/ref="([^"]+)"/)[1]);
  const kept = refs.filter(ref => {
    const row = +ref.match(/^[A-Z]+(\d+)/)[1];
    return !(row >= keep.from && row <= keep.to && /^A\d+:B\d+$/.test(ref));
  });
  const all = [...new Set([...kept, ...add])];
  return xml.replace(m[0],
    `<mergeCells count="${all.length}">${all.map(r => `<mergeCell ref="${r}"/>`).join('')}</mergeCells>`);
}

// ------------------------------------------------------------------- main --
(async () => {
  const argv = process.argv.slice(2);
  const flag = (name) => {
    const i = argv.indexOf(name);
    if (i < 0) return null;
    const v = argv[i + 1];
    argv.splice(i, 2);
    return v;
  };
  const inFile = flag('--in') || DEFAULT_IN;
  const designFile = flag('--design') || DESIGN;
  let outFile = flag('--out');
  const keepHHMM = argv.includes('--keep-hhmm');
  const sumOverlaps = argv.includes('--sum-overlaps');
  const truncate = argv.includes('--truncate');
  const rest = argv.filter(a => !a.startsWith('--'));

  let day, month, year;
  if (rest.length >= 3) {
    day = parseInt(rest[0], 10); month = rest[1].toUpperCase(); year = parseInt(rest[2], 10);
  } else {
    const d = new Date(); d.setDate(d.getDate() - 1);
    day = d.getDate(); month = MONTHS[d.getMonth()]; year = d.getFullYear();
  }
  const mi = MONTHS.indexOf(month);
  if (mi < 0) throw new Error(`unknown month "${month}"`);
  const iso = `${year}-${String(mi + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  const dateSerial = (Date.UTC(year, mi, day) - ZERO_DAY) / 86400000;
  if (!outFile) {
    outFile = path.join(path.dirname(inFile),
      `${path.basename(inFile, '.xlsx')}_${String(day).padStart(2, '0')} ${month} ${year}.xlsx`);
  }

  console.log('='.repeat(72));
  console.log(`KE DAILY INTERRUPTION TABLES - ${day} ${month} ${year}`);
  console.log('='.repeat(72));

  const codeMap = {};
  const feederRegion = await readFeederRegions(inFile);
  const r33 = await load33(codeMap, feederRegion);
  const r11 = await load11(codeMap);
  console.log(`\nSources`);
  console.log(`  33kV  ${path.relative(ROOT, SRC_33)}: ${r33.out.length} usable events ` +
    `(${r33.skipped.incomplete} not yet restored, ${r33.skipped.invalid} with an invalid restoration stamp)`);
  console.log(`  11kV  ${r11.files} area sheets: ${r11.out.length} usable events ` +
    `(${r11.skipped.incomplete} not yet restored, ${r11.skipped.invalid} with an invalid restoration stamp)`);
  const badToday = [...r33.invalid, ...r11.invalid].filter(x => x.iso === iso);
  if (badToday.length) {
    console.log(`\n  Rows dropped for ${iso} - unusable out/restoration stamp (fix at source):`);
    badToday.forEach(x => console.log(`    ${x.where} row ${x.row}: ${x.feeder} - ` +
      `${x.why || 'restoration stamped before the outage'}` +
      `${x.hrs == null ? '' : ` (${x.hrs.toFixed(1)} h)`}`));
  }

  const day33 = r33.out.filter(x => x.iso === iso);
  const day11 = r11.out.filter(x => x.iso === iso);
  const a33 = aggregate(day33, sumOverlaps);
  const a11 = aggregate(day11, sumOverlaps);
  for (const [tag, a] of [['33kV', a33], ['11kV', a11]]) {
    if (a.orphans.length) {
      const bad = [...new Set(a.orphans.map(x => `${x.area || '(blank area)'}`))];
      console.warn(`  ! ${tag}: ${a.orphans.length} events dropped - area office not mapped to a region: ${bad.join(', ')}`);
    }
  }

  const zip = await JSZip.loadAsync(fs.readFileSync(inFile));
  let xml = await zip.file(SHEET_OFF).async('string');

  // Row templates - styles, labels, block geometry - come from the DESIGN, never
  // from the workbook being filled: running this twice over the same file would
  // otherwise pick up the previous run's data rows as its templates.
  const designZip = designFile === inFile ? zip : await JSZip.loadAsync(fs.readFileSync(designFile));
  const rows = parseRows(await designZip.file(SHEET_OFF).async('string'));
  const sst = readSst(await designZip.file('xl/sharedStrings.xml').async('string'));
  const targetRows = parseRows(xml);

  // downtime columns -> [h]:mm
  let elapsedMap = null;
  if (!keepHHMM) {
    const ids = new Set();
    for (const tpl of Object.values(TABLES)) {
      for (const blk of tpl.blocks) {
        for (const r of [blk.first, blk.first + 1, blk.last, blk.avg]) {
          const row = rows.get(r);
          if (!row) continue;
          for (const col of ['E', 'F']) if (row.cells.has(col)) ids.add(row.cells.get(col).s);
        }
      }
      const ke = rows.get(tpl.keAvg);
      if (ke) for (const col of ['E', 'F']) if (ke.cells.has(col)) ids.add(ke.cells.get(col).s);
    }
    const stylesXml = await zip.file('xl/styles.xml').async('string');
    const res = makeElapsedStyles(stylesXml, [...ids]);
    elapsedMap = res.map;
    zip.file('xl/styles.xml', res.xml);
  }

  const built = {};
  const addMerges = [];
  // ZARIA has its own block only from RC.ZARIA_FROM; earlier days keep it inside KADUNA.
  const tables = Object.fromEntries(Object.entries(TABLES).map(([k, t]) =>
    [k, { ...t, blocks: t.blocks.filter(b => b.region !== 'ZARIA' || RC.zariaActive(iso)) }]));
  for (const [key, tpl] of Object.entries(tables)) {
    const b = buildTable(key, tpl, rows, (key === '33KV' ? a33 : a11).byRegion, elapsedMap, truncate, sst);
    built[key] = b;
    for (const { r, xml: rowXml } of b.lines) xml = replaceRow(xml, r, rowXml);
    addMerges.push(...b.merges);
  }
  xml = rewriteMerges(xml, { from: TABLES['33KV'].spanStart, to: TABLES['11KV'].keAvg }, addMerges);

  // TOTAL KAEDC / Estimated Energy: the design carries =SUM(anchorarray(H190)),
  // a spill reference only Excel 365 understands - everything else shows #NAME?.
  // The plain range sums the same cells.
  {
    let tot = 0;
    for (let r = 190; r <= 256; r++) {
      const c = targetRows.get(r) && targetRows.get(r).cells.get('H');
      const v = c && (c.inner.match(/<v>([^<]*)<\/v>/) || [])[1];
      if (v && !isNaN(+v)) tot += +v;
    }
    const h = targetRows.get(257) && targetRows.get(257).cells.get('H');
    if (h && /anchorarray/i.test(h.inner)) {
      xml = xml.replace(/<c r="H257"(?:[^>]*?)(?:\/>|>[\s\S]*?<\/c>)/,
        `<c r="H257" s="${h.s}" t="n"><f aca="false">SUM(H190:H256)</f><v>${round(tot, 2)}</v></c>`);
      console.log(`\n  H257 =SUM(anchorarray(H190)) -> =SUM(H190:H256) (${round(tot, 2)} MWh) - the spill ref read as #NAME?`);
    }
  }

  // report date in G1
  const g1 = targetRows.get(1) && targetRows.get(1).cells.get('G');
  xml = xml.replace(/<c r="G1"(?:[^>]*?)(?:\/>|>[\s\S]*?<\/c>)/,
    `<c r="G1" s="${g1 ? g1.s : '0'}" t="n"><v>${dateSerial}</v></c>`);

  zip.file(SHEET_OFF, xml);

  // ---- 11kV long-duration table under the 33kV one on "Long Duration" ----
  let ldInfo = null;
  {
    const part = await sheetPart(zip, 'Long Duration');
    const designPart = await sheetPart(designZip, 'Long Duration');
    if (part && designPart) {
      const long11 = day11.filter(x => isForced(x) && x.hrs > 3);
      const targetSst = readSst(await zip.file('xl/sharedStrings.xml').async('string'));
      const res = writeLongDuration11(
        await zip.file(part).async('string'),
        await designZip.file(designPart).async('string'),
        long11, targetSst);
      zip.file(part, res.xml);
      ldInfo = res;
    } else {
      console.warn('  ! "Long Duration" sheet not found - 11kV table skipped');
    }
  }

  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  fs.writeFileSync(outFile, buf);

  // ------------------------------------------------------------- report --
  for (const [key, b] of Object.entries(built)) {
    console.log(`\n${key} DAILY INTERRUPTION  (rows ${TABLES[key].spanStart}-${TABLES[key].keAvg})`);
    console.log('  region    feeders  rows        TCN  KE   downtime TCN/KE (h)   undistributed MWh');
    for (const x of b.ranges) {
      console.log(`  ${x.region.padEnd(9)} ${String(x.count).padStart(6)}  ` +
        `${String(x.first).padStart(3)}-${String(x.last).padEnd(3)} avg@${String(x.avg).padEnd(4)} ` +
        `${String(x.tot.tcnC).padStart(3)} ${String(x.tot.keC).padStart(3)}   ` +
        `${(x.tot.tcnD * 24).toFixed(2).padStart(8)} / ${(x.tot.keD * 24).toFixed(2).padStart(8)}   ` +
        `${round(x.tot.mwh, 2).toFixed(2).padStart(10)}`);
    }
    console.log(`  ${'TOTAL'.padEnd(9)} ${String(b.nAll).padStart(6)}                  ` +
      `${String(b.tot.tcnC).padStart(3)} ${String(b.tot.keC).padStart(3)}   ` +
      `${(b.tot.tcnD * 24).toFixed(2).padStart(8)} / ${(b.tot.keD * 24).toFixed(2).padStart(8)}   ` +
      `${round(b.tot.mwh, 2).toFixed(2).padStart(10)}`);
    const agg = key === '33KV' ? a33 : a11;
    if (agg.overlapped) {
      console.log(`  - ${agg.overlapped} feeder(s) had overlapping entries for the same cause; ` +
        (sumOverlaps ? 'added as logged (--sum-overlaps)' : 'counted once in the downtime/energy union'));
    }
    b.warn.forEach(w => console.log(`  - ${w}`));
  }
  if (ldInfo) {
    console.log(`\nLong Duration: 33kV table ends at row ${ldInfo.last33}; ` +
      `11kV table header at row ${ldInfo.headerRow} (${LD_GAP} blank rows between), ` +
      `${ldInfo.count} forced 11kV outage(s) over 3 h`);
  }
  console.log(`\nWrote ${path.relative(ROOT, outFile)}`);
})().catch(err => { console.error('\nERROR:', err.message); process.exit(1); });
