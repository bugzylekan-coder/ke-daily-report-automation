/*
 * build_updated_report.js
 * --------------------------------------------------------------------------
 * Re-issues a day's dashboard in the NEW "KE_Network_Dashboard_Updated" layout.
 *
 * The daily pipeline (populate_dashboard.js) stays the single source of truth:
 * it owns the month-to-date ledger, the readings, Load Monitoring, Supply
 * Compliance and the HTML/email deliverables, and it writes the old-layout
 * workbook. This script takes that finished workbook and transplants its
 * VALUES into the Updated design, cell by cell, keeping the design's own
 * styles, formulas and the two redesigned interruption tables.
 *
 *   node populate_dashboard.js  14 SEPTEMBER 2026     (old layout, ledger)
 *   node build_updated_report.js 14 SEPTEMBER 2026    (this file)
 *   node populate_new_interruptions.js 14 SEPTEMBER 2026 --in <out> --out <out>
 *   ./recalc_workbook.sh <out>                        (fill every formula cache)
 *
 * Transplant rules
 *   - a target cell that holds a formula keeps the formula and gets the
 *     source's cached result, so the figures read correctly before Excel
 *     recalculates
 *   - a target cell that is blank in the source is CLEARED, so nothing from the
 *     day the design was cut survives
 *   - rows 1..182 of "Offtake and interruption" are left alone: they are the new
 *     33KV/11KV DAILY INTERRUPTION tables, filled by populate_new_interruptions.js
 *   - "Long Duration" is regenerated (its row count changes daily) using the
 *     design's own row styles
 *   - LibreOffice dropped fullCalcOnLoad and the pivot caches' refreshOnLoad
 *     when the design was saved; both are restored here
 *
 * Usage: node build_updated_report.js [day] [MONTH] [YEAR] [--src f] [--design f] [--out f]
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const ROOT = __dirname;
const OUT_DIR = path.join(ROOT, 'output');
const DESIGN = path.join(ROOT, 'template', 'KE_Network_Dashboard_Updated_TEMPLATE.xlsx');
const MONTHS = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY',
  'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
const TITLE = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];
// days in the report's month - the repair step needs it for the BandHos column
const monthLength = (month, year) =>
  new Date(Number(year), MONTHS.indexOf(String(month).toUpperCase()) + 1, 0).getDate();

const ZERO_DAY = Date.UTC(1899, 11, 30);
const xmlEsc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const round = (n, d = 10) => Math.round(n * 10 ** d) / 10 ** d;

// sheet name -> worksheet part, resolved from the workbook rels
async function sheetParts(zip) {
  const wb = await zip.file('xl/workbook.xml').async('string');
  const rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  const byId = {};
  for (const m of rels.matchAll(/<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g)) {
    byId[m[1]] = 'xl/' + m[2].replace(/^\/?xl\//, '').replace(/^\.\//, '');
  }
  const out = {};
  for (const m of wb.matchAll(/<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g)) out[m[1]] = byId[m[2]];
  return out;
}

const srcVal = (cell) => {
  const v = cell.value;
  if (v == null) return null;
  if (v instanceof Date) return (v.getTime() - ZERO_DAY) / 86400000;
  if (typeof v === 'object') {
    if ('result' in v) {
      const r = v.result;
      if (r == null) return null;
      if (r instanceof Date) return (r.getTime() - ZERO_DAY) / 86400000;
      if (typeof r === 'object') return r.error || null;      // #DIV/0! etc -> leave blank
      return r;
    }
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    if ('text' in v) return v.text;                            // hyperlink
    if ('error' in v) return null;
    return null;
  }
  if (typeof v === 'string' && v.trim() === '') return null;
  return v;
};

// Cells whose formula is re-ranged per report day by populate_dashboard.js and
// must therefore be carried over from the source workbook, not kept from the
// design. O3/O4 are the month-to-date cumulative windows on Load Monitoring.
// B3/B4/F3/F4 are the KADUNA and ZARIA live cells: before Zaria became a region
// (regions_config.js ZARIA_FROM) Kaduna still includes Zaria TS and the ZARIA
// cells carry plain zeros, so the design's five-region formulas must not be kept.
const DATE_SCOPED = { 'Load Monitoring': ['O3', 'O4', 'B3', 'B4', 'F3', 'F4'] };

function sourceFormulas(ws, refs) {
  const out = {};
  for (const ref of refs || []) {
    const v = ws.getCell(ref).value;
    if (v && typeof v === 'object' && typeof v.formula === 'string') out[ref] = v.formula;
    else out[ref] = null;       // the source states a plain value here: the design's formula must go
  }
  return out;
}

// every cell of a source sheet as ref -> value.
// `literalRefs` records which of those the source states outright rather than
// computing; transplant() uses it to decide whether the design's formula or the
// source's plain value is the authority for a cell.
function harvest(ws) {
  const map = new Map();
  const literalRefs = new Set();
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    row.eachCell({ includeEmpty: false }, (cell, c) => {
      const v = srcVal(cell);
      if (v === null) return;
      map.set(cell.address, v);
      const raw = cell.value;
      const isFormula = raw && typeof raw === 'object' &&
        (typeof raw.formula === 'string' || typeof raw.sharedFormula === 'string');
      if (!isFormula) literalRefs.add(cell.address);
    });
  });
  map.literalRefs = literalRefs;
  return map;
}

// Rewrite one worksheet's cells from the harvested values, preserving styles,
// formulas and everything structural. `skipRow(r)` protects regions this script
// must not touch.
function transplant(xml, values, sst, mapRow, srcFormulas) {
  let written = 0, cleared = 0;
  const out = xml.replace(/<c r="([A-Z]+)(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g,
    (whole, col, rowNum, attrs, inner) => {
      const r = +rowNum;
      const srcRow = mapRow ? mapRow(r) : r;
      if (srcRow === null) return whole;          // region this script must not touch
      const ref = col + rowNum;
      const srcRef = col + srcRow;
      const s = (attrs.match(/ s="(\d+)"/) || [])[1];
      const sAttr = s ? ` s="${s}"` : '';
      const t = (attrs.match(/ t="([^"]+)"/) || [])[1] || null;
      const f = inner ? (inner.match(/<f\b[^>]*>[\s\S]*?<\/f>|<f\b[^>]*\/>/) || [])[0] : null;
      const v = values.has(srcRef) ? values.get(srcRef) : null;

      // A few cells are date-scoped by populate_dashboard.js - their range grows
      // with the report day (e.g. N3 = SUM(B11:E<10+day>)). The design was cut
      // from a single day, so keeping the target's formula would freeze that
      // day's window: take the source's formula for these.
      const override = srcFormulas && srcFormulas[ref];
      if (srcFormulas && ref in srcFormulas && override === null) {
        written++;
        return typeof v === 'number' ? `<c r="${ref}"${sAttr} t="n"><v>${v}</v></c>` : `<c r="${ref}"${sAttr}/>`;
      }
      if (override) {
        written++;
        const cached = typeof v === 'number' ? `<v>${v}</v>` : '';
        return `<c r="${ref}"${sAttr}${typeof v === 'number' ? ' t="n"' : ''}>` +
          `<f aca="false">${xmlEsc(override)}</f>${cached}</c>`;
      }
      if (f) {                                   // keep the formula, refresh its cache
        // ...unless the source states this text outright where the design
        // computes it. That happens where the upstream script has overruled the
        // sheet's own verdict - the "Tied - carried on another feeder" remark
        // replacing a Complied/Not Complied formula. Keeping the formula leaves
        // the remark as a cache that Excel discards on the next recalculation,
        // so the source's literal wins and the formula goes.
        const srcIsLiteral = values.literalRefs && values.literalRefs.has(srcRef);
        if (typeof v === 'string' && srcIsLiteral) {
          written++;
          return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
        }
        if (typeof v === 'number') { written++; return `<c r="${ref}"${sAttr} t="n">${f}<v>${v}</v></c>`; }
        if (typeof v === 'string') { written++; return `<c r="${ref}"${sAttr} t="str">${f}<v>${xmlEsc(v)}</v></c>`; }
        return `<c r="${ref}"${sAttr}>${f}</c>`;  // no cached value -> let Excel compute
      }
      if (v === null) {                          // blank in the source: clear, keep the style
        const had = inner && /<v>|<is>/.test(inner);
        if (had) cleared++;
        return `<c r="${ref}"${sAttr}/>`;
      }
      if (typeof v === 'number') { written++; return `<c r="${ref}"${sAttr} t="n"><v>${v}</v></c>`; }
      // text: leave a shared string that already says the same thing alone
      if (t === 's') {
        const idx = +((inner.match(/<v>(\d+)<\/v>/) || [])[1]);
        if (sst[idx] === String(v)) return whole;
      }
      written++;
      return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    });
  return { xml: out, written, cleared };
}

function readSst(xml) {
  const out = [];
  for (const m of xml.matchAll(/<si>([\s\S]*?)<\/si>/g)) {
    out.push([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join('')
      .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"'));
  }
  return out;
}

// The old and new layouts put the offtake table at different rows (the new
// interruption tables are taller), so its rows are matched on the
// "Transmission Interface" header rather than by row number.
function findRow(ws, label) {
  let hit = null;
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    if (hit) return;
    const v = row.getCell(1).value;
    const t = v && typeof v === 'object' ? (v.richText ? v.richText.map(x => x.text).join('') : v.text) : v;
    if (typeof t === 'string' && t.trim().toUpperCase() === label) hit = r;
  });
  return hit;
}

// ---- Long Duration: row count changes daily, so rebuild it from the source --
function rebuildLongDuration(xml, ws) {
  const rows = new Map();
  for (const m of xml.matchAll(/<row r="(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
    const cells = new Map();
    if (m[3]) {
      for (const c of m[3].matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g)) {
        cells.set(c[1], (c[2].match(/ s="(\d+)"/) || [])[1] || '0');
      }
    }
    rows.set(+m[1], { attrs: m[2], cells });
  }
  const present = [...rows.keys()].filter(r => r >= 2).sort((a, b) => a - b);
  const lastTpl = present[present.length - 1] || 2;
  const midS = rows.get(2) ? rows.get(2).cells : new Map();
  const lastS = rows.get(lastTpl) ? rows.get(lastTpl).cells : midS;
  const midA = rows.get(2) ? rows.get(2).attrs : '';
  const lastA = rows.get(lastTpl) ? rows.get(lastTpl).attrs : midA;
  const cols = [...new Set([...midS.keys(), ...lastS.keys()])].sort();

  const data = [];
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    if (r < 2) return;
    const vals = {};
    let any = false;
    for (const col of cols) {
      const v = srcVal(ws.getCell(col + r));
      vals[col] = v;
      if (v !== null) any = true;
    }
    if (any) data.push(vals);
  });

  const n = Math.max(data.length, 1);
  const lines = [];
  for (let i = 0; i < n; i++) {
    const r = 2 + i;
    const last = i === n - 1;
    const st = last ? lastS : midS;
    const attrs = last ? lastA : midA;
    const vals = data[i] || {};
    const cells = cols.map(col => {
      const s = st.get(col) || midS.get(col) || '0';
      const v = vals[col];
      if (v == null) return `<c r="${col}${r}" s="${s}"/>`;
      if (typeof v === 'number') return `<c r="${col}${r}" s="${s}" t="n"><v>${v}</v></c>`;
      return `<c r="${col}${r}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    }).join('');
    lines.push(`<row r="${r}"${attrs}>${cells}</row>`);
  }
  // replace rows 2..(whichever the design held), then append any extra rows
  let out = xml;
  const keep = Math.max(lastTpl, 1 + n);
  for (let r = 2; r <= keep; r++) {
    const line = lines[r - 2] || `<row r="${r}"/>`;
    const re = new RegExp(`<row r="${r}"(?:[^>]*?)(?:/>|>[\\s\\S]*?</row>)`);
    if (re.test(out)) out = out.replace(re, line);
    else out = out.replace('</sheetData>', line + '</sheetData>');
  }
  return { xml: out, count: data.length };
}


// ---- Energy Analysis: percentages and the two band summaries ---------------
// The % columns are written as Table3[[#This Row],...]/Table3[[#Totals],...].
// Excel resolves those structured references; LibreOffice does not, so the
// column comes out #DIV/0! and the two band pivots beside it stay blank. The
// numbers are recomputed here from the reading sheets and written as plain
// cached values, with the formulas rewritten to ordinary cell references that
// both applications evaluate the same way.
const EXCLUDE_33 = new Set(['33KV GWAGWADA', '33KV KACHIA LEG', '33KV TURUNKU/IGABI LEG', '33KV DANMANI LEG']);
const norm = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
const cellText = (cell) => {
  const v = cell.value;
  if (v == null) return '';
  if (typeof v === 'object') {
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    if ('result' in v) return typeof v.result === 'string' ? v.result : '';
    if ('text' in v) return v.text;
    return '';
  }
  return String(v);
};
const cellNum = (cell) => {
  const v = cell.value;
  if (typeof v === 'number') return v;
  if (v && typeof v === 'object' && typeof v.result === 'number') return v.result;
  return null;
};

// feeder -> energy (MWh) from a reading sheet; first match wins, as VLOOKUP does
function energyIndex(ws, feederCol, energyCol) {
  const m = new Map();
  if (!ws) return m;
  ws.eachRow({ includeEmpty: false }, (row) => {
    const name = norm(cellText(row.getCell(feederCol)));
    const v = cellNum(row.getCell(energyCol));
    if (name && v != null && !m.has(name)) m.set(name, v);
  });
  return m;
}

// header row -> {start, totals} for one of the sheet's two feeder tables
function tableBounds(ws, headerLabel) {
  let header = null;
  ws.eachRow({ includeEmpty: false }, (row, r) => {
    if (header === null && norm(cellText(row.getCell(1))) === headerLabel) header = r;
  });
  if (header === null) return null;
  for (let r = header + 1; r <= ws.rowCount; r++) {
    const d = ws.getCell(r, 4).value;
    if (d && typeof d === 'object' && typeof d.formula === 'string' && /SUBTOTAL/i.test(d.formula)) {
      return { start: header + 1, totals: r };
    }
  }
  return null;
}

function patchCells(xml, patches) {
  return xml.replace(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (whole, ref, attrs, inner) => {
    const p = patches.get(ref);
    if (!p) return whole;
    const s = (attrs.match(/ s="(\d+)"/) || [])[1];
    const sAttr = s ? ` s="${s}"` : '';
    const f = p.f !== undefined ? `<f aca="false">${xmlEsc(p.f)}</f>`
      : (inner ? (inner.match(/<f\b[^>]*>[\s\S]*?<\/f>|<f\b[^>]*\/>/) || [])[0] || '' : '');
    return `<c r="${ref}"${sAttr} t="n">${f}<v>${p.v}</v></c>`;
  });
}

function fixEnergyAnalysis(xml, ws, src) {
  const e33 = energyIndex(src.getWorksheet('33KV Reading'), 1, 26);   // col A -> col Z
  const e11 = energyIndex(src.getWorksheet('11KV Reading'), 2, 29);   // col B -> col AC
  const patches = new Map();
  const report = [];

  for (const [label, index, pctLabelCol, pctValCol] of
    [['33KV FEEDER', e33, 6, 7], ['11KV FEEDER', e11, 9, 10]]) {
    const b = tableBounds(ws, label);
    if (!b) { report.push(`${label}: table not found, left as is`); continue; }
    const bands = new Map();
    let total = 0;
    const rows = [];
    for (let r = b.start; r < b.totals; r++) {
      const feeder = norm(cellText(ws.getCell(r, 1)));
      if (!feeder) continue;
      const energy = EXCLUDE_33.has(feeder) ? 0 : (index.get(feeder) || 0);
      rows.push({ r, band: norm(cellText(ws.getCell(r, 2))), energy });
      total += energy;
    }
    for (const x of rows) {
      const pct = total ? x.energy / total : 0;
      const cleanF = label === '33KV FEEDER'
        ? `IF(OR(A${x.r}="33KV GWAGWADA",A${x.r}="33KV KACHIA LEG",A${x.r}="33KV TURUNKU/IGABI LEG",A${x.r}="33KV DANMANI LEG"),0,VLOOKUP(A${x.r},'33KV Reading'!$A$2:$Z$100,26,0))`
        : `VLOOKUP(A${x.r},'11KV Reading'!$B$2:$AD$250,28,0)`;
      patches.set('C' + x.r, { f: cleanF, v: round(x.energy) });
      patches.set('D' + x.r, { f: `IFERROR(C${x.r}/$C$${b.totals},0)`, v: round(pct) });
      bands.set(x.band, (bands.get(x.band) || 0) + pct);
    }
    patches.set('C' + b.totals, { v: round(total) });
    patches.set('D' + b.totals, { v: total ? 1 : 0 });

    // the band summary beside the table: labels already sit in the sheet
    let filled = 0;
    for (let r = 2; r <= 40; r++) {
      const lab = norm(cellText(ws.getCell(r, pctLabelCol)));
      if (!lab) break;
      const col = String.fromCharCode(64 + pctValCol);
      const v = /TOTAL/.test(lab) ? (total ? 1 : 0) : (bands.get(lab) || 0);
      patches.set(col + r, { v: round(v) });
      filled++;
    }
    report.push(`${label}: ${rows.length} feeders, ${round(total, 2)} MWh, ${filled} band row(s)`);
  }
  return { xml: patchCells(xml, patches), report };
}

// ---- titles carrying the report date --------------------------------------
function updateTitles(xml, day, mIdx, year) {
  const cur = TITLE[mIdx], prev = TITLE[(mIdx + 11) % 12];
  const prevYear = mIdx === 0 ? year - 1 : year;
  const any = TITLE.join('|');
  return xml
    .replace(new RegExp(`(Total Energy Delivered for )(${any}) \\d+ \\d{4}`, 'g'), `$1${cur} ${day} ${year}`)
    .replace(new RegExp(`(Cumulative as of )(${any}) \\d+ \\d{4}`, 'g'),
      (m, p, mon) => `${p}${mon === prev ? `${prev} ${day} ${prevYear}` : `${cur} ${day} ${year}`}`)
    .replace(new RegExp(`Comparison Between (${any}) \\d{4} and (${any}) \\d{4}`, 'g'),
      `Comparison Between ${prev} ${prevYear} and ${cur} ${year}`);
}

// ---- main -----------------------------------------------------------------
(async () => {
  const argv = process.argv.slice(2);
  const flag = (n) => { const i = argv.indexOf(n); if (i < 0) return null; const v = argv[i + 1]; argv.splice(i, 2); return v; };
  const srcOpt = flag('--src'), designOpt = flag('--design'), outOpt = flag('--out');
  const rest = argv.filter(a => !a.startsWith('--'));
  const d = new Date(Date.now() - 864e5);
  const day = rest[0] ? parseInt(rest[0], 10) : d.getDate();
  const month = (rest[1] || MONTHS[d.getMonth()]).toUpperCase();
  const year = rest[2] ? parseInt(rest[2], 10) : d.getFullYear();
  const mIdx = MONTHS.indexOf(month);
  if (mIdx < 0) throw new Error(`unknown month "${month}"`);
  const label = `${String(day).padStart(2, '0')} ${month} ${year}`;

  const srcFile = srcOpt || path.join(OUT_DIR, `KE_Network_Dashboard_${label}.xlsx`);
  const designFile = designOpt || DESIGN;
  const outFile = outOpt || path.join(OUT_DIR, `KE_Network_Dashboard_Updated_${label}.xlsx`);
  if (!fs.existsSync(srcFile)) throw new Error(
    `${path.relative(ROOT, srcFile)} not found - run "node populate_dashboard.js ${day} ${month} ${year}" first`);

  console.log('='.repeat(72));
  console.log(`KE NETWORK DASHBOARD (Updated layout) - ${label}`);
  console.log('='.repeat(72));
  console.log(`  source: ${path.relative(ROOT, srcFile)}`);
  console.log(`  design: ${path.relative(ROOT, designFile)}\n`);

  const src = new ExcelJS.Workbook();
  await src.xlsx.readFile(srcFile);
  const design = new ExcelJS.Workbook();
  await design.xlsx.readFile(designFile);
  const zip = await JSZip.loadAsync(fs.readFileSync(designFile));
  const parts = await sheetParts(zip);
  const sst = readSst(await zip.file('xl/sharedStrings.xml').async('string'));

  for (const [name, part] of Object.entries(parts)) {
    const ws = src.getWorksheet(name);
    if (!ws) { console.log(`  - ${name}: not in the source workbook, left as designed`); continue; }
    if (name === 'MYTO') { console.log(`  - ${name}: static MYTO allocation sheet, left as designed`); continue; }
    if (name === 'Long Duration') {
      const res = rebuildLongDuration(await zip.file(part).async('string'), ws);
      zip.file(part, res.xml);
      console.log(`  ${name}: ${res.count} row(s) rebuilt`);
      continue;
    }
    let mapRow = null, note = '';
    if (name === 'Offtake and interruption') {
      // everything above the offtake table belongs to the new interruption
      // tables (populate_new_interruptions.js fills those)
      const srcAnchor = findRow(ws, 'TRANSMISSION INTERFACE');
      const tgtAnchor = findRow(design.getWorksheet(name), 'TRANSMISSION INTERFACE');
      if (!srcAnchor || !tgtAnchor) throw new Error('could not locate the "Transmission Interface" row in both layouts');
      // The source must be the OLD layout. If a finished (Updated-layout)
      // workbook is handed in by mistake - it has happened, by someone saving
      // over the intermediate's name - the offtake rows would be shifted by the
      // difference and the interruption tables silently overwritten. Refuse.
      if (srcAnchor >= tgtAnchor) {
        throw new Error(
          `source "${path.basename(SRC)}" has its offtake table at row ${srcAnchor}, but the design ` +
          `has it at ${tgtAnchor}: this looks like an already-built Updated workbook, not the ` +
          `old-layout intermediate. Re-run populate_dashboard.js to regenerate the source.`);
      }
      const shift = tgtAnchor - srcAnchor;
      mapRow = r => (r < tgtAnchor ? null : r - shift);
      note = ` (offtake table ${tgtAnchor}+ <- source ${srcAnchor}+; rows 1-${tgtAnchor - 1} reserved for the interruption tables)`;
    }
    const harvested = harvest(ws);
    if (name === 'HOURLY LOAD') {
      for (let h = 1; h <= 24; h++) {
        const hh = String(h).padStart(2, '0');
        harvested.set(`A${h + 2}`, `${hh}:00`);
      }
    }
    const res = transplant(await zip.file(part).async('string'), harvested, sst, mapRow,
      sourceFormulas(ws, DATE_SCOPED[name]));
    zip.file(part, res.xml);
    console.log(`  ${name}: ${res.written} value(s) written, ${res.cleared} stale cell(s) cleared${note}`);
  }

  // Energy Analysis: recompute the % columns and the two band summaries
  {
    const part = parts['Energy Analysis'];
    const ws = design.getWorksheet('Energy Analysis');
    if (part && ws) {
      const res = fixEnergyAnalysis(await zip.file(part).async('string'), ws, src);
      zip.file(part, res.xml);
      res.report.forEach(line => console.log(`  Energy Analysis - ${line}`));
    }
  }

  // titles + recalculation flags (LibreOffice dropped both when the design was saved)
  zip.file('xl/sharedStrings.xml',
    updateTitles(await zip.file('xl/sharedStrings.xml').async('string'), day, mIdx, year));

  // Dashboard drawing date text box (e.g. "10-09-2026") -> report date in DD-MM-YYYY
  const dDash = 'xl/drawings/drawing1.xml';
  if (zip.file(dDash)) {
    let dxml = await zip.file(dDash).async('string');
    const dd = String(day).padStart(2, '0'), mm = String(mIdx + 1).padStart(2, '0');
    dxml = dxml.replace(/\d{2}-\d{2}-\d{4}/g, `${dd}-${mm}-${year}`);
    zip.file(dDash, dxml);
    console.log(`  Dashboard date updated to ${dd}-${mm}-${year} in ${dDash}`);
  }

  // Ensure Chart 5 category cache is formatted as hours 01:00..24:00
  if (zip.file('xl/charts/chart5.xml')) {
    let c5 = await zip.file('xl/charts/chart5.xml').async('string');
    let pts = '';
    for (let h = 1; h <= 24; h++) {
      const hh = String(h).padStart(2, '0');
      pts += `<c:pt idx="${h - 1}"><c:v>${hh}:00</c:v></c:pt>`;
    }
    c5 = c5.replace(/<c:strCache>[\s\S]*?<\/c:strCache>/, `<c:strCache><c:ptCount val="24"/>${pts}</c:strCache>`);
    zip.file('xl/charts/chart5.xml', c5);
  }

  let wbXml = await zip.file('xl/workbook.xml').async('string');
  wbXml = wbXml.replace(/ fullCalcOnLoad="[^"]*"/g, '')
    .replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
  zip.file('xl/workbook.xml', wbXml);
  let caches = 0;
  for (const f of Object.keys(zip.files).filter(f => /pivotCacheDefinition\d*\.xml$/.test(f))) {
    let x = await zip.file(f).async('string');
    if (!/refreshOnLoad="1"/.test(x)) {
      x = x.replace(/<pivotCacheDefinition\b/, '<pivotCacheDefinition refreshOnLoad="1"');
      zip.file(f, x); caches++;
    }
  }
  console.log(`\n  recalculation on open restored; ${caches} pivot cache(s) set to refresh on load`);

  fs.writeFileSync(outFile, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`\nWrote ${path.relative(ROOT, outFile)}`);
  const rel = path.relative(ROOT, outFile);
  console.log(`Next: node populate_new_interruptions.js ${day} ${month} ${year} --in "${rel}" --out "${rel}"`);
  console.log(`Then: ./recalc_workbook.sh "${rel}"   (fills every remaining formula cache)`);
  // The recalc does NOT refresh plain cross-sheet references such as the offtake
  // table's =MYTO!AA12 column, and the copy transplanted from the old layout
  // carries a 0 there, so the "Average MYTO Allocation" column and the TOTAL
  // KAEDC row print as zeros unless the repair runs afterwards - on THIS
  // workbook, where MYTO!AA is cached, not only on the old-layout one.
  console.log(`Last: node repair_report_workbook.js "${rel}" ${day} ${monthLength(month, year)}` +
              `   (fills the offtake MYTO column / TOTAL KAEDC - must run AFTER the recalc)`);
})().catch(e => { console.error('\nERROR:', e.message); process.exit(1); });
