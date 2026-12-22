/*
 * populate_dashboard.js
 * --------------------------------------------------------------------------
 * Fills the KE Network Dashboard's "33KV Reading" and "11KV Reading" sheets
 * with one day's hourly load, pulled from the two Google-Sheet sources
 * (exported to local .xlsx first).
 *
 * IMPORTANT: the dashboard contains charts + pivot tables (the "Dashboard"
 * tab is built from them). Re-saving the whole workbook through ExcelJS would
 * STRIP those charts. So this script edits ONLY the two reading sheets'
 * worksheet XML *inside the .xlsx zip* (via JSZip), leaving every chart,
 * pivot table, drawing and image byte-for-byte intact. ExcelJS is used only
 * to READ the source data + dashboard layout, never to write the dashboard.
 *
 * Usage:
 *   node populate_dashboard.js [day] [MONTH] [YEAR]      (defaults to yesterday)
 *   e.g. node populate_dashboard.js 9 JUNE 2026
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const { canon, isTiedRow, TIED_REMARK } = require('./compliance_rules');
const RC = require('./regions_config');

const ROOT = __dirname;
const SRC_33 = path.join(ROOT, 'sources', '33kV.xlsx');
const SRC_11 = path.join(ROOT, 'sources', '11kV.xlsx');
const SRC_INT = path.join(ROOT, 'sources', 'interruptions.xlsx');
const TEMPLATE = path.join(ROOT, 'template', 'KE_Network_Dashboard_TEMPLATE.xlsx');
const OUT_DIR = path.join(ROOT, 'output');

const MONTHS = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY',
                'AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];

// Worksheet XML files (resolved from workbook.xml rels):
//   Dashboard=sheet1, 33KV Reading=sheet2, 11KV Reading=sheet3,
//   Offtake and interruption=sheet4
const SHEET_33 = 'xl/worksheets/sheet2.xml';
const SHEET_11 = 'xl/worksheets/sheet3.xml';
const SHEET_OFF = 'xl/worksheets/sheet4.xml';
const SHEET_LD = 'xl/worksheets/sheet5.xml';   // Long Duration
const SHEET_LM = 'xl/worksheets/sheet6.xml';   // Load Monitoring (June-to-Date tables + live block)
const SHEET_SC = 'xl/worksheets/sheet7.xml';   // Supply Compliance
const SHEET_HL = 'xl/worksheets/sheet9.xml';   // HOURLY LOAD (rId9 from workbook.xml.rels)
const DRAWING_DASH = 'xl/drawings/drawing1.xml'; // Dashboard tab date text box

// Month-to-Date ledger --------------------------------------------------------
// Load Monitoring's live block computes the report day's regional split:
//   Actual  B3:E3 = sum of that region's '33KV Reading' injection subtotals (see REGION_BLOCKS)
//   Myto    B4:E4 = 'HOURLY LOAD'!$C$27 * that region's MYTO share (regions_config.js)
// HOURLY LOAD!B27 = SUM over 24h of '33KV Reading'!row84 (TOTAL KAEDC); C27 = row85 (ALLOCATION).
// The Actual (cols B,C,D,E) and Myto (cols H,I,J,K) tables hold a FROZEN snapshot of that split,
// one row per day (day 1 -> row 11 ... day 31 -> row 41). Because the snapshots are frozen and
// the source readings can still be revised upstream, the ledger ACCUMULATES in the template and
// only the report day's row is (re)written each run — older rows are preserved.
//
// NOTE: Actual was ALSO a flat percentage of the day total until 2026-08-03. That made every
// region show an identical variance vs MYTO (a pure artifact) and mis-stated the split. Totals
// were never affected because the four percentages sum to exactly 100%.
// MYTO split only, in Load Monitoring column order (KADUNA, ZAMFARA, SOKOTO, KEBBI, ZARIA).
// From 2026-12-09 Zaria is its own region; the % values live in regions_config.js.
const regionPc = iso => RC.REGIONS.map(r => RC.mytoPc(iso)[r] / 100);

// '33KV Reading' is organised as nine injection-group blocks, each closed by a subtotal row
// (=SUM of its feeder rows). BLOCKS maps subtotal row -> the leaf feeder rows it sums.
// Rows 8/15/19/29 are intentionally excluded by the workbook, so a naive "sum all feeders"
// overcounts B27 — only these rows must be summed.
const BLOCKS = {
  16: [3,4,5,6,7,9,10,11,12,13,14],
  31: [17,18,20,21,22,23,24,25,26,27,28,30],
  40: [32,33,34,35,36,37,38,39],
  48: [41,42,43,44,45,46,47],
  56: [49,50,51,52,53,54,55],
  61: [57,58,59,60],
  73: [62,63,64,65,66,67,68,69,70,71,72],
  78: [74,75,76,77],
  83: [79,80,81,82],
};
// Load Monitoring's live Actual block groups those subtotals into the five regions:
//   KADUNA ='33KV Reading'!Z16+Z31+Z83 | ZAMFARA =Z48+Z61 | SOKOTO =Z56 | KEBBI =Z73+Z78 | ZARIA =Z40
// (Zaria TS, Z40, was part of Kaduna before 2026-12-09; see foldZaria.)
const REGION_BLOCKS = { KADUNA:[16,31,83], ZAMFARA:[48,61], SOKOTO:[56], KEBBI:[73,78], ZARIA:[40] };
const REGIONS = RC.REGIONS;   // KADUNA, ZAMFARA, SOKOTO, KEBBI, ZARIA
// Before Zaria existed its energy belongs to Kaduna.
function foldZaria(regionEnergy, iso) {
  if (RC.zariaActive(iso)) return { ...regionEnergy };
  return { ...regionEnergy, KADUNA: regionEnergy.KADUNA + regionEnergy.ZARIA, ZARIA: 0 };
}
const ROW_REGION = {};                              // leaf feeder row -> region
for (const [reg, blocks] of Object.entries(REGION_BLOCKS))
  for (const b of blocks) for (const r of BLOCKS[b]) ROW_REGION[r] = reg;
const KAEDC_ROWS = new Set(Object.keys(ROW_REGION).map(Number));

// ---- helpers -------------------------------------------------------------
const norm = (v) => String(v == null ? '' : v).replace(/\s+/g, ' ').replace(/-+$/, '').trim().toUpperCase();
const REGION_MAP = { GUSAU: 'ZAMFARA' };
const normRegion = (r) => REGION_MAP[r] || r;

function cellVal(cell) {
  const v = cell.value;
  if (v && typeof v === 'object') {
    if ('result' in v) return v.result;
    if ('text' in v) return v.text;
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    return null;
  }
  return v;
}

// number stays number, status code stays text, blank -> null (skip).
// An Excel error in the source is NOT a status code: copying "#REF!" through
// puts what looks like a broken formula into a published workbook (it did, from
// the 33kV sheet's Day26!C79). Treat it as no reading at all.
const SRC_ERROR = /^#(REF!|VALUE!|NAME\?|DIV\/0!|N\/A|NULL!|NUM!|GETTING_DATA)$/i;
function outVal(v) {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return v;
  const s = String(v).trim();
  if (s === '') return null;
  if (SRC_ERROR.test(s)) return null;
  if (/^[-+]?[\d,]*\.?\d+$/.test(s)) { const n = Number(s.replace(',', '.')); if (Number.isFinite(n)) return n; }
  return s;
}

function colLetter(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; } return s; }
const xmlEsc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

async function loadWb(file) {
  const wb = new ExcelJS.Workbook();
  const buf = fs.readFileSync(file);
  await wb.xlsx.load(buf);
  return wb;
}

// ---- source extraction ---------------------------------------------------
// 33kV Day tab: col2=FEEDER, cols3..26=hours(24); side: col39=ACTUAL CONSUMPTION (rows3..26)
function extract33(ws) {
  const feeders = new Map();
  const tied = new Set();   // feeders whose hourly cells carry a TIED TO marker
  for (let r = 3; r <= ws.rowCount; r++) {
    const f = cellVal(ws.getCell(r, 2));
    if (!f) continue;
    const fn = norm(f);
    if (fn === '' || fn.startsWith('TOTAL =')) continue;   // skip per-station subtotal rows only
    const hours = [];
    for (let c = 3; c <= 26; c++) hours.push(cellVal(ws.getCell(r, c)));
    feeders.set(fn, hours);
    if (isTiedRow(hours)) tied.add(canon(fn));
  }
  const consumption = [];
  for (let r = 3; r <= 26; r++) consumption.push(cellVal(ws.getCell(r, 39)));
  return { feeders, consumption, tied };
}

// 11kV Day tab: col2=AREA, col3=FEEDER(11KV...), cols5..28=hours(24)
const ALIAS_11 = {
  '11KV NTA': '11KV NTA SOK',
  'STARTIMES': '11KV STARTIMES SOK',
  '11KV STARTIMES': '11KV STARTIMES SOK',
  'L': '11KV MAKARFI ROAD',
};

function extract11(ws) {
  const feeders = new Map();
  const tied = new Set();
  for (let r = 2; r <= ws.rowCount; r++) {
    const f = cellVal(ws.getCell(r, 3));
    if (!f) continue;
    let fn = norm(f);
    if (ALIAS_11[fn]) fn = ALIAS_11[fn];
    if (!fn.startsWith('11KV')) continue;
    const area = norm(cellVal(ws.getCell(r, 2)));
    const hours = [];
    for (let c = 5; c <= 28; c++) hours.push(cellVal(ws.getCell(r, c)));
    feeders.set(area + '|' + fn, hours);
    feeders.set(fn, hours);
    if (isTiedRow(hours)) tied.add(canon(fn));
  }
  return { feeders, tied };
}

// Dashboard labels that map to differently-named source rows.
const ALIAS_33 = {
  'ALLOCATION': 'LOAD ALLOCATED',
  'TOTAL GENERATION': 'TOTAL GENERATION',
  '33KV NASCO/YELWA': '33KV YAWURI',     // same feeder, different name in source
};

// ---- build edit lists (ref -> value) by reading template layout ----------
function edits33(dashWs, data) {
  const edits = [];
  const report = { matched: [], unmatched: [] };
  const feederHoursMap = new Map();
  let total33 = 0, alloc = 0;                       // = HOURLY LOAD!B27 / C27 for this day
  const regionEnergy = { KADUNA: 0, ZAMFARA: 0, SOKOTO: 0, KEBBI: 0, ZARIA: 0 };
  const hourlyKAEDC = new Array(24).fill(0);        // per-hour KAEDC total -> row 84 B..Y + HL col B
  const hourlyAlloc = new Array(24).fill(0);        // per-hour allocation  -> row 85 B..Y + HL col C

  for (let r = 3; r <= dashWs.rowCount; r++) {
    const f = cellVal(dashWs.getCell(r, 1));
    if (!f) continue;
    const fn = norm(f);
    if (fn === 'TOTAL KAEDC') continue;            // formula row
    const key = ALIAS_33[fn] ? norm(ALIAS_33[fn]) : fn;
    const hours = data.feeders.get(key);
    if (!hours) { report.unmatched.push(f); continue; }
    let rowSum = 0;
    const isKAEDC = KAEDC_ROWS.has(r);
    const isAlloc = fn === 'ALLOCATION';
    const numVals = [];
    for (let i = 0; i < 24; i++) {
      const v = outVal(hours[i]);
      edits.push({ ref: colLetter(2 + i) + r, value: v });  // B..Y
      if (typeof v === 'number') {
        rowSum += v;
        numVals.push(v);
        if (isAlloc) hourlyAlloc[i] += v;
        else if (isKAEDC) hourlyKAEDC[i] += v;
      }
    }
    if (isAlloc) alloc += rowSum;
    else if (isKAEDC) { total33 += rowSum; regionEnergy[ROW_REGION[r]] += rowSum; }
    // Write cached values for formula summary cols so extract.js reads correct data
    // without needing Excel to recalculate first (formula cells have stale <v> after JSZip write)
    const validCount = numVals.filter(v => v > 0).length;
    if (numVals.length) {
      edits.push({ ref: 'Z'  + r, value: rowSum });
      edits.push({ ref: 'AA' + r, value: rowSum / numVals.length });
      edits.push({ ref: 'AB' + r, value: Math.max(...numVals) });
      edits.push({ ref: 'AC' + r, value: Math.min(...numVals) });
      edits.push({ ref: 'AD' + r, value: validCount });
    }
    feederHoursMap.set(canon(fn), validCount);
    report.matched.push(f);
  }
  // Write row 84 (TOTAL KAEDC per hour) and row 85 (ALLOCATION per hour) as cached values
  for (let i = 0; i < 24; i++) {
    edits.push({ ref: colLetter(2 + i) + '84', value: hourlyKAEDC[i] });
    edits.push({ ref: colLetter(2 + i) + '85', value: hourlyAlloc[i] });
  }
  edits.push({ ref: 'Z84', value: total33 });
  edits.push({ ref: 'Z85', value: alloc });

  for (let i = 0; i < 24; i++) edits.push({ ref: 'AG' + (3 + i), value: outVal(data.consumption[i]) });
  return { edits, report, total33, alloc, hourlyKAEDC, hourlyAlloc, regionEnergy, feederHoursMap };
}

// Cell update helper: sets/replaces formula and cached <v> value while preserving style attribute
function setCell(xml, ref, formula, value) {
  const re = new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`);
  const m = xml.match(re);
  if (!m) {
    console.warn('  ! cell not found:', ref);
    return xml;
  }
  let attrs = m[1].replace(/\s*t="[^"]*"/g, '');
  const fTag = formula ? `<f>${xmlEsc(formula)}</f>` : '';
  const vTag = (value !== null && value !== undefined) ? `<v>${value}</v>` : '';
  const cell = `<c r="${ref}"${attrs}>${fTag}${vTag}</c>`;
  return xml.replace(re, () => cell);
}

function getCellValue(xml, ref) {
  const re = new RegExp(`<c r="${ref}"[^>]*?(/>|>([\\s\\S]*?)</c>)`);
  const m = xml.match(re);
  if (!m || !m[2]) return null;
  const vm = m[2].match(/<v>([\s\S]*?)<\/v>/);
  if (!vm) return null;
  const num = parseFloat(vm[1]);
  return isNaN(num) ? null : num;
}

// Dashboard tab date text box (e.g. "09-06-2026") -> report date in DD-MM-YYYY.
function updateDashboardDate(xml, day, mIdx, year) {
  const dd = String(day).padStart(2, '0'), mm = String(mIdx + 1).padStart(2, '0');
  return xml.replace(/\d{2}-\d{2}-\d{4}/, `${dd}-${mm}-${year}`);
}

// True if the Month-to-Date row for `day` already holds a value (Actual KADUNA cell).
function ledgerRowFilled(xml, day) {
  const ref = 'B' + (10 + day);
  const m = xml.match(new RegExp(`<c r="${ref}"[^>]*?(/>|>([\\s\\S]*?)</c>)`));
  return !!(m && m[2] && /<v>/.test(m[2]));
}

// Comprehensive Load Monitoring updater: sets daily ledger, live block, cumulative comparison,
// and bottom summary table with canonical formulas AND exact cached values (<v>).
function updateLoadMonitoringSheet(xml, day, total33, alloc, regionEnergyRaw, forceLedger, iso) {
  const row = 10 + day;                             // day 1 -> row 11 ... day 31 -> row 41
  const preserved = ledgerRowFilled(xml, day) && !forceLedger;
  const zaria = RC.zariaActive(iso);
  const PC = regionPc(iso);                         // fractions, column order of REGIONS
  const regionEnergy = foldZaria(regionEnergyRaw, iso);

  // Column groups, region order KADUNA, ZAMFARA, SOKOTO, KEBBI, ZARIA
  // (regions_config.js LM: spacer columns G and V separate the tables)
  const { ACT, MYT, PACT, PMYT } = RC.LM;

  // 1. Write the daily ledger row if not preserved or if forced. Before Zaria existed its
  //    columns stay blank (Zaria is inside Kaduna for those days).
  if (!preserved) {
    for (let i = 0; i < 5; i++) {
      if (i === 4 && !zaria) {
        xml = setCell(xml, ACT[i] + row, null, null);
        xml = setCell(xml, MYT[i] + row, null, null);
        continue;
      }
      xml = setCell(xml, ACT[i] + row, null, regionEnergy[REGIONS[i]]);
      xml = setCell(xml, MYT[i] + row, null, alloc * PC[i]);
    }
  }

  // 2. Read all ledger rows 11 to 41 from xml to compute cumulative & monthly totals
  let cumActual = 0, cumMYTO = 0, cumPrevActual = 0, cumPrevMYTO = 0;
  const colSums = {};
  for (const c of [...ACT, ...MYT, ...PACT, ...PMYT]) colSums[c] = 0;
  for (let d = 1; d <= 31; d++) {
    const r = 10 + d;
    const val = c => getCellValue(xml, c + r) || 0;
    for (const c of Object.keys(colSums)) colSums[c] += val(c);
    if (d <= day) {
      cumActual += ACT.reduce((t, c) => t + val(c), 0);
      cumMYTO += MYT.reduce((t, c) => t + val(c), 0);
      cumPrevActual += PACT.reduce((t, c) => t + val(c), 0);
      cumPrevMYTO += PMYT.reduce((t, c) => t + val(c), 0);
    }
  }

  // 3. Live Header Block (Row 2): Total Energy Delivered for <Date>
  xml = setCell(xml, 'O2', 'G3', total33);
  xml = setCell(xml, 'P2', 'O2/1000', total33 / 1000);

  // 4. Live Actual Row 3 (F = ZARIA, G = Total, H = GWh)
  xml = setCell(xml, 'B3', zaria
    ? "'33KV Reading'!Z16+'33KV Reading'!Z31+'33KV Reading'!Z83"
    : "'33KV Reading'!Z16+'33KV Reading'!Z31+'33KV Reading'!Z40+'33KV Reading'!Z83", regionEnergy.KADUNA);
  xml = setCell(xml, 'C3', "'33KV Reading'!Z48+'33KV Reading'!Z61", regionEnergy.ZAMFARA);
  xml = setCell(xml, 'D3', "'33KV Reading'!Z56", regionEnergy.SOKOTO);
  xml = setCell(xml, 'E3', "'33KV Reading'!Z73+'33KV Reading'!Z78", regionEnergy.KEBBI);
  xml = setCell(xml, 'F3', zaria ? "'33KV Reading'!Z40" : null, regionEnergy.ZARIA);
  xml = setCell(xml, 'G3', 'SUM(B3:F3)', total33);
  xml = setCell(xml, 'H3', 'G3/1000', total33 / 1000);

  // 5. Live MYTO Row 4
  const pcTxt = p => String(+(p * 100).toFixed(4));
  for (let i = 0; i < 5; i++) {
    if (i === 4 && !zaria) { xml = setCell(xml, 'F4', null, 0); continue; }
    xml = setCell(xml, ACT[i] + '4', `'HOURLY LOAD'!$C$27*${pcTxt(PC[i])}%`, alloc * PC[i]);
  }
  xml = setCell(xml, 'G4', 'SUM(B4:F4)', alloc);
  xml = setCell(xml, 'H4', 'G4/1000', alloc / 1000);

  // 6. Live Difference Row 5
  for (let i = 0; i < 5; i++)
    xml = setCell(xml, ACT[i] + '5', `${ACT[i]}3-${ACT[i]}4`, regionEnergy[REGIONS[i]] - (i === 4 && !zaria ? 0 : alloc * PC[i]));
  xml = setCell(xml, 'G5', 'G3-G4', total33 - alloc);
  xml = setCell(xml, 'H5', 'H3-H4', (total33 - alloc) / 1000);

  // 7. Cumulative Block (Rows 3..5, Cols O..P; labels in N)
  xml = setCell(xml, 'O3', `SUM(B11:F${10 + day})`, cumActual);
  xml = setCell(xml, 'P3', 'O3/1000', cumActual / 1000);
  xml = setCell(xml, 'O4', `SUM(Q11:U${10 + day})`, cumPrevActual);
  xml = setCell(xml, 'P4', 'O4/1000', cumPrevActual / 1000);
  xml = setCell(xml, 'O5', 'O3-O4', cumActual - cumPrevActual);
  xml = setCell(xml, 'P5', 'O5/1000', (cumActual - cumPrevActual) / 1000);

  // 8. Bottom Summary Rows (Rows 42..49)
  for (const [act, myt] of [[ACT, MYT], [PACT, PMYT]]) {
    for (let i = 0; i < 5; i++) {
      const c = act[i], m = myt[i];
      const a42 = colSums[c], m43 = colSums[m];
      const pct = m43 ? a42 / m43 : 0;
      xml = setCell(xml, c + '42', `SUM(${c}11:${c}41)`, a42);
      xml = setCell(xml, c + '43', `SUM(${m}11:${m}41)`, m43);
      xml = setCell(xml, c + '44', `${c}42-${c}43`, a42 - m43);
      if (i === 4) {          // ZARIA / previous-month ZARIA can be empty: blank instead of #DIV/0!
        xml = setCell(xml, c + '46', `IF(${c}43=0,"",${c}42/${c}43)`, m43 ? pct : null);
        xml = setCell(xml, c + '45', `IF(${c}43=0,"",IF(${c}46>1,0,1-${c}46))`, m43 ? (pct > 1 ? 0 : 1 - pct) : null);
      } else {
        xml = setCell(xml, c + '46', `${c}42/${c}43`, pct);
        xml = setCell(xml, c + '45', `IF(${c}46>1,0,1-${c}46)`, pct > 1 ? 0 : 1 - pct);
      }
    }
  }
  const sum = cols => cols.reduce((t, c) => t + colSums[c], 0);
  xml = setCell(xml, 'B48', 'SUM(B42:F42)/1000', sum(ACT) / 1000);
  xml = setCell(xml, 'Q48', 'SUM(Q42:U42)', sum(PACT));
  xml = setCell(xml, 'B49', 'SUM(B43:F43)/1000', sum(MYT) / 1000);
  xml = setCell(xml, 'Q49', 'SUM(Q43:U43)', sum(PMYT));

  return { xml, preserved, cumActual, cumPrevActual, regionEnergy, PC };
}

const BAND_EXP_HOURS = { A: 20, B: 16, C: 12, D: 8, E: 4 };

function edits11(dashWs, data) {
  const edits = [];
  const report = { matched: [], unmatched: [] };
  const feederHoursMap = new Map();

  for (let r = 2; r <= dashWs.rowCount; r++) {
    const f = cellVal(dashWs.getCell(r, 2));
    if (!f) continue;
    const fn = norm(f);
    if (!fn.startsWith('11KV')) continue;
    const area = norm(cellVal(dashWs.getCell(r, 1)));
    const hours = data.feeders.get(area + '|' + fn) || data.feeders.get(fn);
    if (!hours) { report.unmatched.push(`${area} / ${f}`); continue; }

    let count = 0;
    let sumLoad = 0;
    let maxLoad = 0;
    for (let i = 0; i < 24; i++) {
      const v = outVal(hours[i]);
      edits.push({ ref: colLetter(4 + i) + r, value: v }); // D..AA
      if (typeof v === 'number') {
        sumLoad += v;
        if (v > maxLoad) maxLoad = v;
        if (v > 0) count++;
      }
    }

    // Write cached values for summary formula columns (AB: Supply Hrs, AC: Total, AD: Avg, AE: Peak)
    edits.push({ ref: 'AB' + r, value: count });
    edits.push({ ref: 'AC' + r, value: Math.round(sumLoad * 100) / 100 });
    edits.push({ ref: 'AD' + r, value: Math.round((count > 0 ? sumLoad / 24 : 0) * 100) / 100 });
    edits.push({ ref: 'AE' + r, value: Math.round(maxLoad * 100) / 100 });

    feederHoursMap.set(canon(fn), count);
    report.matched.push(f);
  }
  return { edits, report, feederHoursMap };
}

function updateSupplyComplianceSheet(xml, wsSC, supply11Map, supply33Map, tiedSet) {
  const edits = [];
  const bandCounts = {
    A: { complied: 0, notComplied: 0, total: 0 },
    B: { complied: 0, notComplied: 0, total: 0 },
    C: { complied: 0, notComplied: 0, total: 0 },
    D: { complied: 0, notComplied: 0, total: 0 },
    E: { complied: 0, notComplied: 0, total: 0 },
  };

  for (let r = 2; r <= wsSC.rowCount; r++) {
    const f33 = cellVal(wsSC.getCell(r, 1));
    const f11 = cellVal(wsSC.getCell(r, 2));
    const band = String(cellVal(wsSC.getCell(r, 3)) || '').trim().toUpperCase();
    if (!band || !BAND_EXP_HOURS[band]) continue;
    const exp = BAND_EXP_HOURS[band];

    const key11 = f11 ? canon(f11) : '';
    const key33 = f33 ? canon(f33) : '';

    // A feeder whose load is carried on another feeder has no reading of its
    // own to judge, so it is left out of the count entirely rather than being
    // scored as a supply failure.
    // only when the feeder being measured is itself tied - an 11kV feeder fed
    // from a tied 33kV parent still has readings of its own
    if (tiedSet && tiedSet.has(key11)) {
      edits.push({ ref: 'E' + r, value: exp });
      edits.push({ ref: 'F' + r, value: 0 });
      // The remark replaces the sheet's Complied/Not Complied verdict, so the
      // verdict formula has to go with it - left in place, a recalculation in
      // Excel overwrites the remark with "Not Complied" and the feeder silently
      // becomes a supply failure again.
      edits.push({ ref: 'G' + r, value: TIED_REMARK, dropFormula: true });
      continue;
    }

    let act = 0;
    if (supply11Map && supply11Map.has(key11)) {
      act = supply11Map.get(key11);
    } else if (supply33Map && supply33Map.has(key11)) {
      act = supply33Map.get(key11);
    } else if (supply33Map && supply33Map.has(key33)) {
      act = supply33Map.get(key33);
    }

    const complied = act >= exp;
    if (bandCounts[band]) {
      bandCounts[band].total++;
      if (complied) bandCounts[band].complied++;
      else bandCounts[band].notComplied++;
    }

    edits.push({ ref: 'E' + r, value: exp });
    edits.push({ ref: 'F' + r, value: act });
    edits.push({ ref: 'G' + r, value: complied ? 'Complied' : 'Not Complied' });
  }

  // Update pivot summary in I3:L8
  let grandComplied = 0, grandNotComplied = 0;
  const bands = ['A', 'B', 'C', 'D', 'E'];
  bands.forEach((b, idx) => {
    const row = 3 + idx;
    const c = bandCounts[b];
    edits.push({ ref: 'J' + row, value: c.complied });
    edits.push({ ref: 'K' + row, value: c.notComplied });
    edits.push({ ref: 'L' + row, value: c.total });
    grandComplied += c.complied;
    grandNotComplied += c.notComplied;
  });

  edits.push({ ref: 'J8', value: grandComplied });
  edits.push({ ref: 'K8', value: grandNotComplied });
  edits.push({ ref: 'L8', value: grandComplied + grandNotComplied });

  return applyEdits(xml, edits);
}

// ---- 33KV DAILY INTERRUPTION summary (Offtake and interruption sheet) -----
// Aggregates the raw interruption records for the report date into the
// region->feeder layout of the "33KV DAILY INTERRUPTION" table (rows 4..51,
// Grand Total pinned at 51; spare rows up to 57 absorb heavy days).
// Incomplete events (no restoration date/time recorded) are excluded — same
// rule as update_interruptions.js.
const ZERO_DAY = Date.UTC(1899, 11, 30);
const missingDT = v => v == null || v === '' ||
  (v instanceof Date && v.getTime() === ZERO_DAY) || (typeof v === 'number' && v === 0);
const dSerial = d => (d.getTime() - ZERO_DAY) / 86400000;
const cVal = (cell) => { const v = cell.value;
  if (v instanceof Date) return v;
  if (v && typeof v === 'object') { if ('result' in v) return v.result;
    if ('richText' in v) return v.richText.map(t => t.text).join(''); return null; }
  return v; };

// All COMPLETE interruption records for the report date, with derived fields.
function extractIntRecords(ws, isoDate) {
  const recs = [];
  for (let r = 2; r <= ws.rowCount; r++) {
    const feeder = cVal(ws.getCell(r, 4)), code = cVal(ws.getCell(r, 5));
    if (!feeder || !code) continue;
    const dOut = cVal(ws.getCell(r, 7)), tOut = cVal(ws.getCell(r, 8));
    const dIn = cVal(ws.getCell(r, 9)), tIn = cVal(ws.getCell(r, 10));
    if (missingDT(dIn) || missingDT(tIn) || dOut == null || tOut == null) continue; // incomplete
    if (!(dOut instanceof Date) || dOut.toISOString().slice(0, 10) !== isoDate) continue;
    const c = String(code).trim().toUpperCase();
    const inducedBy = (c.includes('TCN') || c === 'F/C') ? 'TCN' : 'KE';
    const type = (inducedBy === 'KE' && /^(L\/S|P\/O|O\/S)/.test(c)) ? 'Other' : 'Forced';
    const ser = v => v instanceof Date ? dSerial(v) : (+v || 0);
    const pOut = ser(dOut) + ser(tOut), pIn = ser(dIn) + ser(tIn);
    const dur = (pOut > pIn ? 1 + pIn : pIn) - pOut;
    recs.push({
      region: RC.zariaRegionOf(isoDate, feeder, null) || normRegion(norm(cVal(ws.getCell(r, 2)))),
      area: cVal(ws.getCell(r, 3)),
      feeder: String(feeder).trim(), code: String(code).trim(), type, inducedBy,
      load: (() => { const v = cVal(ws.getCell(r, 6)); if (v instanceof Date) { console.warn(`  ! row ${r} ${feeder}: load cell is a Date (${v.toISOString()}), treating as 0`); return 0; } return Number(v) || 0; })(),
      dOut: ser(dOut), tOut: ser(tOut), dIn: ser(dIn), tIn: ser(tIn),
      pOut, pIn, dur, hrs: dur * 24,
      reason: cVal(ws.getCell(r, 15)), resolution: cVal(ws.getCell(r, 16)),
      weather: cVal(ws.getCell(r, 17)),
    });
  }
  return recs;
}

function aggregateInterruptions(recs) {
  const regions = new Map();   // region -> Map(feeder -> {keC,keD,keL,tcnC,tcnD,tcnL})
  for (const x of recs) {
    if (!regions.has(x.region)) regions.set(x.region, new Map());
    const fmap = regions.get(x.region);
    if (!fmap.has(x.feeder)) fmap.set(x.feeder, { keC: 0, keD: 0, keL: 0, tcnC: 0, tcnD: 0, tcnL: 0 });
    const a = fmap.get(x.feeder);
    if (x.inducedBy === 'KE') { a.keC++; a.keD += x.dur; a.keL += x.load; }
    else { a.tcnC++; a.tcnD += x.dur; a.tcnL += x.load; }
  }
  return regions;
}

// per-column style ids captured from the template (region / feeder / grand-total rows)
const ST = {
  region: { A: 179, B: 274, C: 180, D: 340, E: 274, F: 180, G: 340, H: 293, I: 281, row: ' s="315" customFormat="1"' },
  feeder: { A: 178, B: 275, C: 177, D: 341, E: 275, F: 177, G: 341, H: 294, I: 11, row: '' },
  total:  { A: 181, B: 276, C: 182, D: 342, E: 276, F: 182, G: 342, H: 300, I: 281, row: ' s="315" customFormat="1"' },
};
function interruptionRow(r, st, label, a) {
  const sc = (col, v, isNum) => v == null ? `<c r="${col}${r}" s="${st[col]}"/>` :
    isNum ? `<c r="${col}${r}" s="${st[col]}"><v>${v}</v></c>` :
    `<c r="${col}${r}" s="${st[col]}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
  const ke = a && a.keC > 0, tcn = a && a.tcnC > 0;
  return `<row r="${r}" spans="1:9"${st.row}>` +
    sc('A', label) +
    sc('B', ke ? a.keC : null, true) + sc('C', ke ? a.keD : null, true) + sc('D', ke ? a.keL : null, true) +
    sc('E', tcn ? a.tcnC : null, true) + sc('F', tcn ? a.tcnD : null, true) + sc('G', tcn ? a.tcnL : null, true) +
    sc('H', a ? a.keC + a.tcnC : null, true) + sc('I', null) + '</row>';
}

function buildInterruptionRows(regions) {
  const sum = (t, a) => { t.keC += a.keC; t.keD += a.keD; t.keL += a.keL; t.tcnC += a.tcnC; t.tcnD += a.tcnD; t.tcnL += a.tcnL; };
  const gt = { keC: 0, keD: 0, keL: 0, tcnC: 0, tcnD: 0, tcnL: 0 };
  const out = [];   // {st,label,agg}
  for (const region of [...regions.keys()].sort()) {
    const fmap = regions.get(region);
    const rt = { keC: 0, keD: 0, keL: 0, tcnC: 0, tcnD: 0, tcnL: 0 };
    for (const a of fmap.values()) { sum(rt, a); sum(gt, a); }
    out.push({ st: ST.region, label: region, agg: rt });
    for (const f of [...fmap.keys()].sort()) out.push({ st: ST.feeder, label: f, agg: fmap.get(f) });
  }
  return { detail: out, gt };
}

function writeInterruptionTable(xml, regions, dateSerialVal) {
  const { detail, gt } = buildInterruptionRows(regions);
  const FIRST = 4, GT_ROW = 51, LAST = 67;       // template layout (11KV header at row 68)
  if (detail.length > LAST - FIRST) {            // > 63 detail rows: cannot fit
    console.warn(`  ! 33KV interruption table needs ${detail.length} rows; only ${LAST - FIRST} fit — truncating`);
    detail.length = LAST - FIRST;
  }
  const rows = [];
  let r = FIRST;
  for (const d of detail) rows.push({ r, xml: interruptionRow(r, d.st, d.label, d.agg) }), r++;
  const gtRow = Math.max(r, GT_ROW);             // pinned at 51 unless details overflow past it
  while (r < gtRow) rows.push({ r, xml: interruptionRow(r, ST.feeder, null, null) }), r++;
  rows.push({ r: gtRow, xml: interruptionRow(gtRow, ST.total, 'Grand Total', gt) });
  for (let b = gtRow + 1; b <= LAST; b++) rows.push({ r: b, xml: `<row r="${b}" spans="1:9"><c r="A${b}" s="319"/><c r="B${b}" s="317"/><c r="C${b}" s="316"/><c r="D${b}" s="320"/><c r="E${b}" s="317"/><c r="F${b}" s="316"/><c r="G${b}" s="320"/><c r="H${b}" s="318"/><c r="I${b}" s="11"/></row>` });
  for (const { r: rn, xml: rowXml } of rows) {
    const re = new RegExp(`<row r="${rn}"[^>]*>[\\s\\S]*?</row>|<row r="${rn}"[^>]*/>`);
    if (re.test(xml)) xml = xml.replace(re, rowXml);
    else console.warn('  ! row not found in Offtake sheet:', rn);
  }
  // report date in G1
  xml = xml.replace(/<c r="G1"([^>]*?)(\/>|>[\s\S]*?<\/c>)/, `<c r="G1"$1><v>${dateSerialVal}</v></c>`);
  return xml;
}

// ---- Long Duration sheet: Forced interruptions > 3 hours -------------------
// Plain range (no Excel table) on sheet5; row 2 = mid-block styles, row 9 =
// bottom-border styles. Row count is dynamic: rows are regenerated from the
// filtered records each run (template held rows 2..9).
const LD_MID  = { A: 347, B: 348, C: 348, D: 348, E: 348, F: 348, G: 348, H: 349, I: 377, J: 349, K: 377, L: 350, M: 350, N: 378, O: 379, P: 348, Q: 348, R: 351 };
const LD_LAST = { A: 352, B: 353, C: 353, D: 353, E: 353, F: 353, G: 353, H: 354, I: 380, J: 354, K: 380, L: 355, M: 355, N: 381, O: 382, P: 353, Q: 353, R: 356 };

function longDurationRow(r, st, x) {
  const sc = (col, v, isNum) => v == null || v === '' ? `<c r="${col}${r}" s="${st[col]}"/>` :
    isNum ? `<c r="${col}${r}" s="${st[col]}"><v>${v}</v></c>` :
    `<c r="${col}${r}" s="${st[col]}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
  if (!x) { // styled empty row (keeps the block's borders when no data)
    return `<row r="${r}" spans="1:18" ht="15" customHeight="1">` +
      Object.keys(st).map(col => `<c r="${col}${r}" s="${st[col]}"/>`).join('') + '</row>';
  }
  return `<row r="${r}" spans="1:18" ht="15" customHeight="1">` +
    sc('A', x.region) + sc('B', x.area) + sc('C', x.feeder) + sc('D', x.code) +
    sc('E', x.type) + sc('F', x.inducedBy) + sc('G', x.load, true) +
    sc('H', x.dOut, true) + sc('I', x.tOut, true) + sc('J', x.dIn, true) + sc('K', x.tIn, true) +
    sc('L', x.pOut, true) + sc('M', x.pIn, true) + sc('N', x.dur, true) + sc('O', x.hrs, true) +
    sc('P', x.reason) + sc('Q', x.resolution) + sc('R', x.weather) + '</row>';
}

function writeLongDuration(xml, recs) {
  const filtered = recs.filter(x => x.type === 'Forced' && x.hrs > 3);
  const rows = [];
  if (!filtered.length) rows.push(longDurationRow(2, LD_LAST, null));
  else filtered.forEach((x, i) =>
    rows.push(longDurationRow(2 + i, i === filtered.length - 1 ? LD_LAST : LD_MID, x)));
  const lastRow = 1 + Math.max(1, filtered.length);
  // strip existing data rows (2..N), keep header row 1, insert fresh rows
  xml = xml.replace(/<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g, (m, rn) => +rn === 1 ? m : '');
  xml = xml.replace('</sheetData>', rows.join('') + '</sheetData>');
  xml = xml.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:R${lastRow}"/>`);
  return { xml, count: filtered.length };
}

// ---- report-date in titles (sharedStrings) ---------------------------------
// Load Monitoring title cells (which also feed the Dashboard charts) embed the
// report date and month names, e.g. "Total Energy Delivered for June 09 2026",
// "Cumulative as of May 09 2026", "Comparison Between May 2026 and June 2026",
// "June to Date Actual". The template's own month names are detected from the
// strings, so this keeps working if the template is rebased to another month.
const MNAMES = ['January','February','March','April','May','June','July',
                'August','September','October','November','December'];
function updateTitleDates(ss, day, mIdx, year) {
  const DD = String(day).padStart(2, '0');
  const cur = MNAMES[mIdx];
  const pIdx = (mIdx + 11) % 12, prev = MNAMES[pIdx];
  const prevYear = pIdx === 11 ? +year - 1 : +year;

  return ss.replace(/<t\b[^>]*>([\s\S]*?)<\/t>/g, (match, inner) => {
    let t = inner;
    if (t.startsWith('Total Energy Delivered for')) {
      t = `Total Energy Delivered for ${cur} ${DD} ${year}`;
    } else if (t.startsWith('Cumulative as of')) {
      if (new RegExp(prev, 'i').test(t) || /may|july/i.test(t)) {
        t = `Cumulative as of ${prev} ${DD} ${prevYear}`;
      } else {
        t = `Cumulative as of ${cur} ${DD} ${year}`;
      }
    } else if (t.startsWith('Comparison Between')) {
      t = `Comparison Between ${prev} ${prevYear} and ${cur} ${year} Offtake (MWh)`;
    } else if (t.includes('to Date Actual')) {
      if (new RegExp(prev, 'i').test(t) || /may|july/i.test(t)) {
        t = `${prev} to Date Actual`;
      } else {
        t = `${cur} to Date Actual`;
      }
    } else if (t.includes('to Date Myto')) {
      if (new RegExp(prev, 'i').test(t) || /may|july/i.test(t)) {
        t = `${prev} to Date Myto`;
      } else {
        t = `${cur} to Date Myto`;
      }
    }
    return match.replace(inner, t);
  });
}

// ---- apply edits to a worksheet's XML ------------------------------------
function applyEdits(xml, edits) {
  for (const { ref, value, dropFormula } of edits) {
    if (value === null) continue;                  // leave blank cells untouched
    const re = new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`);
    const m = xml.match(re);
    const sMatch = m && m[1] && m[1].match(/ s="(\d+)"/);
    const s = sMatch ? ` s="${sMatch[1]}"` : '';
    // Normally the template's formula is kept and only its cached value is
    // refreshed. `dropFormula` removes it instead, for the cells whose value is
    // a decision this script has made and a recalculation must not undo.
    const formulaMatch = dropFormula
      ? null
      : m && m[0].match(/<f\b[^>]*>[\s\S]*?<\/f>|<f\b[^>]*\/>/);
    let cell;
    if (typeof value === 'number') {
      cell = formulaMatch
        ? `<c r="${ref}"${s}>${formulaMatch[0]}<v>${value}</v></c>`
        : `<c r="${ref}"${s}><v>${value}</v></c>`;
    } else {
      cell = formulaMatch
        ? `<c r="${ref}"${s} t="str">${formulaMatch[0]}<v>${xmlEsc(value)}</v></c>`
        : `<c r="${ref}"${s} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(value)}</t></is></c>`;
    }
    if (m) xml = xml.replace(re, () => cell);
    else console.warn('  ! cell not found in template:', ref);
  }
  return xml;
}

// ---- main ----------------------------------------------------------------
(async () => {
  const y = new Date(Date.now() - 24 * 3600 * 1000);
  // --force-ledger recomputes the report day's ledger row even if already frozen. Needed only
  // to repair history (e.g. the 2026-08-03 regional-split correction); never use it routinely,
  // because upstream source readings drift and frozen rows are meant to stay frozen.
  const forceLedger = process.argv.includes('--force-ledger');
  const argv = process.argv.filter(a => a !== '--force-ledger');
  const day = argv[2] ? parseInt(argv[2], 10) : y.getDate();
  const month = (argv[3] || MONTHS[y.getMonth()]).toUpperCase();
  const year = argv[4] || String(y.getFullYear());
  if (!day || day < 1 || day > 31) { console.error('Usage: node populate_dashboard.js [day] [MONTH] [YEAR]'); process.exit(1); }
  const tab = 'Day' + day;
  const dateLabel = `${String(day).padStart(2, '0')} ${month} ${year}`;
  console.log(`Building dashboard for ${tab} (${dateLabel})...`);

  const [wb33, wb11, dash] = await Promise.all([loadWb(SRC_33), loadWb(SRC_11), loadWb(TEMPLATE)]);
  const day33 = wb33.getWorksheet(tab), day11 = wb11.getWorksheet(tab);
  if (!day33) throw new Error(`33kV source has no tab "${tab}"`);
  if (!day11) throw new Error(`11kV source has no tab "${tab}"`);

  const mIdx2 = MONTHS.indexOf(month);
  const d33 = extract33(day33), d11 = extract11(day11);
  const e33 = edits33(dash.getWorksheet('33KV Reading'), d33);
  const e11 = edits11(dash.getWorksheet('11KV Reading'), d11);
  const tiedFeeders = new Set([...d33.tied, ...d11.tied]);

  // ---- inject into the zip, preserving charts/pivots/everything ----
  const zip = await JSZip.loadAsync(fs.readFileSync(TEMPLATE));

  // ---- Month-to-Date ledger + cumulative ranges + live block + Dashboard date: these ACCUMULATE
  // day over day, so they are written back into the template (the running ledger) BEFORE the
  // per-day reading/interruption data is layered on, then the same zip becomes the output.
  let lmXml = await zip.file(SHEET_LM).async('string');
  const reportIso = RC.isoOf(day, mIdx2, year);
  const { xml: newLmXml, preserved, cumActual, cumPrevActual, regionEnergy: lmRegions, PC: lmPc } = updateLoadMonitoringSheet(
    lmXml, day, e33.total33, e33.alloc, e33.regionEnergy, forceLedger, reportIso
  );
  zip.file(SHEET_LM, newLmXml);
  zip.file(DRAWING_DASH, updateDashboardDate(await zip.file(DRAWING_DASH).async('string'), day, mIdx2, year));
  // force Excel to recompute formulas (TOTAL/PEAK/AVG/MIN/HOURS, live block) on open
  let wbxml = await zip.file('xl/workbook.xml').async('string');
  wbxml = wbxml.replace(/ fullCalcOnLoad="[^"]*"/g, '');
  if (/<calcPr\b/.test(wbxml)) wbxml = wbxml.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
  zip.file('xl/workbook.xml', wbxml);
  const tmplBuf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const tmpTmpl = TEMPLATE + '.tmp';
  fs.writeFileSync(tmpTmpl, tmplBuf);
  try { fs.unlinkSync(TEMPLATE); } catch (_) {}
  fs.renameSync(tmpTmpl, TEMPLATE);

  // ---- per-day data (overwritten every run) for the dated output ----
  zip.file(SHEET_33, applyEdits(await zip.file(SHEET_33).async('string'), e33.edits));
  zip.file(SHEET_11, applyEdits(await zip.file(SHEET_11).async('string'), e11.edits));

  // Update Supply Compliance sheet
  const scXml = await zip.file(SHEET_SC).async('string');
  const newScXml = updateSupplyComplianceSheet(scXml, dash.getWorksheet('Supply Compliance'),
    e11.feederHoursMap, e33.feederHoursMap, tiedFeeders);
  zip.file(SHEET_SC, newScXml);

  // Write HOURLY LOAD B3:C26 (hourly KAEDC and allocation totals) as raw values so that
  // extract.js / generate_report.js can read them without requiring Excel recalculation.
  const hlEdits = [];
  for (let i = 0; i < 24; i++) {
    hlEdits.push({ ref: 'B' + (3 + i), value: e33.hourlyKAEDC[i] });
    hlEdits.push({ ref: 'C' + (3 + i), value: e33.hourlyAlloc[i] });
  }
  hlEdits.push({ ref: 'B27', value: e33.total33 });
  hlEdits.push({ ref: 'C27', value: e33.alloc });
  zip.file(SHEET_HL, applyEdits(await zip.file(SHEET_HL).async('string'), hlEdits));

  // ---- 33KV DAILY INTERRUPTION summary for the report date ----
  let intInfo = 'skipped (sources/interruptions.xlsx not found)';
  if (fs.existsSync(SRC_INT)) {
    const wbInt = await loadWb(SRC_INT);
    const dataWs = wbInt.getWorksheet('data');
    if (dataWs) {
      const mIdx = MONTHS.indexOf(month);
      const reportDate = new Date(Date.UTC(+year, mIdx, day));
      const isoDate = reportDate.toISOString().slice(0, 10);
      const intRecs = extractIntRecords(dataWs, isoDate);
      const regions = aggregateInterruptions(intRecs);
      const xmlOff = writeInterruptionTable(
        await zip.file(SHEET_OFF).async('string'), regions, dSerial(reportDate));
      zip.file(SHEET_OFF, xmlOff);
      const ld = writeLongDuration(await zip.file(SHEET_LD).async('string'), intRecs);
      zip.file(SHEET_LD, ld.xml);
      intInfo = `${intRecs.length} events across ${regions.size} regions for ${isoDate}; ` +
                `${ld.count} forced >3h on Long Duration sheet`;
      if (intRecs.length === 0) console.warn('  ! no complete interruption events found for ' + isoDate);
    } else intInfo = 'skipped (no "data" tab in interruptions source)';
  }
  // ---- report date in all sheet titles (Load Monitoring / Dashboard charts) ----
  zip.file('xl/sharedStrings.xml',
    updateTitleDates(await zip.file('xl/sharedStrings.xml').async('string'), day, mIdx2, year));

  if (!fs.existsSync(OUT_DIR)) fs.mkdirSync(OUT_DIR, { recursive: true });
  const outPath = path.join(OUT_DIR, `KE_Network_Dashboard_${dateLabel}.xlsx`);
  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  const outTmp = outPath + '.tmp';
  fs.writeFileSync(outTmp, buf);
  try { fs.unlinkSync(outPath); } catch (_) {}
  fs.renameSync(outTmp, outPath);

  console.log('\n=== DONE ===');
  console.log(`33KV: ${e33.report.matched.length} filled, ${e33.report.unmatched.length} unmatched` +
              (e33.report.unmatched.length ? ` (${e33.report.unmatched.join(', ')})` : ''));
  console.log(`11KV: ${e11.report.matched.length} filled, ${e11.report.unmatched.length} unmatched` +
              (e11.report.unmatched.length ? ` (${e11.report.unmatched.join(', ')})` : ''));
  console.log(`33KV DAILY INTERRUPTION: ${intInfo}`);
  if (preserved) {
    console.log(`MONTH-TO-DATE ledger (row ${10 + day}): already populated -> PRESERVED (history not recomputed)`);
  } else {
    const rs = REGIONS.map(r => `${r} ${lmRegions[r].toFixed(2)}`).join(' | ');
    console.log(`MONTH-TO-DATE ledger (row ${10 + day}): Actual B27=${e33.total33.toFixed(2)} -> ${rs}`);
    console.log(`   Myto C27=${e33.alloc.toFixed(2)} -> ` + REGIONS.map((r, i) => `${r} ${(e33.alloc * lmPc[i]).toFixed(2)}`).join(' | ') +
              `  (% split${RC.MYTO_PROVISIONAL && RC.zariaActive(reportIso) ? ', PROVISIONAL Zaria/Kaduna %' : ''})  [ledger persisted to template]`);
  }
  console.log(`Cumulative ranges set "as of" day ${day}: O3=SUM(B11:F${10 + day}), O4=SUM(Q11:U${10 + day})`);
  console.log(`Dashboard date set to ${String(day).padStart(2, '0')}-${String(mIdx2 + 1).padStart(2, '0')}-${year}`);
  console.log('Output ->', outPath);
})().catch(e => { console.error(e.stack || e.message); process.exit(1); });
