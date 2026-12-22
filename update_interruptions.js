/*
 * update_interruptions.js
 * --------------------------------------------------------------------------
 * Refreshes the "Forced Interrrrruptions" table in the Daily Interruption
 * workbook from the 33KV Interruption Google Sheet (exported to
 * sources/interruptions.xlsx, tab "data").
 *
 * - FULL refresh: all data rows are regenerated from the source each run.
 * - Adds the two columns missing from the source, derived from the
 *   Interruption Type code (rules learned from the existing classified rows):
 *       Induced By = TCN  if code contains "TCN" or is "F/C", else KE
 *       Type       = Other if KE-induced and code starts with L/S, P/O, O/S,
 *                    NRI or SBT (No Relay Indication / substation trip), else
 *                    Forced
 * - Adds the calculated columns as real Excel formulas (cached values too):
 *       L Periode Out = Date Out + Time Out
 *       M Periode In  = Date In  + Time In
 *       N Duration    = IF(L>M, 1+M, M) - L
 *       O Duration(Hr)= N * 24
 *       P Energy(KWh) = Load(MW) * O * 1000
 *       Q Revenue     = P * tariff (tariffPerKWh in config.local.json)
 * - Writes via JSZip XML injection: the workbook's pivot table (Analysis
 *   sheet) reads Table1 and would be STRIPPED by an ExcelJS round-trip.
 *   Table1 ref + sheet dimension are extended, calcChain dropped (Excel
 *   rebuilds it), pivot cache set to refresh on open.
 *
 * Usage:  node update_interruptions.js
 * In:     sources/interruptions.xlsx, template/Interruption_RawData_TEMPLATE.xlsx
 * Out:    output/Daily Interruption Data August2026- RawData.xlsx  (rename at month rollover)
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const RC = require('./regions_config');

const ROOT = __dirname;
const SRC = path.join(ROOT, 'sources', 'interruptions.xlsx');
const TEMPLATE = path.join(ROOT, 'template', 'Interruption_RawData_TEMPLATE.xlsx');
let OUT = path.join(ROOT, 'output', 'Daily Interruption Data November2026- RawData.xlsx');

const SHEET_XML = 'xl/worksheets/sheet2.xml';   // "Forced Interrrrruptions"
const TARIFF = require('./config').tariffPerKWh;

// ---- helpers ---------------------------------------------------------------
const xmlEsc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const EPOCH = Date.UTC(1899, 11, 30);                       // Excel 1900 system
const serial = d => (d.getTime() - EPOCH) / 86400000;       // Date -> Excel serial

function cellVal(cell) {
  const v = cell.value;
  if (v instanceof Date) return v;
  if (v && typeof v === 'object') {
    if ('result' in v) return v.result;
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    if ('text' in v) return v.text;
    return null;
  }
  return v;
}

// An interruption is only complete when restoration is recorded. Blank cells
// come through as null; a blank Date In shows as "0/Jan/1900" and a blank
// Time In as "00:00" in Excel — all of these mean "still open", so exclude.
const ZERO = Date.UTC(1899, 11, 30);
const missing = v => v == null || v === '' ||
  (v instanceof Date && v.getTime() === ZERO) || (typeof v === 'number' && v === 0);

// Type / Induced By rules (derived from the 610 manually-classified rows)
function classify(code) {
  const c = String(code || '').trim().toUpperCase();
  const inducedBy = (c.includes('TCN') || c === 'F/C') ? 'TCN' : 'KE';
  const type = (inducedBy === 'KE' && /^(L\/S|P\/O|O\/S|NRI|SBT)/.test(c)) ? 'Other' : 'Forced';
  return { type, inducedBy };
}

// per-column style ids taken from existing row 2 of the template sheet
const S = { E: 51, F: 4, G: 23, H: 52, I: 53, J: 52, K: 53, L: 1, M: 1, N: 2, O: 3, P: 47, Q: 47, R: 54, S: 54 };
const str = (ref, s, v) => v == null || v === '' ? '' :
  `<c r="${ref}"${s ? ` s="${s}"` : ''} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
const num = (ref, s, v) => v == null ? '' : `<c r="${ref}"${s ? ` s="${s}"` : ''}><v>${v}</v></c>`;
const fml = (ref, s, f, v) => `<c r="${ref}"${s ? ` s="${s}"` : ''}><f>${xmlEsc(f)}</f><v>${v}</v></c>`;

// ---- main -------------------------------------------------------------------
(async () => {
  // 1) read source records
  const swb = new ExcelJS.Workbook();
  await swb.xlsx.readFile(SRC);
  const d = swb.getWorksheet('data');
  if (!d) throw new Error('source has no "data" tab');

  const recs = [];
  const newCodes = new Set();
  const excluded = [];
  for (let r = 2; r <= d.rowCount; r++) {
    const feeder = cellVal(d.getCell(r, 4));
    const code = cellVal(d.getCell(r, 5));
    if (!feeder || !code) continue;
    const rec = {
      region: cellVal(d.getCell(r, 2)),
      area: cellVal(d.getCell(r, 3)),
      feeder, code: String(code).trim(),
      load: cellVal(d.getCell(r, 6)),
      dateOut: cellVal(d.getCell(r, 7)), timeOut: cellVal(d.getCell(r, 8)),
      dateIn: cellVal(d.getCell(r, 9)), timeIn: cellVal(d.getCell(r, 10)),
      reason: cellVal(d.getCell(r, 15)),
      resolution: cellVal(d.getCell(r, 16)),
      weather: cellVal(d.getCell(r, 17)),
    };
    // skip incomplete events (restoration not yet recorded)
    if (missing(rec.dateIn) || missing(rec.timeIn) || rec.dateOut == null || rec.timeOut == null) {
      excluded.push(`${rec.feeder} (out ${rec.dateOut instanceof Date ? rec.dateOut.toISOString().slice(0, 10) : '?'})`);
      continue;
    }
    // Zaria TS feeders belong to the ZARIA region from 2026-12-09 (regions_config.js)
    if (rec.dateOut instanceof Date) {
      const z = RC.zariaRegionOf(rec.dateOut.toISOString().slice(0, 10), rec.feeder, null);
      if (z) rec.region = z;
    }
    const known = /TCN|^F\/C$/.test(rec.code.toUpperCase()) ||
      /^(O\/C|E\/F|E\/O|INST\.|O\/C AND|L\/S|P\/O|O\/S|NRI|SBT)/.test(rec.code.toUpperCase());
    if (!known) newCodes.add(rec.code);
    recs.push(rec);
  }
  if (!recs.length) throw new Error('no records extracted from source');

  // 2) build row XML
  const rows = [];
  for (let i = 0; i < recs.length; i++) {
    const r = i + 2, x = recs[i];
    const { type, inducedBy } = classify(x.code);
    const dOut = x.dateOut instanceof Date ? serial(x.dateOut) : Number(x.dateOut) || 0;
    const tOut = x.timeOut instanceof Date ? serial(x.timeOut) : Number(x.timeOut) || 0;
    const dIn = x.dateIn instanceof Date ? serial(x.dateIn) : Number(x.dateIn) || 0;
    const tIn = x.timeIn instanceof Date ? serial(x.timeIn) : Number(x.timeIn) || 0;
    const load = typeof x.load === 'number' ? x.load : Number(x.load) || 0;
    const pOut = dOut + tOut, pIn = dIn + tIn;
    const dur = (pOut > pIn ? 1 + pIn : pIn) - pOut;
    const hrs = dur * 24;
    const kwh = load * hrs * 1000;
    const rev = kwh * TARIFF;
    rows.push('<row r="' + r + '" spans="1:20">' +
      str('A' + r, 0, x.region) + str('B' + r, 0, x.area) + str('C' + r, 0, x.feeder) +
      str('D' + r, 0, x.code) + str('E' + r, S.E, type) + str('F' + r, S.F, inducedBy) +
      num('G' + r, S.G, load) +
      num('H' + r, S.H, dOut) + num('I' + r, S.I, tOut) +
      num('J' + r, S.J, dIn) + num('K' + r, S.K, tIn) +
      fml('L' + r, S.L, `H${r}+I${r}`, pOut) +
      fml('M' + r, S.M, `J${r}+K${r}`, pIn) +
      fml('N' + r, S.N, `IF(L${r}>M${r},1+M${r},M${r})-L${r}`, dur) +
      fml('O' + r, S.O, `N${r}*24`, hrs) +
      fml('P' + r, S.P, `G${r}*O${r}*1000`, kwh) +
      fml('Q' + r, S.Q, `P${r}*${TARIFF}`, rev) +
      str('R' + r, S.R, x.reason) + str('S' + r, S.S, x.resolution) + str('T' + r, 0, x.weather) +
      '</row>');
  }
  const lastRow = recs.length + 1;

  // 3) splice into the zip
  const zip = await JSZip.loadAsync(fs.readFileSync(TEMPLATE));
  let xml = await zip.file(SHEET_XML).async('string');

  // keep header row, replace every data row
  const head = xml.slice(0, xml.indexOf('</row>') + '</row>'.length); // up to end of row 1
  const tail = xml.slice(xml.lastIndexOf('</sheetData>'));
  xml = head + rows.join('') + tail;
  xml = xml.replace(/<dimension ref="[^"]*"\/>/, `<dimension ref="A1:T${lastRow}"/>`);
  zip.file(SHEET_XML, xml);

  // extend Table1 (and its autoFilter) to the new last row
  let tbl = await zip.file('xl/tables/table1.xml').async('string');
  tbl = tbl.replace(/ref="A1:T\d+"/g, `ref="A1:T${lastRow}"`);
  zip.file('xl/tables/table1.xml', tbl);

  // pivot cache reads Table1 by name; make it refresh automatically on open
  let pc = await zip.file('xl/pivotCache/pivotCacheDefinition1.xml').async('string');
  if (!/refreshOnLoad=/.test(pc)) pc = pc.replace(/<pivotCacheDefinition /, '<pivotCacheDefinition refreshOnLoad="1" ');
  else pc = pc.replace(/refreshOnLoad="[^"]*"/, 'refreshOnLoad="1"');
  zip.file('xl/pivotCache/pivotCacheDefinition1.xml', pc);

  // drop calcChain (stale after row changes; Excel rebuilds it silently)
  zip.remove('xl/calcChain.xml');
  let ct = await zip.file('[Content_Types].xml').async('string');
  ct = ct.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
  zip.file('[Content_Types].xml', ct);
  let rels = await zip.file('xl/_rels/workbook.xml.rels').async('string');
  rels = rels.replace(/<Relationship [^>]*Target="calcChain\.xml"[^>]*\/>/, '');
  zip.file('xl/_rels/workbook.xml.rels', rels);

  // recompute everything on open
  let wbx = await zip.file('xl/workbook.xml').async('string');
  wbx = wbx.replace(/ fullCalcOnLoad="[^"]*"/g, '');
  if (/<calcPr\b/.test(wbx)) wbx = wbx.replace(/<calcPr\b/, '<calcPr fullCalcOnLoad="1"');
  zip.file('xl/workbook.xml', wbx);

  const sampleDate = recs.find(x => x.dateOut instanceof Date)?.dateOut;
  if (sampleDate) {
    const monthName = sampleDate.toLocaleString('en-US', { month: 'long', timeZone: 'UTC' });
    const yearName = sampleDate.getUTCFullYear();
    OUT = path.join(ROOT, 'output', `Daily Interruption Data ${monthName}${yearName}- RawData.xlsx`);
  }
  const buf = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
  let outPath = OUT;
  try {
    fs.writeFileSync(outPath, buf);
  } catch (e) {
    if (e.code !== 'EBUSY' && e.code !== 'EPERM') throw e;
    // target open in Excel — write alongside it instead of failing
    outPath = OUT.replace(/\.xlsx$/, ` (new ${new Date().toISOString().slice(0, 10)} ${Date.now() % 100000}).xlsx`);
    fs.writeFileSync(outPath, buf);
    console.warn('! target file was locked (open in Excel); wrote to a new name instead');
  }

  // 4) report
  const dates = recs.map(x => x.dateOut instanceof Date ? x.dateOut.toISOString().slice(0, 10) : '?');
  console.log('=== DONE ===');
  console.log(`Records: ${recs.length}  (${dates[0]} -> ${dates[dates.length - 1]})`);
  const byType = {};
  recs.forEach(x => { const k = classify(x.code).type + '|' + classify(x.code).inducedBy; byType[k] = (byType[k] || 0) + 1; });
  console.log('Type|InducedBy counts:', JSON.stringify(byType));
  console.log(`Excluded ${excluded.length} incomplete events (no restoration date/time yet)` +
              (excluded.length ? ':\n  ' + excluded.join('\n  ') : ''));
  if (newCodes.size) console.log('!! UNSEEN interruption codes (defaulted to Forced|KE):', [...newCodes].join(', '));
  console.log('Output ->', outPath);
})().catch(e => { console.error(e.stack || e.message); process.exit(1); });
