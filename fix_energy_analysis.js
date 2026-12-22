/*
 * fix_energy_analysis.js
 * --------------------------------------------------------------------------
 * Repairs the "Energy Analysis" sheet of a dashboard workbook, in either
 * layout. The sheet's % columns are written as
 *   Table3[[#This Row],[Energy Offtake]] / Table3[[#Totals],[Energy Offtake]]
 * Excel resolves those structured references; nothing else does, so the column
 * reads #DIV/0! and the two band summaries beside it come out blank. The
 * energy column's cached values are stale zeros for the same reason - the
 * workbook has never been recalculated.
 *
 * This recomputes both tables from the workbook's own reading sheets, writes
 * the percentages as ordinary cell references, and fills the band summaries.
 * Nothing else in the workbook is touched: only the Energy Analysis worksheet
 * XML inside the zip is rewritten, so charts and pivot tables are preserved.
 *
 * Usage: node fix_energy_analysis.js "<workbook.xlsx>" [more.xlsx ...]
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const ZERO_DAY = Date.UTC(1899, 11, 30);
const xmlEsc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const round = (n, d = 10) => Math.round(n * 10 ** d) / 10 ** d;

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


// ------------------------------------------------------------------- main --
(async () => {
  const files = process.argv.slice(2);
  if (!files.length) { console.error('usage: node fix_energy_analysis.js <workbook.xlsx> ...'); process.exit(1); }
  for (const file of files) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(file);
    const ws = wb.getWorksheet('Energy Analysis');
    if (!ws) { console.log(`  - ${path.basename(file)}: no Energy Analysis sheet, skipped`); continue; }
    const zip = await JSZip.loadAsync(fs.readFileSync(file));
    const part = await sheetPart(zip, 'Energy Analysis');
    if (!part) { console.log(`  - ${path.basename(file)}: sheet part not found, skipped`); continue; }
    const res = fixEnergyAnalysis(await zip.file(part).async('string'), ws, wb);
    zip.file(part, res.xml);
    fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
    console.log(`  ${path.basename(file)}: ${res.report.join(' | ')}`);
  }
})().catch(e => { console.error('ERROR:', e.message); process.exit(1); });
