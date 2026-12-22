/*
 * repair_report_workbook.js
 * --------------------------------------------------------------------------
 * Post-build repairs that apply to a DATED report workbook, either layout.
 * Run it on both the old-layout workbook and the Updated one after they are
 * built. Everything here is a value/label repair inside the worksheet XML -
 * charts, pivots and formulas are left in place.
 *
 *   1. LEDGER SCOPE. populate_dashboard.js keeps the month-to-date ledger in
 *      the template and copies the whole block into every dated workbook, so a
 *      report for day 3 also carries days 4..31 once the month has been filled
 *      in or back-filled. Everything that sums the whole block then reports the
 *      wrong period: Total/MYTO/Difference/Remainder/Percentage (rows 42-46),
 *      Actual and MYTO GWh (B48/B49) and the Dashboard's MONTH TO DATE ENERGY
 *      tile, which read the full month on every day's report. Rows past the
 *      report date are cleared (current month only - the previous-month columns
 *      P:S stay whole, they are the comparison baseline) and every cached total
 *      that depends on them is recomputed.
 *
 *   2. MYTO ALLOCATION COLUMN. The offtake table's "Average MYTO Allocation"
 *      cells are plain cross-sheet references (=MYTO!AA12 and friends). Their
 *      cached value is 0 and neither Excel-on-open nor a LibreOffice recalc
 *      fills them in, so the column prints as zeros. The MYTO sheet itself
 *      holds the right numbers, so they are copied into the cache here.
 *
 *   3. HOURLY LOAD TITLE. The sheet's title cells are frozen at "DAY 1" in
 *      every workbook; they get the report day.
 *
 *   4. 11KV READING AVERAGE LOAD. AVRG LOAD was AVERAGE over the 24 hourly
 *      cells, which counts recorded zeros and so understates any feeder that
 *      had an outage. The 33kV sheet divides total by hours of supply; this now
 *      matches it.
 *
 *   5. TOTAL KAEDC. The offtake table's total row can miss a
 *      station subtotal row. The list is rebuilt from the station rows actually present.
 *
 *   6. AO ENERGY SHARES. A feeder's area-office shares must sum to 1.0, or
 *      part of its energy reaches no area office. Any feeder with a single share row
 *      is set to 1.0.
 *
 *   7. BANDHOS. The monthly-hours column was hard-coded to a 31-day month; it
 *      now uses the report month's own length.
 *
 *   8. DETAIL1. A frozen template listing, identical in every workbook and
 *      contradicting the day's own compliance data. Rebuilt from the day's
 *      Supply Compliance rows - rebuilt rather than patched, because the
 *      template's rows are sparse (many have no A and no D cell) and a value
 *      written to a cell that is not in the XML is dropped without a word, and
 *      because the block was fixed at 96 rows and silently lost the overflow on
 *      a day when more feeders than that complied. The block and Table2 now
 *      grow to fit the day's list.
 *
 * Usage: node repair_report_workbook.js <workbook.xlsx> <day-of-month> [monthLength]
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');

const LEDGER_FIRST = 11;          // row 11 = day 1
const LEDGER_LAST = 41;           // row 41 = day 31
// KADUNA, ZAMFARA, SOKOTO, KEBBI, ZARIA (ZARIA from 2026-12-09, see regions_config.js)
// column letters live in regions_config.js LM (spacer columns G and V since 10 Dec 2026)
const { LM } = require('./regions_config');
const CUR_COLS = LM.ACT;                          // this month, actual
const MYTO_COLS = LM.MYT;                         // this month, MYTO allocation
const PREV_COLS = LM.PACT;                        // previous month, actual

const xmlEsc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const round = (n, d = 10) => Math.round(n * 10 ** d) / 10 ** d;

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

// Read a cell's number the way EXCEL would read it through a reference.
// ExcelJS hands back a merged range's master value for every cell inside the
// range, but in a worksheet only the top-left cell of a merge holds the value -
// =MYTO!AA58 inside the merged AA55:AA58 evaluates to 0, not to AA55's content.
// Taking ExcelJS at its word credited a station with a neighbouring station's
// MYTO allocation and overstated the offtake total, so treat any non-master
// merged cell as empty.
const numOf = (ws, ref) => {
  const cell = ws.getCell(ref);
  if (cell.isMerged && cell.master && cell.master.address !== cell.address) return 0;
  const v = cell.value;
  if (typeof v === 'number') return v;
  if (v && typeof v === 'object' && typeof v.result === 'number') return v.result;
  return 0;
};

// rewrite specific cells: keep style and formula, replace the cached value;
// `null` clears the cell's value entirely
function patch(xml, edits) {
  return xml.replace(/<c r="([A-Z]+\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (whole, ref, attrs, inner) => {
    if (!(ref in edits)) return whole;
    const v = edits[ref];
    const s = (attrs.match(/ s="(\d+)"/) || [])[1];
    const sAttr = s ? ` s="${s}"` : '';
    const f = inner ? (inner.match(/<f\b[^>]*>[\s\S]*?<\/f>|<f\b[^>]*\/>/) || [])[0] : null;
    if (v === null) return f ? `<c r="${ref}"${sAttr}>${f}</c>` : `<c r="${ref}"${sAttr}/>`;
    if (v && typeof v === 'object' && v.f !== undefined) {
      return `<c r="${ref}"${sAttr} t="n"><f aca="false">${xmlEsc(v.f)}</f><v>${v.v}</v></c>`;
    }
    if (typeof v === 'number') return `<c r="${ref}"${sAttr} t="n">${f || ''}<v>${v}</v></c>`;
    if (f) return `<c r="${ref}"${sAttr} t="str">${f}<v>${xmlEsc(v)}</v></c>`;
    return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
  });
}

const BLOCKS_33 = {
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
const SUBTOTAL_33 = new Set(Object.keys(BLOCKS_33).map(Number));
const normStr = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
const cellStr = cell => {
  const v = cell.value;
  if (v == null) return '';
  if (typeof v === 'object') {
    if ('richText' in v) return v.richText.map(t => t.text).join('');
    if ('result' in v) return v.result == null ? '' : String(v.result);
    if ('text' in v) return v.text;
    return '';
  }
  return String(v);
};
const colName = n => {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - m - 1) / 26; }
  return s;
};

(async () => {
  const file = process.argv[2];
  const day = parseInt(process.argv[3], 10);
  const monthLength = parseInt(process.argv[4], 10) || 30;
  if (!file || !day) { console.error('usage: node repair_report_workbook.js <workbook.xlsx> <day>'); process.exit(1); }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(file);
  const zip = await JSZip.loadAsync(fs.readFileSync(file));
  const report = [];
  const mytoStationRows = [];      // offtake rows that carry a station's MYTO allocation
  const mytoValues = {};           // and the values just written into them

  // ---- 0. 33KV Reading: feeder stats, HoS-based AA, station subtotals -----
  const feederStats = new Map();
  let ab84 = 0, peakTime84 = null, allocHours = null;
  const r33Part0 = await sheetPart(zip, '33KV Reading');
  const r33Ws0 = wb.getWorksheet('33KV Reading');
  if (r33Part0 && r33Ws0) {
    const edits33 = {};
    const rowHours = {};
    for (let r = 3; r <= 85; r++) {
      if (SUBTOTAL_33.has(r) || r === 84) continue;
      const fname = normStr(cellStr(r33Ws0.getCell('A' + r)));
      if (!fname) continue;
      const hrs = [];
      let sum = 0, cnt = 0, max = null, min = null, peakH = null;
      for (let i = 0; i < 24; i++) {
        const c = colName(2 + i);
        const raw = r33Ws0.getCell(c + r).value;
        const val = typeof raw === 'number' ? raw : (raw && typeof raw === 'object' && typeof raw.result === 'number' ? raw.result : null);
        hrs.push(val || 0);
        if (val !== null) {
          sum += val;
          if (val > 0) cnt++;
          if (max === null || val > max) { max = val; if (val > 0) peakH = i + 1; }
          if (min === null || val < min) min = val;
        }
      }
      rowHours[r] = hrs;
      if (r === 85) allocHours = hrs;
      const z = round(sum, 10);
      const aa = cnt > 0 ? round(sum / cnt, 10) : 0;
      const ab = max !== null ? round(max, 10) : 0;
      const ac = min !== null ? round(min, 10) : 0;
      const peakTime = (ab > 0 && peakH !== null) ? round(peakH / 24, 10) : null;
      feederStats.set(fname, { z, aa, ab, ac, ad: cnt, peakTime, hasNums: max !== null });
      if (max !== null) {
        edits33['Z' + r] = z;
        edits33['AA' + r] = aa;
        edits33['AB' + r] = ab;
        edits33['AC' + r] = ac;
        edits33['AD' + r] = cnt;
      }
    }
    for (const [subStr, leafRows] of Object.entries(BLOCKS_33)) {
      const sub = +subStr;
      let sumZ = 0, cntSub = 0;
      for (let i = 0; i < 24; i++) {
        const c = colName(2 + i);
        const hSum = round(leafRows.reduce((t, lr) => t + ((rowHours[lr] && rowHours[lr][i]) || 0), 0), 10);
        edits33[c + sub] = hSum;
        sumZ += hSum;
        if (hSum > 0) cntSub++;
      }
      edits33['Z' + sub] = round(sumZ, 10);
      edits33['AD' + sub] = cntSub;
      edits33['AA' + sub] = cntSub > 0 ? round(sumZ / cntSub, 10) : 0;
    }
    // Row 84 (TOTAL KAEDC) peak & peak hour
    let max84 = 0, pH84 = null;
    for (let i = 0; i < 24; i++) {
      const c = colName(2 + i);
      const v = numOf(r33Ws0, c + '84');
      if (v > max84) { max84 = v; pH84 = i + 1; }
    }
    ab84 = round(max84, 10);
    peakTime84 = pH84 !== null ? round(pH84 / 24, 10) : null;
    edits33.AB84 = ab84;
    zip.file(r33Part0, patch(await zip.file(r33Part0).async('string'), edits33));
  }

  // ---- 1. ledger scope --------------------------------------------------
  const lmName = 'Load Monitoring';
  const lmWs = wb.getWorksheet(lmName);
  const lmPart = await sheetPart(zip, lmName);
  if (lmWs && lmPart) {
    const lastRow = LEDGER_FIRST + day - 1;
    const edits = {};
    let cleared = 0;
    for (let r = lastRow + 1; r <= LEDGER_LAST; r++) {
      for (const col of [...CUR_COLS, ...MYTO_COLS]) {
        if (numOf(lmWs, col + r) !== 0) cleared++;
        edits[col + r] = null;
      }
    }
    // recompute everything that summed the whole block
    const sum = (col) => {
      let t = 0;
      for (let r = LEDGER_FIRST; r <= lastRow; r++) t += numOf(lmWs, col + r);
      return round(t, 6);
    };
    const act = CUR_COLS.map(sum);                       // B42:E42
    const myto = MYTO_COLS.map(sum);                     // B43:E43 reads H..K
    CUR_COLS.forEach((col, i) => {
      edits[col + '42'] = act[i];
      edits[col + '43'] = myto[i];
      edits[col + '44'] = round(act[i] - myto[i], 6);
      const pct = myto[i] ? act[i] / myto[i] : 0;
      if (col === 'F' && !myto[i]) { edits.F46 = null; edits.F45 = null; return; }   // guarded IF(..=0,"",..)
      edits[col + '46'] = round(pct, 10);
      edits[col + '45'] = pct > 1 ? 0 : round(1 - pct, 10);
    });
    const actTotal = round(act.reduce((a, b) => a + b, 0), 6);
    const mytoTotal = round(myto.reduce((a, b) => a + b, 0), 6);
    edits.B48 = round(actTotal / 1000, 6);
    edits.B49 = round(mytoTotal / 1000, 6);
    // month-to-date comparison cells
    let prev = 0;
    for (let r = LEDGER_FIRST; r <= lastRow; r++) for (const col of PREV_COLS) prev += numOf(lmWs, col + r);
    // the cumulative window must end on the report day; the Updated design was
    // cut from a day-10 workbook and froze these at SUM(B11:E20)
    edits.O3 = { f: `SUM(B11:F${lastRow})`, v: actTotal };
    edits.O4 = { f: `SUM(Q11:U${lastRow})`, v: round(prev, 6) };
    edits.O5 = round(actTotal - prev, 6);
    edits.P3 = round(actTotal / 1000, 6);
    edits.P4 = round(prev / 1000, 6);
    edits.P5 = round((actTotal - prev) / 1000, 6);

    zip.file(lmPart, patch(await zip.file(lmPart).async('string'), edits));
    report.push(`ledger scoped to day ${day} (${cleared} future cell(s) cleared, month-to-date ${actTotal.toFixed(2)} MWh)`);
  }

  // ---- 2. MYTO allocation column + Offtake bottom load-reading table ------
  const offName = 'Offtake and interruption';
  const offWs = wb.getWorksheet(offName);
  const offPart = await sheetPart(zip, offName);
  const mytoWs = wb.getWorksheet('MYTO');
  const mytoPart = await sheetPart(zip, 'MYTO');
  const mytoEdits = {};
  const allocSt = feederStats.get('ALLOCATION');
  if (mytoWs && mytoPart && allocHours && allocSt) {
    const MYTO_TOPS = [2, 12, 22, 30, 37, 48, 55, 59, 60, 61];
    for (let i = 0; i < 24; i++) {
      mytoEdits[colName(2 + i) + '65'] = round(allocHours[i], 10);
    }
    mytoEdits.Z65 = allocSt.z;
    mytoEdits.AA65 = allocSt.aa;
    for (const top of MYTO_TOPS) {
      const share = numOf(mytoWs, 'AB' + top) / 100;
      for (let i = 0; i < 24; i++) {
        mytoEdits[colName(2 + i) + top] = round(allocHours[i] * share, 10);
      }
      mytoEdits['Z' + top] = round(allocSt.z * share, 10);
      mytoEdits['AA' + top] = round(allocSt.aa * share, 10);
    }
    zip.file(mytoPart, patch(await zip.file(mytoPart).async('string'), mytoEdits));
  }
  if (offWs && offPart && mytoWs) {
    const xml = await zip.file(offPart).async('string');
    const edits = {};
    const filled = [];
    for (const m of xml.matchAll(/<c r="(C\d+)"[^>]*>\s*<f[^>]*>MYTO!(\$?[A-Z]+\$?\d+)<\/f>/g)) {
      const refMyto = m[2].replace(/\$/g, '');
      const v = (refMyto in mytoEdits) ? mytoEdits[refMyto] : numOf(mytoWs, refMyto);
      edits[m[1]] = round(v, 6);
      const rNum = +m[1].slice(1);
      const cell = offWs.getCell(m[1]);
      if (!cell.isMerged || (cell.master && cell.master.address === cell.address)) {
        mytoStationRows.push(rNum);
      }
      mytoValues[rNum] = round(v, 6);
      if (v) filled.push(m[1]);
    }
    // Locate the bottom offtake table (TRANSMISSION INTERFACE .. TOTAL KAEDC)
    let anchorRow = null, totalRow = null;
    offWs.eachRow({ includeEmpty: false }, (row, r) => {
      const a = normStr(cellStr(row.getCell(1)));
      const b = normStr(cellStr(row.getCell(2)));
      if (!anchorRow && a === 'TRANSMISSION INTERFACE') anchorRow = r;
      if (anchorRow && r > anchorRow && b === 'TOTAL KAEDC') totalRow = r;
    });
    const eVals = {};
    let hTotal = 0;
    if (anchorRow && totalRow && feederStats.size) {
      for (let r = anchorRow + 1; r < totalRow; r++) {
        const fname = normStr(cellStr(offWs.getCell('B' + r)));
        if (!fname) continue;
        const st = feederStats.get(fname);
        if (st && st.hasNums) {
          eVals[r] = st.aa;
          edits['E' + r] = st.aa;
          edits['F' + r] = st.ab;
          edits['G' + r] = st.peakTime !== null ? st.peakTime : '';
          edits['H' + r] = st.z;
          hTotal += st.z;
        } else {
          eVals[r] = 0;
          edits['G' + r] = '';
          edits['H' + r] = 0;
        }
      }
      // Station average offtake column D: SUM(E<start>:E<end>) or SUM(E<r>)
      for (const m of xml.matchAll(/<c r="D(\d+)"[^>]*>\s*<f[^>]*>SUM\(E(\d+)(?::E(\d+))?\)<\/f>/g)) {
        const dRow = +m[1], r1 = +m[2], r2 = m[3] ? +m[3] : r1;
        let s = 0;
        for (let k = r1; k <= r2; k++) s += (eVals[k] || 0);
        edits['D' + dRow] = round(s, 10);
      }
      edits['H' + totalRow] = round(hTotal, 10);
      edits['F' + totalRow] = ab84;
      if (peakTime84 !== null) edits['G' + totalRow] = peakTime84;
    }
    if (Object.keys(edits).length) {
      zip.file(offPart, patch(xml, edits));
      report.push(`MYTO allocation column: ${filled.length} cell(s) filled`);
    }
  }

  // ---- 4. 11KV Reading: average load over hours of supply ----------------
  const r11Part = await sheetPart(zip, '11KV Reading');
  const r11Ws = wb.getWorksheet('11KV Reading');
  if (r11Part && r11Ws) {
    const xml = await zip.file(r11Part).async('string');
    const edits = {};
    let fixed = 0;
    for (let r = 2; r <= r11Ws.rowCount; r++) {
      const feeder = r11Ws.getCell('B' + r).value;
      if (!feeder) continue;
      const hrs = numOf(r11Ws, 'AB' + r);
      const load = numOf(r11Ws, 'AC' + r);
      edits['AD' + r] = { f: `IFERROR(AC${r}/AB${r},0)`, v: hrs ? round(load / hrs, 6) : 0 };
      fixed++;
    }
    if (fixed) {
      zip.file(r11Part, patch(xml, edits));
      report.push(`11KV Reading: average load re-based on hours of supply (${fixed} feeder rows)`);
    }
  }

  // ---- 5. TOTAL KAEDC: every station row in the total --------------------
  if (offWs && offPart && mytoStationRows.length) {
    const xml = await zip.file(offPart).async('string');
    const totalM = xml.match(/<c r="C(\d+)"[^>]*>\s*<f[^>]*>SUM\(((?:C\d+\s*,\s*)+C\d+)\)<\/f>/);
    if (totalM) {
      const totalRow = +totalM[1];
      const listed = new Set(totalM[2].split(',').map(x => x.trim()));
      const missing = mytoStationRows.filter(r => !listed.has('C' + r));
      const edits = {};
      for (const col of ['C', 'D']) {
        const refs = mytoStationRows.map(r => col + r);
        const v = mytoStationRows.reduce((t, r) => {
          if (col === 'C' && mytoValues[r] !== undefined) return t + mytoValues[r];
          // read from current xml in zip since D was just patched
          const cm = xml.match(new RegExp(`<c r="${col}${r}"[^>]*>[\\s\\S]*?<v>([^<]+)<\\/v>`));
          return t + (cm ? parseFloat(cm[1]) || 0 : numOf(offWs, col + r));
        }, 0);
        edits[col + totalRow] = { f: `SUM(${refs.join(',')})`, v: round(v, 6) };
      }
      edits['E' + totalRow] = edits['D' + totalRow].v;
      zip.file(offPart, patch(xml, edits));
      report.push(`TOTAL KAEDC row ${totalRow}: ${mytoStationRows.length} station rows` +
        (missing.length ? `, added ${missing.map(r => 'row ' + r).join(', ')}` : '') +
        ` (MYTO ${edits['C' + totalRow].v} MW)`);
    }
  }

  // ---- 6. AO Energy: shares & cached VLOOKUP / SUMIFS values --------------
  const aoPart = await sheetPart(zip, 'AO Energy');
  const aoWs = wb.getWorksheet('AO Energy');
  if (aoPart && aoWs) {
    const rowsByFeeder = {};
    for (let r = 2; r <= aoWs.rowCount; r++) {
      const f = aoWs.getCell('C' + r).value;
      if (!f) continue;
      const key = String(f).trim().toUpperCase();
      (rowsByFeeder[key] = rowsByFeeder[key] || []).push(r);
    }
    const edits = {};
    const fixedFeeders = [];
    for (const [feeder, rows] of Object.entries(rowsByFeeder)) {
      const total = rows.reduce((t, r) => t + numOf(aoWs, 'F' + r), 0);
      if (rows.length === 1 && total > 0 && Math.abs(total - 1) > 0.001) {
        edits['F' + rows[0]] = 1;
        fixedFeeders.push(`${feeder} ${total} -> 1`);
      }
    }
    const aoSums = {};
    for (let r = 2; r <= 76; r++) {
      const fname = normStr(cellStr(aoWs.getCell('C' + r)));
      if (!fname) continue;
      const st = feederStats.get(fname);
      const dVal = st ? round(st.z, 10) : numOf(aoWs, 'D' + r);
      const fVal = edits['F' + r] !== undefined ? edits['F' + r] : numOf(aoWs, 'F' + r);
      const gVal = round(dVal * fVal, 10);
      edits['D' + r] = dVal;
      edits['G' + r] = gVal;
      const aoName = normStr(cellStr(aoWs.getCell('E' + r)));
      if (aoName) aoSums[aoName] = (aoSums[aoName] || 0) + gVal;
    }
    const jByRow = {};
    for (let r = 2; r <= 27; r++) {
      const aoName = normStr(cellStr(aoWs.getCell('I' + r)));
      if (!aoName) continue;
      const jVal = round(aoSums[aoName] || 0, 10);
      edits['J' + r] = jVal;
      jByRow[r] = jVal;
    }
    for (let r = 3; r <= 7; r++) if (jByRow[r - 1] !== undefined) edits['O' + r] = jByRow[r - 1];
    for (let r = 2; r <= 7; r++) if (jByRow[r + 1] !== undefined) edits['V' + r] = jByRow[r + 1];
    zip.file(aoPart, patch(await zip.file(aoPart).async('string'), edits));
    if (fixedFeeders.length) report.push(`AO Energy shares: ${fixedFeeders.join(', ')}`);
  }

  // ---- 7. BandHos: hours per month --------------------------------------
  const bhPart = await sheetPart(zip, 'BandHos');
  const bhWs = wb.getWorksheet('BandHos');
  if (bhPart && bhWs) {
    const edits = {};
    for (let r = 1; r <= 8; r++) {
      const band = bhWs.getCell('A' + r).value;
      const hrs = numOf(bhWs, 'B' + r);
      if (!band || !hrs) continue;
      edits['C' + r] = { f: `B${r}*${monthLength}`, v: hrs * monthLength };
    }
    if (Object.keys(edits).length) {
      zip.file(bhPart, patch(await zip.file(bhPart).async('string'), edits));
      report.push(`BandHos: monthly hours over ${monthLength} days`);
    }
  }

  // ---- 8. Detail1: the day's complied feeders ----------------------------
  const d1Part = await sheetPart(zip, 'Detail1');
  const scWs = wb.getWorksheet('Supply Compliance');
  if (d1Part && scWs) {
    const complied = [];
    for (let r = 2; r <= scWs.rowCount; r++) {
      const f11 = scWs.getCell('B' + r).value;
      const remark = scWs.getCell('G' + r).value;
      const text = remark && typeof remark === 'object' ? remark.result : remark;
      if (!f11 || String(text || '').trim().toLowerCase() !== 'complied') continue;
      complied.push({
        a: scWs.getCell('A' + r).value, b: f11, c: scWs.getCell('C' + r).value,
        d: scWs.getCell('D' + r).value, e: numOf(scWs, 'E' + r), f: numOf(scWs, 'F' + r),
      });
    }
    let xml = await zip.file(d1Part).async('string');
    const COLS = ['A', 'B', 'C', 'D', 'E', 'F', 'G'];
    const FIRST = 4;

    // The listing block is REBUILT, not patched. Two reasons:
    //   - patch() can only rewrite a <c> that already exists, and the template's
    //     rows are sparse (no A, no D on many of them). Writing a feeder name
    //     into a cell that is not in the XML dropped it silently.
    //   - the block was fixed at 96 rows, so a day where more feeders complied
    //     simply lost the overflow off the bottom of the sheet.
    const rowXmls = [...xml.matchAll(/<row r="(\d+)"([^>]*)>([\s\S]*?)<\/row>/g)]
      .map(m => ({ r: +m[1], attrs: m[2], inner: m[3], whole: m[0] }));
    const dataRows = rowXmls.filter(x => x.r >= FIRST);
    const blockLast = dataRows.length ? Math.max(...dataRows.map(x => x.r)) : FIRST - 1;

    // per-column style, taken from whichever style the template uses most often
    const styleOf = {};
    for (const col of COLS) {
      const tally = {};
      for (const row of dataRows)
        for (const m of row.inner.matchAll(new RegExp(`<c r="${col}${row.r}"([^>]*)`, 'g'))) {
          const st = (m[1].match(/ s="(\d+)"/) || [])[1];
          if (st) tally[st] = (tally[st] || 0) + 1;
        }
      const best = Object.entries(tally).sort((a, b) => b[1] - a[1])[0];
      if (best) styleOf[col] = best[0];
    }
    const rowAttrs = dataRows.length ? dataRows[dataRows.length - 1].attrs
      : ' customFormat="false" ht="14.25" hidden="false" customHeight="false" outlineLevel="0" collapsed="false"';

    const cellXml = (col, r, v) => {
      const sAttr = styleOf[col] ? ` s="${styleOf[col]}"` : '';
      if (v === null || v === undefined || v === '') return `<c r="${col}${r}"${sAttr}/>`;
      if (typeof v === 'number') return `<c r="${col}${r}"${sAttr} t="n"><v>${v}</v></c>`;
      return `<c r="${col}${r}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(v)}</t></is></c>`;
    };

    const last = Math.max(blockLast, FIRST + complied.length - 1);
    const built = {};
    for (let r = FIRST; r <= last; r++) {
      const x = complied[r - FIRST];
      const vals = x
        ? [x.a ?? '', x.b ?? '', x.c ?? '', x.d ?? '', x.e, x.f, 'Complied']
        : ['', '', '', '', null, null, ''];
      built[r] = `<row r="${r}"${rowAttrs}>` +
        COLS.map((c, i) => cellXml(c, r, typeof vals[i] === 'number' ? vals[i]
          : (vals[i] === null ? null : String(vals[i])))).join('') + '</row>';
    }
    // replace the rows that exist, append the ones that do not
    xml = xml.replace(/<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g,
      (whole, n) => (built[+n] ? built[+n] : whole));
    let appended = '';
    for (let r = blockLast + 1; r <= last; r++) appended += built[r];
    if (appended) xml = xml.replace('</sheetData>', appended + '</sheetData>');
    xml = xml.replace(/<dimension ref="A1:[A-Z]+\d+"\/>/, `<dimension ref="A1:G${last}"/>`);
    zip.file(d1Part, xml);

    // Table2 spans the block. A table whose ref stops short of its rows makes
    // Excel declare the file damaged, so it grows with the block.
    if (last > blockLast) {
      for (const name of Object.keys(zip.files)) {
        if (!/^xl\/tables\/table\d+\.xml$/.test(name)) continue;
        let t = await zip.file(name).async('string');
        if (!/displayName="Table2"/.test(t)) continue;
        t = t.replace(/ref="A3:G\d+"/g, `ref="A3:G${last}"`);
        zip.file(name, t);
        break;
      }
    }
    report.push(`Detail1: ${complied.length} complied feeder(s) listed in rows ${FIRST}-${FIRST + complied.length - 1}` +
      (last > blockLast ? ` (block grown from ${blockLast} to ${last})` : ''));
  }

  // ---- 3. HOURLY LOAD title & hours -------------------------------------
  const hlPart = await sheetPart(zip, 'HOURLY LOAD');
  if (hlPart) {
    const xml = await zip.file(hlPart).async('string');
    const before = xml;
    const timeEdits = { A1: `DAY ${day}`, B1: `DAY ${day}` };
    for (let h = 1; h <= 24; h++) {
      const hh = String(h).padStart(2, '0');
      timeEdits[`A${h + 2}`] = `${hh}:00`;
    }
    const patched = patch(xml, timeEdits);
    if (patched !== before) {
      zip.file(hlPart, patched);
      report.push(`HOURLY LOAD title set to DAY ${day} and hours formatted 01:00..24:00`);
    }
  }

  // ---- 9. Formula hygiene & Excel 365 #SPILL! prevention ------------------
  // Enforce row-relative formulas on Supply Compliance, Energy Analysis, AO Energy
  // and strip trailing commas from 33KV Reading formulas.
  {
    // Supply Compliance
    const scPart = await sheetPart(zip, 'Supply Compliance');
    if (scPart) {
      let sc = await zip.file(scPart).async('string');
      let changed = false;
      if (sc.includes('VLOOKUP(C:C,')) {
        sc = sc.replace(/<c r="E(\d+)"([^>]*?)><f[^>]*>VLOOKUP\(C:C,\s*BandHos!A:C,\s*2,\s*0\)<\/f>/g,
          (m, r, attrs) => `<c r="E${r}"${attrs}><f aca="false">VLOOKUP(C${r},BandHos!$A$1:$C$5,2,0)</f>`);
        changed = true;
      }
      if (sc.includes('VLOOKUP(B:B,')) {
        sc = sc.replace(/<c r="F(\d+)"([^>]*?)><f[^>]*>VLOOKUP\(B:B,\s*(&apos;|')11KV Reading(&apos;|')!B:AE,\s*27,\s*0\)<\/f>/g,
          (m, r, attrs) => `<c r="F${r}"${attrs}><f aca="false">VLOOKUP(B${r},&apos;11KV Reading&apos;!$B$2:$AE$250,27,0)</f>`);
        sc = sc.replace(/<c r="F(\d+)"([^>]*?)><f[^>]*>VLOOKUP\(B:B,\s*(&apos;|')33KV Reading(&apos;|')!A:AD,\s*30,\s*0\)<\/f>/g,
          (m, r, attrs) => `<c r="F${r}"${attrs}><f aca="false">VLOOKUP(B${r},&apos;33KV Reading&apos;!$A$2:$AD$100,30,0)</f>`);
        changed = true;
      }
      const g2m = sc.match(/<c r="G2"[^>]*>([\s\S]*?)<\/c>/);
      if (g2m && !g2m[1].includes('<f')) {
        const s = (g2m[0].match(/ s="(\d+)"/) || [])[1];
        const sAttr = s ? ` s="${s}"` : '';
        sc = sc.replace(/<c r="G2"[^>]*>[\s\S]*?<\/c>/,
          `<c r="G2"${sAttr} t="str"><f aca="false">IF(OR(F2&gt;E2,F2=E2),&quot;Complied&quot;,&quot;Not Complied&quot;)</f><v>Complied</v></c>`);
        changed = true;
      }
      if (/<row r="18[89]"|<row r="[2-9]\d\d"/.test(sc)) {
        sc = sc.replace(/<row r="(\d+)"[^>]*>[\s\S]*?<\/row>/g, (m, r) => +r > 187 ? '' : m);
        sc = sc.replace(/<row r="(\d+)"[^>]*\/>/g, (m, r) => +r > 187 ? '' : m);
        sc = sc.replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:L187"/>');
        changed = true;
      }
      if (changed) {
        zip.file(scPart, sc);
        report.push('Supply Compliance: row-relative formulas enforced');
      }
    }

    // Energy Analysis
    const eaPart = await sheetPart(zip, 'Energy Analysis');
    if (eaPart) {
      let ea = await zip.file(eaPart).async('string');
      let changed = false;
      for (let r = 2; r <= 73; r++) {
        const fClean = `IF(OR(A${r}=&quot;33KV GWAGWADA&quot;,A${r}=&quot;33KV KACHIA LEG&quot;,A${r}=&quot;33KV TURUNKU/IGABI LEG&quot;,A${r}=&quot;33KV DANMANI LEG&quot;),0,VLOOKUP(A${r},&apos;33KV Reading&apos;!$A$2:$Z$100,26,0))`;
        const re = new RegExp(`<c r="C${r}"([^>]*?)><f[^>]*>[\\s\\S]*?<\\/f>`, 'g');
        ea = ea.replace(re, (m, attrs) => `<c r="C${r}"${attrs}><f aca="false">${fClean}</f>`);
        changed = true;
      }
      for (let r = 82; r <= 204; r++) {
        const fClean = `VLOOKUP(A${r},&apos;11KV Reading&apos;!$B$2:$AD$250,28,0)`;
        const re = new RegExp(`<c r="C${r}"([^>]*?)><f[^>]*>[\\s\\S]*?<\\/f>`, 'g');
        ea = ea.replace(re, (m, attrs) => `<c r="C${r}"${attrs}><f aca="false">${fClean}</f>`);
        changed = true;
      }
      if (changed) {
        zip.file(eaPart, ea);
        report.push('Energy Analysis: row-relative formulas enforced');
      }
    }

    // AO Energy
    const aoPart = await sheetPart(zip, 'AO Energy');
    if (aoPart) {
      let ao = await zip.file(aoPart).async('string');
      for (let r = 2; r <= 76; r++) {
        const fClean = `VLOOKUP(C${r},&apos;33KV Reading&apos;!$A$2:$Z$100,26,0)`;
        const re = new RegExp(`<c r="D${r}"([^>]*?)><f[^>]*>[\\s\\S]*?<\\/f>`, 'g');
        ao = ao.replace(re, (m, attrs) => `<c r="D${r}"${attrs}><f aca="false">${fClean}</f>`);
      }
      zip.file(aoPart, ao);
      report.push('AO Energy: row-relative formulas enforced');
    }

    // 33KV Reading
    const r33Part = await sheetPart(zip, '33KV Reading');
    if (r33Part) {
      let r33 = await zip.file(r33Part).async('string');
      if (/,\s*\)/.test(r33)) {
        r33 = r33.replace(/<f([^>]*)>([\s\S]*?)<\/f>/g, (m, attrs, form) => {
          const fixed = form.replace(/,\s*\)/g, ')');
          return `<f${attrs}>${fixed}</f>`;
        });
        zip.file(r33Part, r33);
        report.push('33KV Reading: formula trailing commas cleaned');
      }
    }
  }

  // ---- 10. Dashboard drawing & chart maintenance --------------------------
  {
    const fnMatch = path.basename(file).match(/(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})/);
    let repDay = day;
    let repMonth = null;
    let repYear = null;
    const MONTH_NAMES = ['JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY',
      'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER'];
    if (fnMatch) {
      repDay = parseInt(fnMatch[1], 10);
      repMonth = fnMatch[2].toUpperCase();
      repYear = parseInt(fnMatch[3], 10);
    }
    const dDash = 'xl/drawings/drawing1.xml';
    if (zip.file(dDash) && repMonth && repYear) {
      let dxml = await zip.file(dDash).async('string');
      const dd = String(repDay).padStart(2, '0');
      const mm = String(MONTH_NAMES.indexOf(repMonth) + 1).padStart(2, '0');
      const targetDate = `${dd}-${mm}-${repYear}`;
      if (/\d{2}-\d{2}-\d{4}/.test(dxml)) {
        dxml = dxml.replace(/\d{2}-\d{2}-\d{4}/g, targetDate);
        zip.file(dDash, dxml);
        report.push(`Dashboard drawing date set to ${targetDate}`);
      }
    }

    // Chart 3 (Compliance to HoS) - verify category and series ranges exclude row 8 Total Result
    if (zip.file('xl/charts/chart3.xml')) {
      let c3 = await zip.file('xl/charts/chart3.xml').async('string');
      let changed = false;
      if (c3.includes('$I$3:$I$8')) {
        c3 = c3.replace(/\$I\$3:\$I\$8/g, '$I$3:$I$7');
        c3 = c3.replace(/\$J\$3:\$J\$8/g, '$J$3:$J$7');
        c3 = c3.replace(/\$K\$3:\$K\$8/g, '$K$3:$K$7');
        c3 = c3.replace(/<c:pt idx="5">[\s\S]*?<\/c:pt>/g, '');
        c3 = c3.replace(/<c:ptCount val="6"\/>/g, '<c:ptCount val="5"/>');
        changed = true;
      }
      if (changed) {
        zip.file('xl/charts/chart3.xml', c3);
        report.push('Chart 3 range bounded to exclude Total Result');
      }
    }

    // Chart 4 (Regional Load vs MYTO) - ensure MYTO bar color is Blue #2E75B6
    if (zip.file('xl/charts/chart4.xml')) {
      let c4 = await zip.file('xl/charts/chart4.xml').async('string');
      if (c4.includes('MYTO') && /<a:srgbClr val="ffffff"\/>|<a:srgbClr val="FFFFFF"\/>/.test(c4)) {
        c4 = c4.replace(/(<c:ser>[\s\S]*?<c:v>MYTO<\/c:v>[\s\S]*?<c:spPr>[\s\S]*?<a:srgbClr val=")[^"]+(")/, '$12E75B6$2');
        zip.file('xl/charts/chart4.xml', c4);
        report.push('Chart 4 MYTO series color enforced to #2E75B6');
      }
    }

    // Chart 5 (Hourly Load) - ensure categories are formatted as 01:00..24:00
    if (zip.file('xl/charts/chart5.xml')) {
      let c5 = await zip.file('xl/charts/chart5.xml').async('string');
      if (/0\.04166|0\.08333/.test(c5)) {
        let pts = '';
        for (let h = 1; h <= 24; h++) {
          const hh = String(h).padStart(2, '0');
          pts += `<c:pt idx="${h - 1}"><c:v>${hh}:00</c:v></c:pt>`;
        }
        c5 = c5.replace(/<c:strCache>[\s\S]*?<\/c:strCache>/, `<c:strCache><c:ptCount val="24"/>${pts}</c:strCache>`);
        zip.file('xl/charts/chart5.xml', c5);
        report.push('Chart 5 categories formatted as 01:00..24:00');
      }
    }

    // Chart 7 (33KV Energy %) & Chart 8 (11KV Energy %) - exclude row 7 Total Result
    if (zip.file('xl/charts/chart7.xml')) {
      let c7 = await zip.file('xl/charts/chart7.xml').async('string');
      let changed = false;
      if (c7.includes('$F$2:$F$7')) {
        c7 = c7.replace(/\$F\$2:\$F\$7/g, '$F$2:$F$6').replace(/\$G\$2:\$G\$7/g, '$G$2:$G$6');
        c7 = c7.replace(/<c:pt idx="(?:5|6)">[\s\S]*?<\/c:pt>/g, '');
        c7 = c7.replace(/<c:ptCount val="(?:6|7)"\/>/g, '<c:ptCount val="5"/>');
        changed = true;
      }
      if (changed) {
        zip.file('xl/charts/chart7.xml', c7);
        report.push('Chart 7 range bounded to exclude Total Result');
      }
    }
    if (zip.file('xl/charts/chart8.xml')) {
      let c8 = await zip.file('xl/charts/chart8.xml').async('string');
      let changed = false;
      if (c8.includes('$I$2:$I$7')) {
        c8 = c8.replace(/\$I\$2:\$I\$7/g, '$I$2:$I$6').replace(/\$J\$2:\$J\$7/g, '$J$2:$J$6');
        c8 = c8.replace(/<c:pt idx="(?:5|6)">[\s\S]*?<\/c:pt>/g, '');
        c8 = c8.replace(/<c:ptCount val="(?:6|7)"\/>/g, '<c:ptCount val="5"/>');
        changed = true;
      }
      if (changed) {
        zip.file('xl/charts/chart8.xml', c8);
        report.push('Chart 8 range bounded to exclude Total Result');
      }
    }
  }

  fs.writeFileSync(file, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`  ${path.basename(file)}: ${report.join(' | ') || 'nothing to repair'}`);
})().catch(e => { console.error('ERROR:', e.message); process.exit(1); });
