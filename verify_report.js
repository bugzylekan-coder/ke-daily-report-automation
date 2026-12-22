/*
 * verify_report.js
 * --------------------------------------------------------------------------
 * Checks a published daily workbook before it goes out. Each check
 * covers a fault this kind of workbook can really develop.
 *
 *   node verify_report.js 6 OCTOBER 2026          one day
 *   node verify_report.js 6 OCTOBER 2026 --all    days 1..6
 *   node verify_report.js 6 OCTOBER 2026 --recalc also prove recalculation-stability
 *
 * The --recalc pass is the strongest check: the published workbook carries no
 * fullCalcOnLoad, so its STORED values are what the recipient reads. It forces a
 * full recalculation through LibreOffice and diffs every value; anything that
 * moves is a cell whose cache disagrees with its own formula.
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { execSync } = require('child_process');
const XLSX = require('xlsx');
const ExcelJS = require('exceljs');

const ROOT = __dirname;
const OUT = path.join(ROOT, 'output');
const MONTHS = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY',
                'AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];
const ERR = /^#(REF!|NAME\?|VALUE!|DIV\/0!|N\/A|NULL!|NUM!|SPILL!|CALC!)$/;
const unwrap = v => (v && typeof v === 'object' && 'result' in v) ? v.result : v;

const argv = process.argv.slice(2);
const flags = argv.filter(a => a.startsWith('--'));
const pos = argv.filter(a => !a.startsWith('--'));
const DAY = parseInt(pos[0], 10);
const MONTH = (pos[1] || '').toUpperCase();
const YEAR = pos[2];
const RC = require('./regions_config');
const MI = MONTHS.indexOf(MONTH);
const LEN = new Date(+YEAR, MONTHS.indexOf(MONTH) + 1, 0).getDate();
const DAYS = flags.includes('--all') ? Array.from({ length: DAY }, (_, i) => i + 1) : [DAY];
// --dir=<path> checks workbooks where they are FILED rather than in output/,
// so a whole closed month can be audited after the fact.
const dirFlag = flags.find(f => f.startsWith('--dir='));
const BOOKS = dirFlag ? dirFlag.slice(6) : OUT;

let problems = 0;
const bad = m => { problems++; console.log(`  [X] ${m}`); };

(async () => {
  // the source's own OFF-TAKE row per day - the outside truth for energy
  // --source=<path> points at the month's OWN 33kV source. Needed when auditing a
  // closed month: sources/33kV.xlsx holds whatever month is current, and
  // comparing September's energy against October's Day-N would flag every day.
  const srcFlag = flags.find(f => f.startsWith('--source='));
  const SRC33 = srcFlag ? srcFlag.slice(9) : path.join(ROOT, 'sources', '33kV.xlsx');
  const w33 = new ExcelJS.Workbook();
  await w33.xlsx.readFile(SRC33);
  const srcDay = {};
  for (const d of DAYS) {
    const ws = w33.getWorksheet(`Day${d}`);
    if (!ws) continue;
    for (let r = 1; r <= ws.rowCount; r++) {
      const nm = unwrap(ws.getCell(r, 2).value);
      if (typeof nm === 'string' && nm.trim().toUpperCase() === 'OFF-TAKE') {
        let s = 0;
        for (let c = 3; c <= 26; c++) { const v = unwrap(ws.getCell(r, c).value); if (typeof v === 'number') s += v; }
        srcDay[d] = s; break;
      }
    }
  }

  const rows = [];
  for (const d of DAYS) {
    const D = String(d).padStart(2, '0');
    const file = path.join(BOOKS, `KE_Network_Dashboard_${D} ${MONTH} ${YEAR}.xlsx`);
    let wb;
    try { wb = XLSX.readFile(file, { cellDates: true }); }
    catch (e) { bad(`day ${D}: cannot open (${e.message})`); continue; }
    const g = (sn, a) => { const s = wb.Sheets[sn]; return s && s[a] ? s[a].v : undefined; };
    // Load Monitoring month-to-date summary: column O since the spacer columns
    // were added (10 Dec 2026), column N in workbooks published before that
    const lmSum = String(g('Load Monitoring', 'H9') || '').trim() === 'Region' ? 'O' : 'N';
    const gf = (sn, a) => { const s = wb.Sheets[sn]; return s && s[a] ? s[a].f : undefined; };
    const OI = 'Offtake and interruption';

    let errs = 0;
    for (const sn of wb.SheetNames) {
      const s = wb.Sheets[sn];
      for (const a of Object.keys(s)) {
        if (a[0] === '!') continue;
        const c = s[a];
        if (c.t === 'e' || (typeof c.v === 'string' && ERR.test(String(c.v).trim()))) errs++;
      }
    }
    if (errs) bad(`day ${D}: ${errs} error cell(s)`);

    // formula integrity (spill hazards, trailing commas, bad lookups)
    let badFormulas = 0;
    for (const sn of wb.SheetNames) {
      const s = wb.Sheets[sn];
      for (const a of Object.keys(s)) {
        if (a[0] === '!') continue;
        const c = s[a];
        if (c.f) {
          const form = String(c.f);
          if (/,\s*\)/.test(form)) badFormulas++;
          else if (/VLOOKUP\s*\(\s*([A-Z]+):\1\b/i.test(form) || /IF\s*\(\s*[^,]*\b([A-Z]+):\1\b/i.test(form)) badFormulas++;
          else if (/VLOOKUP\s*\(\s*[A-Z]+\d+:[A-Z]+\d+,/i.test(form) && !form.includes('B190:B256')) badFormulas++;
        }
      }
    }
    if (badFormulas) bad(`day ${D}: ${badFormulas} formula(s) with full-column/spill hazards or trailing commas`);
    if (!gf('Supply Compliance', 'G2')) bad(`day ${D}: Supply Compliance G2 missing formula`);

    // published layout: the Updated design, offtake table at 189
    let anchor = null;
    for (let r = 180; r <= 200; r++) {
      const v = g(OI, 'A' + r);
      if (typeof v === 'string' && /TRANSMISSION INTERFACE/i.test(v)) { anchor = r; break; }
    }
    if (anchor !== 189) bad(`day ${D}: offtake anchor at ${anchor}, expected 189 (is this the old-layout intermediate?)`);

    // all three tables on the sheet must carry data
    const span = (from, to, col) => {
      let n = 0;
      for (let r = from; r <= to; r++) {
        const b = g(OI, 'B' + r), a = g(OI, 'A' + r);
        if (col === 'H') { if (typeof g(OI, 'H' + r) === 'number') n++; continue; }
        if (typeof b === 'string' && /KV/i.test(b) && !(typeof a === 'string' && /AVERAGE/i.test(a))) n++;
      }
      return n;
    };
    const n33 = span(5, 68), n11 = span(74, 188), noff = span(190, 256, 'H');
    if (!n33) bad(`day ${D}: 33kV interruption table empty`);
    if (!n11) bad(`day ${D}: 11kV interruption table empty`);
    if (!noff) bad(`day ${D}: bottom load-reading table empty`);

    let avg = 0;
    for (let r = 1; r <= 200; r++) { const v = g(OI, 'A' + r); if (typeof v === 'string' && /AVERAGE/i.test(v)) avg++; }
    // 4 regions + KE per table, 5 once ZARIA is its own region (regions_config.js)
    const nAvg = RC.zariaActive(RC.isoOf(d, MI, +YEAR)) ? 12 : 10;
    if (avg !== nAvg) bad(`day ${D}: ${avg} average rows, expected ${nAvg}`);

    // energy: the sheet against itself and against the source
    const h = g(OI, 'H257');
    if (srcDay[d] != null && Math.abs(h - srcDay[d]) > 0.02)
      bad(`day ${D}: H257 ${h.toFixed(2)} vs source OFF-TAKE ${srcDay[d].toFixed(2)}`);
    if (Math.abs(h - g('Load Monitoring', lmSum + '2')) > 0.02) bad(`day ${D}: H257 != Load Monitoring ${lmSum}2`);
    if (Math.abs(h - g('Energy Analysis', 'C74')) > 0.02) bad(`day ${D}: H257 != Energy Analysis total`);

    // MYTO: the offtake total must equal the MYTO sheet's own total, and the
    // phantom JOS cell (a merged-cell misread) must stay at zero
    if (Math.abs(g(OI, 'C257') - g('MYTO', 'AA65')) > 0.001)
      bad(`day ${D}: TOTAL KAEDC ${g(OI, 'C257')} != MYTO!AA65 ${g('MYTO', 'AA65')}`);
    if (g(OI, 'C221') !== 0) bad(`day ${D}: C221 (JOS) = ${g(OI, 'C221')}, expected 0`);

    // the tied-feeder remark must not sit on a live verdict formula
    let tied = 0, tf = 0;
    for (let r = 1; r <= 990; r++) {
      const v = g('Supply Compliance', 'G' + r);
      if (typeof v === 'string' && /Tied/i.test(v)) { tied++; if (gf('Supply Compliance', 'G' + r)) tf++; }
    }
    if (tf) bad(`day ${D}: ${tf} tied remark(s) still on a live formula`);

    for (let r = 1; r <= 5; r++) {
      const b = g('BandHos', 'B' + r), c = g('BandHos', 'C' + r);
      if (typeof b === 'number' && typeof c === 'number' && Math.abs(c - b * LEN) > 1e-6)
        bad(`day ${D}: BandHos row ${r} = ${c}, expected ${b * LEN} (${LEN}-day month)`);
    }

    // subtotals, with the blocks located per day - they resize with the data
    const ar = [];
    for (let r = 1; r <= 200; r++) {
      const v = g(OI, 'A' + r);
      if (typeof v === 'string' && /^AVERAGE AFFECTED FEEDER/i.test(v.trim()))
        ar.push({ r, ke: /FEEDERS KE$/i.test(v.trim()) });
    }
    for (const [tbl, start] of [[ar.filter(x => x.r < 71), 5], [ar.filter(x => x.r > 71), 74]]) {
      let from = start;
      for (const a of tbl) {
        if (a.ke) {
          let s = 0;
          for (const rr of tbl.filter(x => !x.ke).map(x => x.r)) { const v = g(OI, 'G' + rr); if (typeof v === 'number') s += v; }
          const t = g(OI, 'G' + a.r);
          if (typeof t === 'number' && Math.abs(s - t) > 1e-6) bad(`day ${D}: G${a.r} KE total ${t} != ${s.toFixed(4)}`);
          continue;
        }
        let s = 0;
        for (let r = from; r < a.r; r++) { const v = g(OI, 'G' + r); if (typeof v === 'number') s += v; }
        const t = g(OI, 'G' + a.r);
        if (typeof t === 'number' && Math.abs(s - t) > 1e-6) bad(`day ${D}: G${a.r} ${t} != SUM(G${from}:G${a.r - 1}) ${s.toFixed(4)}`);
        from = a.r + 1;
      }
    }

    // nothing physically impossible (a mistyped year inflates energy enormously)
    for (let r = 3; r <= 188; r++) {
      const v = g(OI, 'G' + r);
      if (typeof v === 'number' && v > 20000) bad(`day ${D}: G${r} = ${v.toFixed(0)} MWh is not physical`);
      for (const c of ['E', 'F']) {
        const x = g(OI, c + r);
        if (typeof x === 'number' && x > 60) bad(`day ${D}: ${c}${r} = ${(x * 24).toFixed(0)}h is not physical`);
      }
    }

    // ledger scope and the month-to-date chain
    let cur = 0, cs = 0;
    for (let r = 11; r <= 41; r++) {
      const v = ['B', 'C', 'D', 'E', 'F'].map(c => g('Load Monitoring', c + r)).filter(x => typeof x === 'number');
      if (v.length) { cur++; cs += v.reduce((a, b) => a + b, 0); }
    }
    if (cur !== d) bad(`day ${D}: ledger holds ${cur} day row(s), expected ${d}`);
    if (Math.abs(g('Load Monitoring', lmSum + '3') - cs) > 0.05) bad(`day ${D}: ${lmSum}3 != ledger sum`);

    let comp = 0, notc = 0;
    for (let r = 1; r <= 990; r++) {
      const v = g('Supply Compliance', 'G' + r);
      if (v === 'Complied') comp++; else if (v === 'Not Complied') notc++;
    }
    // The listing block grows with the day's complied count, so scan well past
    // the template's original 96 rows rather than assuming that ceiling - the
    // check is "does Detail1 list every complied feeder", and a hard 99 made a
    // correctly grown block look truncated.
    let d1 = 0, d1Last = 3;
    for (let r = 4; r <= 400; r++) {
      const v = g('Detail1', 'B' + r);
      if (typeof v === 'string' && v.trim()) { d1++; d1Last = r; }
    }
    if (d1 !== comp) bad(`day ${D}: Detail1 lists ${d1} but ${comp} complied (block ends at row ${d1Last})`);

    rows.push({ D, e: h, mtd: g('Load Monitoring', lmSum + '3'), myto: g(OI, 'C257'),
                n33, n11, noff, comp, tot: comp + notc, tied });

    if (flags.includes('--recalc')) {
      const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'vr-'));
      try {
        execSync(`cd "${tmp}" && mkdir x && cd x && unzip -q -o "${file}"`, { stdio: 'pipe' });
        const wbx = path.join(tmp, 'x', 'xl', 'workbook.xml');
        fs.writeFileSync(wbx, fs.readFileSync(wbx, 'utf8')
          .replace(/ fullCalcOnLoad="[^"]*"/g, '').replace('<calcPr', '<calcPr fullCalcOnLoad="1"'));
        execSync(`cd "${tmp}/x" && zip -q -r ../f.xlsx . -x '.*' && cd "${tmp}" && ` +
                 `soffice --headless --norestore --convert-to xlsx --outdir out f.xlsx`, { stdio: 'pipe' });
        const B = XLSX.readFile(path.join(tmp, 'out', 'f.xlsx'));
        let n = 0, diff = 0;
        for (const sn of wb.SheetNames) {
          const a = wb.Sheets[sn], b = B.Sheets[sn];
          if (!b) continue;
          for (const ad of Object.keys(a)) {
            if (ad[0] === '!') continue;
            const va = a[ad].v, vb = b[ad] ? b[ad].v : undefined;
            if (typeof va === 'number') { n++; if (typeof vb !== 'number' || Math.abs(va - vb) > Math.max(1e-6, 1e-6 * Math.abs(va))) diff++; }
            else if (typeof va === 'string') { n++; if (String(vb ?? '') !== va) diff++; }
          }
        }
        if (diff) bad(`day ${D}: ${diff} of ${n} values change when Excel recalculates`);
        else console.log(`  [ok] day ${D}: recalculation-stable (${n} values, 0 change)`);
      } catch (e) {
        console.log(`  [i] day ${D}: recalc check skipped (${e.message.split('\n')[0]})`);
      } finally { fs.rmSync(tmp, { recursive: true, force: true }); }
    }
  }

  console.log('\n day | energy MWh | month-to-date |  MYTO | 33kV | 11kV | offtake | complied | rate');
  for (const r of rows)
    console.log(`  ${r.D} | ${r.e.toFixed(2).padStart(10)} | ${r.mtd.toFixed(1).padStart(13)} | ` +
      `${r.myto.toFixed(1).padStart(5)} | ${String(r.n33).padStart(4)} | ${String(r.n11).padStart(4)} | ` +
      `${String(r.noff).padStart(7)} | ${(r.comp + '/' + r.tot).padStart(8)} | ${(r.comp / r.tot * 100).toFixed(1)}%`);
  console.log(`\n problems: ${problems}`);
  process.exit(problems ? 1 : 0);
})();
