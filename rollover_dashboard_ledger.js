#!/usr/bin/env node
/**
 * MONTH ROLLOVER for template/KE_Network_Dashboard_TEMPLATE.xlsx
 *
 * The Load Monitoring sheet (sheet6) carries a 4-block running ledger, rows 11..41
 * (day 1..31), which populate_dashboard.js ACCUMULATES into the template day by day:
 *
 *     B:F  current-month Actual      I:M   current-month Myto
 *     Q:U  previous-month Actual     X:AB  previous-month Myto
 *     (G and V are blank spacer columns; letters from regions_config.js LM)
 *
 * At month rollover the current month becomes the previous month:
 *     Q:U <- B:F      X:AB <- I:M      then B:F and I:M are cleared.
 *
 * extract.js reads cols 2-6 (current MTD) and 17-21 (previous MTD); O3/O4 on the same
 * sheet are SUM(B11:F<end>) / SUM(Q11:U<end>) and are re-ranged by populate_dashboard.js
 * on every run, so nothing else needs touching.
 *
 * Month NAMES are not touched: the ledger headings live in sharedStrings and are
 * rewritten per-report by updateTitleDates() in populate_dashboard.js (template keeps
 * its generic June/May wording; only the dated OUTPUT copies get real month names).
 *
 * Edits the worksheet XML in the zip via JSZip so charts and pivot tables survive.
 * NEVER re-save this workbook through ExcelJS.
 *
 * Usage:  node rollover_dashboard_ledger.js [--apply]
 *         (without --apply it is a dry run and writes nothing)
 */
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

const ROOT = __dirname;
const TEMPLATE = path.join(ROOT, 'template', 'KE_Network_Dashboard_TEMPLATE.xlsx');
const SHEET_LM = 'xl/worksheets/sheet6.xml';

const ROW_FIRST = 11, ROW_LAST = 41;
// KADUNA, ZAMFARA, SOKOTO, KEBBI, ZARIA (ZARIA = column F/M/U/AB from 2026-12-09)
const { LM } = require('./regions_config');
const SRC_ACT = LM.ACT, DST_ACT = LM.PACT;
const SRC_MYT = LM.MYT, DST_MYT = LM.PMYT;

const APPLY = process.argv.includes('--apply');

// numeric value of a cell ref, or null when blank/absent
function readNum(xml, ref) {
  const m = xml.match(new RegExp(`<c r="${ref}"[^>]*?(?:/>|>([\\s\\S]*?)</c>)`));
  if (!m || !m[1]) return null;
  const v = m[1].match(/<v>([^<]*)<\/v>/);
  if (!v) return null;
  const n = Number(v[1]);
  return Number.isFinite(n) ? n : null;
}

// write a number into a cell, preserving its style; returns [xml, ok]
function writeNum(xml, ref, value) {
  const re = new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`);
  const m = xml.match(re);
  if (!m) return [xml, false];
  const sMatch = m[1] && m[1].match(/ s="(\d+)"/);
  const s = sMatch ? ` s="${sMatch[1]}"` : '';
  return [xml.replace(re, `<c r="${ref}"${s}><v>${value}</v></c>`), true];
}

// blank a cell but keep its style (so the block keeps its formatting/borders)
function clearCell(xml, ref) {
  const re = new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`);
  const m = xml.match(re);
  if (!m) return [xml, false];
  const sMatch = m[1] && m[1].match(/ s="(\d+)"/);
  const s = sMatch ? ` s="${sMatch[1]}"` : '';
  return [xml.replace(re, `<c r="${ref}"${s}/>`), true];
}

(async () => {
  const zip = await JSZip.loadAsync(fs.readFileSync(TEMPLATE));
  let xml = await zip.file(SHEET_LM).async('string');

  // ---- 1. snapshot what is there now --------------------------------------
  const snap = [];
  for (let r = ROW_FIRST; r <= ROW_LAST; r++) {
    snap.push({
      row: r,
      day: r - 10,
      act: SRC_ACT.map(c => readNum(xml, c + r)),
      myt: SRC_MYT.map(c => readNum(xml, c + r)),
      oldPrevAct: DST_ACT.map(c => readNum(xml, c + r)),
    });
  }
  const sum = a => a.reduce((s, v) => s + (v || 0), 0);
  const curDays = snap.filter(x => x.act.some(v => v != null)).length;
  const prevDays = snap.filter(x => x.oldPrevAct.some(v => v != null)).length;
  console.log(`Ledger before: current-month Actual has ${curDays} day-rows ` +
              `(total ${sum(snap.flatMap(x => x.act)).toFixed(1)} MWh); ` +
              `previous-month Actual has ${prevDays} day-rows ` +
              `(total ${sum(snap.flatMap(x => x.oldPrevAct)).toFixed(1)} MWh).`);
  if (curDays === 0) {
    console.error('!! Current-month block is already empty — rollover appears to have run. Aborting.');
    process.exit(1);
  }

  // ---- 2. shift current -> previous ---------------------------------------
  let moved = 0, missing = [];
  for (const s of snap) {
    for (let i = 0; i < SRC_ACT.length; i++) {
      for (const [val, dst] of [[s.act[i], DST_ACT[i]], [s.myt[i], DST_MYT[i]]]) {
        const ref = dst + s.row;
        if (val == null) { const [x, ok] = clearCell(xml, ref); xml = x; if (!ok) missing.push(ref); continue; }
        const [x, ok] = writeNum(xml, ref, val);
        xml = x;
        if (ok) moved++; else missing.push(ref);
      }
    }
  }

  // ---- 3. clear the current-month blocks ----------------------------------
  let cleared = 0;
  for (const s of snap) {
    for (const col of [...SRC_ACT, ...SRC_MYT]) {
      const [x, ok] = clearCell(xml, col + s.row);
      xml = x;
      if (ok) cleared++; else missing.push(col + s.row);
    }
  }

  console.log(`Shifted ${moved} values into the previous-month blocks; cleared ${cleared} current-month cells.`);
  if (missing.length) console.warn(`  ! ${missing.length} cell refs not present in sheet XML: ${missing.slice(0, 12).join(', ')}${missing.length > 12 ? ' ...' : ''}`);

  // ---- 4. verify on the modified XML --------------------------------------
  const newCur = [], newPrev = [];
  for (let r = ROW_FIRST; r <= ROW_LAST; r++) {
    newCur.push(...SRC_ACT.map(c => readNum(xml, c + r)), ...SRC_MYT.map(c => readNum(xml, c + r)));
    newPrev.push(...DST_ACT.map(c => readNum(xml, c + r)));
  }
  const leftover = newCur.filter(v => v != null).length;
  console.log(`After : current-month cells still holding a value = ${leftover} (expect 0); ` +
              `previous-month Actual total = ${sum(newPrev).toFixed(1)} MWh ` +
              `(expect ${sum(snap.flatMap(x => x.act)).toFixed(1)}).`);

  if (!APPLY) { console.log('\nDRY RUN — nothing written. Re-run with --apply to commit.'); return; }
  if (leftover) { console.error('!! Current-month block not fully cleared — refusing to write.'); process.exit(1); }

  const bak = TEMPLATE.replace(/\.xlsx$/, `.backup-pre-september-rollover.xlsx`);
  if (!fs.existsSync(bak)) { fs.copyFileSync(TEMPLATE, bak); console.log('Backup ->', path.basename(bak)); }

  zip.file(SHEET_LM, xml);
  fs.writeFileSync(TEMPLATE, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log('Template ledger rolled over ->', path.basename(TEMPLATE));
})().catch(e => { console.error(e.stack || e.message); process.exit(1); });
