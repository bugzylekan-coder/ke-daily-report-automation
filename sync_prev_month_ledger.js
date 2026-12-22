/*
 * sync_prev_month_ledger.js
 * --------------------------------------------------------------------------
 * Copies given day rows of the CURRENT-month ledger (B:F) out of one template
 * and into the PREVIOUS-month block (Q:U, regions_config.js LM) of another.
 *
 *   node sync_prev_month_ledger.js --from <sep.xlsx> --to <oct.xlsx> --days 15,22,23,26 [--apply]
 *
 * Needed when a closed month's frozen ledger is corrected after the rollover
 * has already copied it into the new month's previous-month block: without this
 * the new month's "same period last month" comparison keeps the old figures.
 *
 * Edits the worksheet XML in place through JSZip. Never re-save this workbook
 * through ExcelJS - it would strip the charts and pivot caches.
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const JSZip = require('jszip');

const SHEET_LM = 'xl/worksheets/sheet6.xml';       // Load Monitoring
const CUR = ['B', 'C', 'D', 'E', 'F'];             // current-month actual
const PREV = require('./regions_config').LM.PACT;  // previous-month actual (Q..U)
const REGIONS = ['KADUNA', 'ZAMFARA', 'SOKOTO', 'KEBBI', 'ZARIA'];

const arg = n => { const i = process.argv.indexOf(n); return i < 0 ? null : process.argv[i + 1]; };
const FROM = arg('--from'), TO = arg('--to');
const DAYS = (arg('--days') || '').split(',').map(x => parseInt(x, 10)).filter(Boolean);
const APPLY = process.argv.includes('--apply');
if (!FROM || !TO || !DAYS.length) {
  console.error('usage: --from <x.xlsx> --to <y.xlsx> --days 15,22 [--apply]');
  process.exit(2);
}

function readNum(xml, ref) {
  const m = xml.match(new RegExp(`<c r="${ref}"[^>]*?(?:/>|>([\\s\\S]*?)</c>)`));
  if (!m || !m[1]) return null;
  const v = m[1].match(/<v>([^<]*)<\/v>/);
  if (!v) return null;
  const n = Number(v[1]);
  return Number.isFinite(n) ? n : null;
}
function writeNum(xml, ref, value) {
  const re = new RegExp(`<c r="${ref}"([^>]*?)(/>|>[\\s\\S]*?</c>)`);
  const m = xml.match(re);
  if (!m) return [xml, false];
  const sMatch = m[1] && m[1].match(/ s="(\d+)"/);
  const s = sMatch ? ` s="${sMatch[1]}"` : '';
  return [xml.replace(re, `<c r="${ref}"${s}><v>${value}</v></c>`), true];
}

(async () => {
  const srcXml = await (await JSZip.loadAsync(fs.readFileSync(FROM))).file(SHEET_LM).async('string');
  const zip = await JSZip.loadAsync(fs.readFileSync(TO));
  let xml = await zip.file(SHEET_LM).async('string');

  let changed = 0, missing = 0;
  console.log(`from: ${FROM}\n  to: ${TO}\n`);
  for (const d of DAYS) {
    const row = 10 + d;
    const from = CUR.map(c => readNum(srcXml, c + row));
    const before = PREV.map(c => readNum(xml, c + row));
    // ZARIA (F) is blank before 2026-12-09, so only the first four must be present
    if (from.slice(0, 4).some(v => v === null)) { console.log(`  day ${d} (row ${row}): source row incomplete, skipped`); missing++; continue; }
    for (let i = 0; i < CUR.length; i++) {
      if (from[i] === null) continue;
      const [next, ok] = writeNum(xml, PREV[i] + row, from[i]);
      if (!ok) { missing++; continue; }
      xml = next;
    }
    const sum = a => a.reduce((x, y) => x + (y || 0), 0);
    console.log(`  day ${d} (row ${row}): ${sum(before).toFixed(2)} -> ${sum(from).toFixed(2)} MWh   ` +
      REGIONS.map((r, i) => `${r} ${(before[i] || 0).toFixed(1)}->${(from[i] || 0).toFixed(1)}`).join('  '));
    changed++;
  }

  const tot = col => { let t = 0; for (let r = 11; r <= 41; r++) { const v = readNum(xml, col + r); if (v) t += v; } return t; };
  const prevTotal = PREV.reduce((t, c) => t + tot(c), 0);
  console.log(`\n  previous-month block total after edit: ${prevTotal.toFixed(1)} MWh`);
  console.log(`  rows updated: ${changed}${missing ? `, cells not found: ${missing}` : ''}`);

  if (!APPLY) { console.log('\nDRY RUN - re-run with --apply to commit.'); return; }
  fs.copyFileSync(TO, TO.replace(/\.xlsx$/, '.backup-pre-prevmonth-sync.xlsx'));
  zip.file(SHEET_LM, xml);
  fs.writeFileSync(TO, await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  console.log(`\nwritten -> ${TO}`);
})().catch(e => { console.error(e.stack || e.message); process.exit(1); });
