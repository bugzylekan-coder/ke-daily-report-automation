/*
 * run_daily_pipeline.js
 * --------------------------------------------------------------------------
 * End-to-End Daily Operations Pipeline for Kaduna Electric
 *
 * Runs all required daily steps in strict sequence:
 *   1. Uses prepared Drive sources with --sources-ready, or imports Downloads
 *   2. Validates source data completeness (all 24 hours required)
 *   3. Populates daily dashboard workbook (populate_dashboard.js)
 *   4. Generates HTML and email report (generate_report.js)
 *   5. Synchronizes monthly interruptions raw data workbook (update_interruptions.js)
 *   6. Synchronizes monthly energy alignment workbook (populate_energy_alignment.js)
 *   7. Populates monthly feeder availability (hours of supply) cumulative report (populate_feeder_availability.js)
 *
 * Usage:
 *   node run_daily_pipeline.js [day] [MONTH] [YEAR] [--force-ledger] [--sources-ready]
 *   e.g. node run_daily_pipeline.js 13 AUGUST 2026
 * --------------------------------------------------------------------------
 */
const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const os = require('os');
const { fetch33kVInterruptions } = require('./fetch_33kv_interruptions');

const ROOT = __dirname;
const SRC_DIR = path.join(ROOT, 'sources');
const AREA_DIR = path.join(SRC_DIR, 'area_sheets');
const OUT_DIR = path.join(ROOT, 'output');
const INTER_DIR = path.join(OUT_DIR, 'intermediate');
const DL_DIR = path.join(os.homedir(), 'Downloads');

const MONTHS = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY',
                'AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'];

// Parse CLI args
const forceLedger = process.argv.includes('--force-ledger');
const sourcesReady = process.argv.includes('--sources-ready');
const cleanArgs = process.argv.slice(2).filter(a => a !== '--force-ledger' && a !== '--sources-ready');

let targetDay, targetMonth, targetYear;
if (cleanArgs.length >= 3) {
  targetDay = parseInt(cleanArgs[0], 10);
  targetMonth = cleanArgs[1].toUpperCase();
  targetYear = parseInt(cleanArgs[2], 10);
} else {
  const yest = new Date();
  yest.setDate(yest.getDate() - 1);
  targetDay = yest.getDate();
  targetMonth = MONTHS[yest.getMonth()];
  targetYear = yest.getFullYear();
}

console.log('======================================================================');
console.log(`KADUNA ELECTRIC - DAILY OPERATIONS PIPELINE: ${targetDay} ${targetMonth} ${targetYear}`);
console.log('======================================================================\n');

let latestAreaZip = null;

const safeCopyFile = (src, dst) => {
  try {
    if (fs.existsSync(dst)) {
      try { fs.unlinkSync(dst); } catch (e) {
        const tmp = dst + '.' + Date.now() + '.bak';
        try { fs.renameSync(dst, tmp); try { fs.unlinkSync(tmp); } catch (_) {} } catch (_) {}
      }
    }
    fs.copyFileSync(src, dst);
  } catch (err) {
    execSync(`cmd /c copy /y "${src}" "${dst}"`, { stdio: 'ignore' });
  }
};

async function setupSources() {
  console.log('--- Step 1: Checking and fetching fresh source files ---');
  // 1a. Feed 33kV Interruption from Google Sheet (ID from config.local.json)
  try {
    await fetch33kVInterruptions();
  } catch (err) {
    console.warn(`  ⚠️ Warning on 33kV interruption fetch: ${err.message}`);
  }

  // 1b. Check Downloads for 33kV and 11kV load reading files & area sheets zip
  if (fs.existsSync(DL_DIR)) {
    const files = fs.readdirSync(DL_DIR);
    const findLatest = (pattern) => {
      const matches = files.filter(f => pattern.test(f)).map(f => {
        const full = path.join(DL_DIR, f);
        return { file: full, name: f, mtime: fs.statSync(full).mtimeMs };
      }).sort((a, b) => b.mtime - a.mtime);
      return matches.length > 0 ? matches[0] : null;
    };

    const latest33 = findLatest(/33kV_LOAD_READING.*\.xlsx$/i);
    const latest11 = findLatest(/11KV LOAD READING.*\.xlsx$/i);
    const monthRegex = new RegExp(`^${targetMonth}\\s+${targetYear}.*\\.zip$`, 'i');
    latestAreaZip = findLatest(monthRegex);

    if (latest33) {
      safeCopyFile(latest33.file, path.join(SRC_DIR, '33kV.xlsx'));
      console.log(`  ✓ Copied 33kV source: ${latest33.name}`);
    }
    if (latest11) {
      safeCopyFile(latest11.file, path.join(SRC_DIR, '11kV.xlsx'));
      console.log(`  ✓ Copied 11kV source: ${latest11.name}`);
    }
  }
}

// 2. Validate source data completeness
console.log('\n--- Step 2: Validating Source Data Completeness ---');

// The load-reading sheets pull their hours in with IMPORTRANGE, which Google
// exports as IFERROR(__xludf.DUMMYFUNCTION(...), <last computed value>). ExcelJS
// hands those back as { formula, result }, so a plain typeof check counts almost
// nothing and the "unusually low" warning fires on a perfectly good file. Read
// the cached result, the same way populate_dashboard.js does.
const cellNum = cell => {
  const v = cell.value;
  const n = (v && typeof v === 'object' && 'result' in v) ? v.result : v;
  return typeof n === 'number' ? n : null;
};
const cellText = cell => {
  const v = cell.value;
  const t = (v && typeof v === 'object' && 'result' in v) ? v.result : v;
  return t == null ? '' : String(t);
};

async function unpackAreaZip() {
  if (!latestAreaZip) return;
  if (!fs.existsSync(AREA_DIR)) fs.mkdirSync(AREA_DIR, { recursive: true });
  const zip = await JSZip.loadAsync(fs.readFileSync(latestAreaZip.file));
  let count = 0;
  for (const [entryPath, entry] of Object.entries(zip.files)) {
    if (entry.dir || !/\.xlsx$/i.test(entryPath)) continue;
    const base = path.basename(entryPath);
    const shortName = base
      .replace(/\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}\.xlsx$/i, '')
      .trim()
      .toUpperCase()
      .replace(/\s+/g, '_') + '.xlsx';
    const buf = await entry.async('nodebuffer');
    fs.writeFileSync(path.join(AREA_DIR, shortName), buf);
    count++;
  }
  console.log(`  ✓ Extracted ${count} area interruption sheets from: ${latestAreaZip.name}`);
}

async function validateSources() {
  const wb33 = new ExcelJS.Workbook();
  await wb33.xlsx.readFile(path.join(SRC_DIR, '33kV.xlsx'));
  const dayTab33 = `Day${targetDay}`;
  const ws33 = wb33.getWorksheet(dayTab33);
  if (!ws33) {
    throw new Error(`Sheet ${dayTab33} NOT found in sources/33kV.xlsx!`);
  }

  let nonZero33 = 0;
  for (let r = 4; r <= ws33.rowCount; r++) {
    const feeder = cellText(ws33.getCell(r, 2));
    if (!feeder || feeder.toUpperCase().includes('TOTAL')) continue;
    for (let c = 3; c <= 26; c++) {
      const val = cellNum(ws33.getCell(r, c));
      if (val > 0) nonZero33++;
    }
  }
  console.log(`  ✓ 33kV ${dayTab33} non-zero readings: ${nonZero33}`);
  if (nonZero33 < 800) {
    console.warn(`  ⚠️ WARNING: 33kV readings count (${nonZero33}) is unusually low (expected ~1,200+ for full 24h).`);
  }

  const wb11 = new ExcelJS.Workbook();
  await wb11.xlsx.readFile(path.join(SRC_DIR, '11kV.xlsx'));
  const dayTab11 = `Day${targetDay}`;
  const ws11 = wb11.getWorksheet(dayTab11);
  if (!ws11) {
    throw new Error(`Sheet ${dayTab11} NOT found in sources/11kV.xlsx!`);
  }

  let nonZero11 = 0;
  for (let r = 2; r <= ws11.rowCount; r++) {
    const feeder = cellText(ws11.getCell(r, 3));
    if (!feeder || feeder.toUpperCase().includes('TOTAL')) continue;
    for (let c = 5; c <= 28; c++) {
      const val = cellNum(ws11.getCell(r, c));
      if (val > 0) nonZero11++;
    }
  }
  console.log(`  ✓ 11kV ${dayTab11} non-zero readings: ${nonZero11}`);
  if (nonZero11 < 900) {
    console.warn(`  ⚠️ WARNING: 11kV readings count (${nonZero11}) is unusually low (expected ~1,400+ for full 24h).`);
  }
}

(async () => {
  try {
    if (sourcesReady) {
      console.log('--- Step 1: Using freshly prepared Google Drive sources ---');
    } else {
      await setupSources();
      await unpackAreaZip();
    }
    await validateSources();

    const D = targetDay.toString().padStart(2, '0');
    const monthLength = new Date(targetYear, MONTHS.indexOf(targetMonth) + 1, 0).getDate();
    const srcBook = path.join(OUT_DIR, `KE_Network_Dashboard_${D} ${targetMonth} ${targetYear}.xlsx`);
    const updBook = path.join(OUT_DIR, `KE_Network_Dashboard_Updated_${D} ${targetMonth} ${targetYear}.xlsx`);

    // 3. Populate Dashboard (old-layout intermediate + ledger)
    console.log('\n--- Step 3: Populating Daily Dashboard Workbook ---');
    const popCmd = `node populate_dashboard.js ${targetDay} ${targetMonth} ${targetYear} ${forceLedger ? '--force-ledger' : ''}`;
    console.log(`  Executing: ${popCmd}`);
    execSync(popCmd, { cwd: ROOT, stdio: 'inherit' });

    // 4. Generate Reports (HTML & Email read the old-layout workbook)
    console.log('\n--- Step 4: Generating HTML Dashboard & Email Report ---');
    const repCmd = `node generate_report.js ${targetDay} ${targetMonth} ${targetYear}`;
    console.log(`  Executing: ${repCmd}`);
    execSync(repCmd, { cwd: ROOT, stdio: 'inherit' });

    // 4b. Repair the Energy Analysis sheet of the intermediate workbook
    console.log('\n--- Step 4b: Repairing Energy Analysis percentages ---');
    const eaFixCmd = `node fix_energy_analysis.js "${srcBook}"`;
    console.log(`  Executing: ${eaFixCmd}`);
    execSync(eaFixCmd, { cwd: ROOT, stdio: 'inherit' });

    // 4c. Repair ledger scope / MYTO column / titles on the intermediate workbook
    console.log('\n--- Step 4c: Repairing ledger scope / MYTO column / titles ---');
    const repairCmd = `node repair_report_workbook.js "${srcBook}" ${targetDay} ${monthLength}`;
    console.log(`  Executing: ${repairCmd}`);
    execSync(repairCmd, { cwd: ROOT, stdio: 'inherit' });

    // 4d. Transplant into the Updated design, fill 33kV+11kV interruption tables, repair & publish
    console.log('\n--- Step 4d: Building & Publishing Updated Layout Workbook ---');
    execSync(`node build_updated_report.js ${targetDay} ${targetMonth} ${targetYear}`, { cwd: ROOT, stdio: 'inherit' });
    execSync(`node populate_new_interruptions.js ${targetDay} ${targetMonth} ${targetYear} --truncate --in "${updBook}" --out "${updBook}"`, { cwd: ROOT, stdio: 'inherit' });
    execSync(`node repair_report_workbook.js "${updBook}" ${targetDay} ${monthLength}`, { cwd: ROOT, stdio: 'inherit' });
    if (!fs.existsSync(INTER_DIR)) fs.mkdirSync(INTER_DIR, { recursive: true });
    fs.copyFileSync(srcBook, path.join(INTER_DIR, path.basename(srcBook)));
    fs.renameSync(updBook, srcBook);
    console.log(`  ✓ Published Updated workbook -> ${path.relative(ROOT, srcBook)}`);
    execSync(`node verify_report.js ${targetDay} ${targetMonth} ${targetYear}`, { cwd: ROOT, stdio: 'inherit' });

    // 5. Update Monthly Interruptions RawData
    console.log('\n--- Step 5: Updating Monthly Daily Interruption Data RawData Workbook ---');
    console.log('  Executing: node update_interruptions.js');
    execSync('node update_interruptions.js', { cwd: ROOT, stdio: 'inherit' });

    // 6. Update Monthly Energy Alignment
    console.log('\n--- Step 6: Updating Monthly Energy Alignment Workbook ---');
    const eaCmd = `node populate_energy_alignment.js ${targetDay}`;
    console.log(`  Executing: ${eaCmd}`);
    execSync(eaCmd, { cwd: ROOT, stdio: 'inherit' });

    // 7. Update Feeder Availability (Hours of Supply) Cumulative Report
    console.log('\n--- Step 7: Updating Feeder Availability (HoS) Cumulative Report ---');
    const faCmd = `node populate_feeder_availability.js ${targetDay} ${targetMonth} ${targetYear}`;
    console.log(`  Executing: ${faCmd}`);
    execSync(faCmd, { cwd: ROOT, stdio: 'inherit' });

    console.log('\n======================================================================');
    console.log('✓ PIPELINE EXECUTION COMPLETED SUCCESSFULLY WITH ZERO MISSING STEPS!');
    console.log('======================================================================');
  } catch (err) {
    console.error('\n❌ PIPELINE ERROR:', err.message);
    process.exit(1);
  }
})();
