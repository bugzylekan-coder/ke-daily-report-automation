/**
 * fix_formula_errors.gs
 * ---------------------------------------------------------------------------
 * Repairs broken calculated-column formulas across every area sheet in a
 * month folder.
 *
 * THE PROBLEM
 *
 * On the "data" tab four columns are calculated:
 *
 *   K  Periode Out  =Gr+Hr                    (Date Out  + Time Out)
 *   L  Periode In   =Ir+Jr                    (Date In   + Time In)
 *   M  Duration     =IF(Kr>Lr,1+Lr,Lr)-Kr
 *   N  Duration2    =Mr*24
 *
 * Rows deleted from the middle of the sheet over the months have left two
 * kinds of damage behind:
 *
 *   HARD   - the reference was replaced by #REF!, e.g. "=G289+#REF!".
 *            K/L show #REF!, and M/N inherit it. Visible.
 *
 *   SILENT - the reference slipped to a neighbouring row, e.g. "=I289+H289"
 *            or "=G159+H158". The cell still returns a number, so Duration
 *            looks fine but is computed from another row's clock time.
 *            This is the dangerous one - nothing on screen flags it.
 *
 * WHAT THIS DOES
 *
 * For each sheet it walks K:N over the data tab, compares every cell that
 * holds a formula against the canonical pattern for its own row, and rewrites
 * only the ones that differ. Cells that already match are left untouched.
 *
 * It never writes to a cell that has no formula, so typed-in values in the
 * data columns are never at risk.
 *
 * ORDER OF OPERATIONS
 *
 * Run this BEFORE rollover_folder.gs. That script preserves formula cells
 * verbatim, so any formula still broken when it runs is carried straight into
 * the new month.
 *
 * HOW TO RUN
 *   script.google.com -> New project -> paste this over Code.gs ->
 *   check FOLDER_ID / MONTH / YEAR below -> pick a function in the toolbar
 *   dropdown -> Run -> approve the one-time authorization prompt.
 *
 *     auditFolder()    read-only. Lists every bad cell. Writes nothing.
 *     applyAllFixes()  does the repair. This one writes.
 *
 * Run auditFolder first and read the log. Then run applyAllFixes.
 * You do not need to edit DRY_RUN for either - applyAllFixes ignores it.
 *
 * Watch View -> Executions for the log.
 * ---------------------------------------------------------------------------
 */

// ---- configure -------------------------------------------------------------
var FOLDER_ID = 'YOUR_DRIVE_FOLDER_ID';  // the month's Drive folder
var MONTH = 8;       // 1-12. 8 = August
var YEAR  = 2026;
var DRY_RUN = true;  // true = report only. Set false to actually repair.
// ----------------------------------------------------------------------------

var MONTH_NAMES = ['January','February','March','April','May','June',
                   'July','August','September','October','November','December'];

// Stop and save progress here, leaving headroom under the ~6 min cap.
var MAX_RUNTIME_MS = 4.5 * 60 * 1000;

/**
 * Read-only pass. Reports every bad formula in the folder, writes nothing,
 * and records no progress. Safe to run as often as you like.
 */
function auditFolder() {
  return runFolder_(true);
}

/**
 * THE REPAIR. Rewrites every bad formula in the folder. Ignores DRY_RUN, so
 * there is nothing to edit before running it.
 *
 * Resumable: finished sheets are recorded, so if the run is cut short by the
 * Apps Script time limit just Run it again and it picks up where it stopped.
 * Safe to run twice - a sheet that is already correct is left alone.
 */
function applyAllFixes() {
  return runFolder_(false);
}

/**
 * Repair pass that honours the DRY_RUN switch above. Kept for symmetry with
 * the rollover scripts; applyAllFixes() is the simpler entry point.
 */
function fixFolder() {
  return runFolder_(DRY_RUN);
}

/**
 * Forget which sheets have been processed, so the next fixFolder() run starts
 * from scratch.
 */
function resetFixProgress() {
  PropertiesService.getScriptProperties().deleteProperty(fixProgressKey_());
  Logger.log('Fix progress cleared for folder ' + FOLDER_ID + '.');
}

// ---- driver ----------------------------------------------------------------

function runFolder_(readOnly) {
  var started = Date.now();
  var folder = DriveApp.getFolderById(FOLDER_ID);
  var target = MONTH_NAMES[MONTH - 1] + ' ' + YEAR;

  var done = readOnly ? {} : loadFixProgress_();
  var report = [];
  var okCount = 0, skipCount = 0, failCount = 0, ranOut = false;
  var totalBad = 0, totalHard = 0, totalSilent = 0;

  var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  var queue = [];
  while (files.hasNext()) {
    var f = files.next();
    queue.push({ id: f.getId(), name: f.getName() });
  }
  queue.sort(function (a, b) { return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0); });

  for (var i = 0; i < queue.length; i++) {
    var item = queue[i];
    if (done[item.id]) { continue; }

    // Same safety rail as the rollover script: only touch the target month.
    if (item.name.toUpperCase().indexOf(target.toUpperCase()) === -1) {
      report.push('SKIP  ' + item.name + '  (name does not contain "' + target + '")');
      skipCount++;
      continue;
    }

    if (Date.now() - started > MAX_RUNTIME_MS) { ranOut = true; break; }

    try {
      var ss = SpreadsheetApp.openById(item.id);
      var res = fixSheet_(ss, readOnly);
      totalBad += res.bad; totalHard += res.hard; totalSilent += res.silent;

      if (res.bad === 0) {
        report.push('OK    ' + item.name + '  - clean');
      } else {
        report.push((readOnly ? 'FOUND ' : 'FIXED ') + item.name + '  - ' +
                    res.bad + ' bad (' + res.hard + ' #REF!, ' +
                    res.silent + ' silent) on ' + res.rows + ' row(s)\n        ' +
                    res.detail.join('\n        '));
      }
      okCount++;
      if (!readOnly) { done[item.id] = true; saveFixProgress_(done); }
    } catch (e) {
      report.push('FAIL  ' + item.name + '\n        ' + e);
      failCount++;
    }
  }

  var head = (readOnly ? 'AUDIT - nothing written' : 'REPAIR') +
             ' | folder "' + folder.getName() + '" | target ' + target + '\n' +
             queue.length + ' spreadsheets found, ' + okCount + ' processed, ' +
             skipCount + ' skipped, ' + failCount + ' failed\n' +
             totalBad + ' bad formula cells (' + totalHard + ' showing #REF!, ' +
             totalSilent + ' silently wrong)';

  if (ranOut) {
    head += '\n\n*** Stopped early to stay inside the Apps Script time limit.' +
            '\n    Run again to continue.';
  }

  var msg = head + '\n\n' + report.join('\n');
  Logger.log(msg);
  return msg;
}

// ---- per-sheet work --------------------------------------------------------

/**
 * Checks K:N on the data tab against the canonical pattern and rewrites only
 * the cells that differ. Cells holding no formula are never touched.
 */
function fixSheet_(ss, readOnly) {
  var sh = findDataSheet_(ss);
  if (!sh) throw new Error('no sheet with an "S/N" header found');

  var lastRow = sh.getLastRow();
  if (lastRow < 2) return { bad: 0, hard: 0, silent: 0, rows: 0, detail: [] };

  var n = lastRow - 1;
  var rng = sh.getRange(2, 11, n, 4);          // K2:N<lastRow>
  var formulas = rng.getFormulas();

  var bad = 0, hard = 0, silent = 0;
  var detail = [];
  var badRows = {};

  for (var r = 0; r < n; r++) {
    var row = r + 2;
    for (var c = 0; c < 4; c++) {
      var have = formulas[r][c];
      if (!have) continue;                     // no formula here - leave alone
      var want = canonical_(c, row);
      if (normalise_(have) === normalise_(want)) continue;

      bad++;
      badRows[row] = true;
      var isHard = have.indexOf('#REF!') !== -1;
      if (isHard) { hard++; } else { silent++; }

      detail.push(colLetter_(11 + c) + row + '  ' +
                  (isHard ? '#REF! ' : 'silent') + '  ' +
                  have + '   ->   ' + want);

      if (!readOnly) sh.getRange(row, 11 + c).setFormula(want);
    }
  }

  var rowCount = 0;
  for (var k in badRows) { if (badRows.hasOwnProperty(k)) rowCount++; }

  return { bad: bad, hard: hard, silent: silent, rows: rowCount, detail: detail };
}

/** The formula column `c` (0 = K .. 3 = N) should hold on row `row`. */
function canonical_(c, row) {
  if (c === 0) return '=G' + row + '+H' + row;
  if (c === 1) return '=I' + row + '+J' + row;
  if (c === 2) return '=IF(K' + row + '>L' + row + ',1+L' + row + ',L' + row + ')-K' + row;
  return '=M' + row + '*24';
}

/** Ignore whitespace and case so cosmetic differences are not flagged. */
function normalise_(f) {
  return String(f).replace(/\s+/g, '').toUpperCase();
}

// ---- locators (same as the rollover scripts) -------------------------------

function findDataSheet_(ss) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    if (sh.getLastRow() < 1) continue;
    var head = sh.getRange(1, 1, 1, Math.min(4, sh.getLastColumn())).getDisplayValues()[0];
    for (var c = 0; c < head.length; c++) {
      if (String(head[c]).trim().toUpperCase() === 'S/N') return sh;
    }
  }
  return ss.getSheetByName('data');
}

// ---- progress --------------------------------------------------------------

function fixProgressKey_() { return 'FIXFORMULA_DONE_' + FOLDER_ID + '_' + YEAR + '_' + MONTH; }

function loadFixProgress_() {
  var raw = PropertiesService.getScriptProperties().getProperty(fixProgressKey_());
  if (!raw) return {};
  try { return JSON.parse(raw); } catch (e) { return {}; }
}

function saveFixProgress_(done) {
  PropertiesService.getScriptProperties().setProperty(fixProgressKey_(), JSON.stringify(done));
}

// ---- small helpers ---------------------------------------------------------

function colLetter_(col) {
  var s = '';
  while (col > 0) { var m = (col - 1) % 26; s = String.fromCharCode(65 + m) + s; col = (col - m - 1) / 26; }
  return s;
}
