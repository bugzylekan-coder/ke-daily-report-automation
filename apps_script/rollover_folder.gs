/**
 * rollover_folder.gs
 * ---------------------------------------------------------------------------
 * Batch monthly rollover: runs the rollover_month_sheet.gs logic over EVERY
 * spreadsheet in a Drive folder, from one place. Written for the 25 area
 * sheets in an "<Month> <Year>" folder.
 *
 * Per sheet it does the same two things as the single-sheet script:
 *
 *   1. Clears the data input area on the entry tab (row 2 downwards).
 *      Formula cells are re-written with the same formula, so the calculated
 *      columns survive. Only typed-in values are cleared. Formatting, data
 *      validation and conditional formatting are untouched.
 *
 *   2. Rewrites the 28-31 entry date list (the dropdown source) to the target
 *      month, matching whatever the existing cells are - real dates stay
 *      dates, text stays text.
 *
 * TWO THINGS THIS ADDS OVER THE SINGLE-SHEET VERSION
 *
 *   Filename guard. A sheet is only touched if its name contains the target
 *   month and year, e.g. "August 2026". Point this at the July folder by
 *   mistake and every file is skipped instead of wiped. This is the main
 *   safety rail - do not remove it.
 *
 *   Resumable. Apps Script kills a run at ~6 minutes; 25 sheets can exceed
 *   that. Finished sheets are recorded, so if the run is cut short you just
 *   Run it again and it picks up where it stopped. Progress is per-folder.
 *   Use resetProgress() to force a full re-run.
 *
 * HOW TO RUN
 *   script.google.com -> New project -> paste this file over Code.gs ->
 *   set FOLDER_ID / MONTH / YEAR below -> Run "rolloverFolder" -> approve the
 *   one-time authorization prompt (it asks for Drive + Sheets access because
 *   it opens files by ID).
 *
 *   Watch View -> Executions for the log. Run it once with DRY_RUN = true
 *   first: that reports exactly what each sheet would lose, and writes
 *   nothing.
 *
 * Nothing is deleted outside the two ranges described above.
 * ---------------------------------------------------------------------------
 */

// ---- configure -------------------------------------------------------------
var FOLDER_ID = 'YOUR_DRIVE_FOLDER_ID';  // the month's Drive folder
var MONTH = 8;       // 1-12. 8 = August
var YEAR  = 2026;
var DRY_RUN = false; // true = report what would change, write nothing
// ----------------------------------------------------------------------------

var MONTH_NAMES = ['January','February','March','April','May','June',
                   'July','August','September','October','November','December'];

// Stop and save progress at this point, leaving headroom under the ~6 min cap
// for the current sheet to finish writing.
var MAX_RUNTIME_MS = 4.5 * 60 * 1000;

function rolloverFolder() {
  var started = Date.now();
  var folder = DriveApp.getFolderById(FOLDER_ID);
  var target = MONTH_NAMES[MONTH - 1] + ' ' + YEAR;

  var done = loadProgress_();
  var report = [];
  var okCount = 0, skipCount = 0, failCount = 0, ranOut = false;

  var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  var queue = [];
  while (files.hasNext()) {
    var f = files.next();
    queue.push({ id: f.getId(), name: f.getName() });
  }
  queue.sort(function (a, b) { return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0); });

  for (var i = 0; i < queue.length; i++) {
    var item = queue[i];

    if (done[item.id]) { continue; }   // already handled in an earlier run

    // Safety rail: only touch sheets belonging to the target month.
    if (item.name.toUpperCase().indexOf(target.toUpperCase()) === -1) {
      report.push('SKIP  ' + item.name + '  (name does not contain "' + target + '")');
      skipCount++;
      continue;
    }

    if (Date.now() - started > MAX_RUNTIME_MS) {
      ranOut = true;
      break;
    }

    try {
      var ss = SpreadsheetApp.openById(item.id);
      var lines = [];
      lines.push(clearDataArea_(ss));
      lines.push(updateDateList_(ss));
      SpreadsheetApp.flush();

      report.push('OK    ' + item.name + '\n        ' +
                  lines.join('\n        ').replace(/\n/g, '\n        '));
      okCount++;
      if (!DRY_RUN) { done[item.id] = true; saveProgress_(done); }
    } catch (e) {
      report.push('FAIL  ' + item.name + '\n        ' + e);
      failCount++;
    }
  }

  var remaining = 0;
  for (var j = 0; j < queue.length; j++) {
    if (!done[queue[j].id] &&
        queue[j].name.toUpperCase().indexOf(target.toUpperCase()) !== -1) {
      remaining++;
    }
  }

  var head = (DRY_RUN ? 'DRY RUN - nothing written' : 'Rollover') +
             ' | folder "' + folder.getName() + '" | target ' + target + '\n' +
             queue.length + ' spreadsheets found, ' + okCount + ' processed, ' +
             skipCount + ' skipped, ' + failCount + ' failed';

  if (ranOut) {
    head += '\n\n*** Stopped early to stay inside the Apps Script time limit.\n' +
            '    ' + remaining + ' sheet(s) still to do - just Run rolloverFolder' +
            ' again to continue.';
  } else if (remaining > 0 && !DRY_RUN) {
    head += '\n\n' + remaining + ' sheet(s) unfinished (see FAIL lines above).';
  } else if (!DRY_RUN) {
    head += '\n\nAll sheets for ' + target + ' are done.';
  }

  var msg = head + '\n\n' + report.join('\n');
  Logger.log(msg);
  return msg;
}

/**
 * Forget which sheets have been processed, so the next rolloverFolder() run
 * starts from scratch. Run this if you need to redo a month.
 */
function resetProgress() {
  PropertiesService.getScriptProperties().deleteProperty(progressKey_());
  Logger.log('Progress cleared for folder ' + FOLDER_ID + '. Next run starts from scratch.');
}

/**
 * Report what is in the folder and what would be touched, without opening or
 * writing anything. Cheap sanity check before a real run.
 */
function listFolder() {
  var folder = DriveApp.getFolderById(FOLDER_ID);
  var target = MONTH_NAMES[MONTH - 1] + ' ' + YEAR;
  var done = loadProgress_();
  var files = folder.getFilesByType(MimeType.GOOGLE_SHEETS);
  var lines = [], n = 0;

  while (files.hasNext()) {
    var f = files.next();
    var match = f.getName().toUpperCase().indexOf(target.toUpperCase()) !== -1;
    lines.push((done[f.getId()] ? 'done  ' : (match ? 'todo  ' : 'skip  ')) + f.getName());
    n++;
  }
  lines.sort();

  var msg = 'Folder "' + folder.getName() + '" | target ' + target + ' | ' +
            n + ' spreadsheets\n\n' + lines.join('\n');
  Logger.log(msg);
  return msg;
}

// ---- progress --------------------------------------------------------------

function progressKey_() { return 'ROLLOVER_DONE_' + FOLDER_ID + '_' + YEAR + '_' + MONTH; }

function loadProgress_() {
  var raw = PropertiesService.getScriptProperties().getProperty(progressKey_());
  if (!raw) return {};
  try { return JSON.parse(raw); } catch (e) { return {}; }
}

function saveProgress_(done) {
  PropertiesService.getScriptProperties().setProperty(progressKey_(), JSON.stringify(done));
}

// ---- per-sheet work (unchanged from rollover_month_sheet.gs, ss passed in) --

/**
 * Locates the entry sheet (the one whose header row starts with S/N) and
 * blanks every non-formula cell from row 2 down.
 */
function clearDataArea_(ss) {
  var sh = findDataSheet_(ss);
  if (!sh) return 'Data area: SKIPPED - no sheet with an "S/N" header found.';

  var lastRow = sh.getLastRow();
  var lastCol = sh.getLastColumn();
  if (lastRow < 2) return 'Data area ("' + sh.getName() + '"): already empty.';

  var n = lastRow - 1;
  var rng = sh.getRange(2, 1, n, lastCol);
  var formulas = rng.getFormulas();
  var values = rng.getValues();

  var kept = 0, cleared = 0;
  var out = [];
  for (var r = 0; r < n; r++) {
    var row = [];
    for (var c = 0; c < lastCol; c++) {
      if (formulas[r][c]) {          // setValues() re-applies a leading "="
        row.push(formulas[r][c]);
        kept++;
      } else {
        if (values[r][c] !== '' && values[r][c] !== null) cleared++;
        row.push('');
      }
    }
    out.push(row);
  }

  if (!DRY_RUN) rng.setValues(out);

  return 'Data area ("' + sh.getName() + '"): rows 2-' + lastRow +
         ' x ' + lastCol + ' cols; ' +
         cleared + ' typed values cleared, ' +
         kept + ' formula cells preserved';
}

/**
 * Finds the vertical list of 28-31 month dates and rewrites it to MONTH/YEAR.
 * Handles both real date cells and text cells like "01/July/2026".
 */
function updateDateList_(ss) {
  var hit = findDateList_(ss);
  if (!hit) return 'Date list: SKIPPED - could not locate a month date list.';

  var sh = hit.sheet, col = hit.col, startRow = hit.startRow, oldCount = hit.count;
  var isText = hit.isText;
  var sample = hit.sample;

  var days = new Date(YEAR, MONTH, 0).getDate();   // days in target month

  var out = [];
  for (var d = 1; d <= days; d++) {
    if (isText) {
      out.push([pad2_(d) + '/' + MONTH_NAMES[MONTH - 1] + '/' + YEAR]);
    } else {
      out.push([new Date(YEAR, MONTH - 1, d)]);
    }
  }

  if (!DRY_RUN) {
    // wipe the old block first so a 31 -> 30 day month leaves no orphan row
    sh.getRange(startRow, col, oldCount, 1).clearContent();
    sh.getRange(startRow, col, days, 1).setValues(out);
  }

  return 'Date list ("' + sh.getName() + '" col ' + colLetter_(col) +
         ', rows ' + startRow + '-' + (startRow + days - 1) + '): was ' +
         oldCount + ' entries starting "' + sample + '", now ' +
         days + ' entries for ' + MONTH_NAMES[MONTH - 1] + ' ' + YEAR +
         (isText ? ' (text)' : ' (dates)');
}

// ---- locators --------------------------------------------------------------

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
  // fall back to a tab literally named "data"
  return ss.getSheetByName('data');
}

/**
 * Scans every sheet for a column containing >= 20 consecutive cells that all
 * display as a date in the same month, e.g. "01/July/2026" or "01/07/2026".
 */
function findDateList_(ss) {
  var sheets = ss.getSheets();
  var monthRe = new RegExp('(' + MONTH_NAMES.join('|') + ')', 'i');

  for (var i = 0; i < sheets.length; i++) {
    var sh = sheets[i];
    var lr = sh.getLastRow(), lc = sh.getLastColumn();
    if (lr < 20 || lc < 1) continue;

    var rng = sh.getRange(1, 1, lr, lc);
    var disp = rng.getDisplayValues();
    var vals = rng.getValues();

    for (var c = 0; c < lc; c++) {
      var run = 0, start = -1;
      for (var r = 0; r < lr; r++) {
        var s = String(disp[r][c]).trim();
        var looksDate = s && (monthRe.test(s) || /^\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}$/.test(s));
        if (looksDate) {
          if (run === 0) start = r;
          run++;
        } else {
          if (run >= 20) {
            return {
              sheet: sh, col: c + 1, startRow: start + 1, count: run,
              isText: !(vals[start][c] instanceof Date),
              sample: String(disp[start][c]).trim()
            };
          }
          run = 0;
        }
      }
      if (run >= 20) {
        return {
          sheet: sh, col: c + 1, startRow: start + 1, count: run,
          isText: !(vals[start][c] instanceof Date),
          sample: String(disp[start][c]).trim()
        };
      }
    }
  }
  return null;
}

// ---- small helpers ---------------------------------------------------------

function pad2_(n) { return (n < 10 ? '0' : '') + n; }

function colLetter_(col) {
  var s = '';
  while (col > 0) { var m = (col - 1) % 26; s = String.fromCharCode(65 + m) + s; col = (col - m - 1) / 26; }
  return s;
}
