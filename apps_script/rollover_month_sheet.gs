/**
 * rollover_month_sheet.gs
 * ---------------------------------------------------------------------------
 * Monthly rollover for the "33KV Interruption <Month> <Year>" Google Sheet.
 *
 * Run this on a freshly-copied sheet that still holds the previous month's
 * content. It does two things:
 *
 *   1. Clears the data input area on the "data" tab (row 2 downwards).
 *      Cells holding FORMULAS are re-written with the same formula, so the
 *      calculated columns (Periode Out / Periode In / Duration / Duration2)
 *      survive. Only typed-in values are cleared. Formatting, data validation
 *      and conditional formatting are untouched.
 *
 *   2. Rewrites the 31-entry date list (the dropdown source, e.g.
 *      01/July/2026 .. 31/July/2026) to the target month, matching whatever
 *      the existing cells are — real dates stay dates, text stays text.
 *
 * HOW TO RUN
 *   Open the sheet -> Extensions -> Apps Script -> paste this file over the
 *   default Code.gs -> set MONTH / YEAR below -> Run "rollover" -> approve the
 *   one-time authorization prompt.
 *
 * It prints a summary to the Apps Script execution log and shows a dialog.
 * Nothing is deleted outside the two ranges described above.
 * ---------------------------------------------------------------------------
 */

// ---- configure -------------------------------------------------------------
var MONTH = 8;      // 1-12. 8 = August
var YEAR  = 2026;
var DRY_RUN = false; // true = report what would change, write nothing
// ----------------------------------------------------------------------------

var MONTH_NAMES = ['January','February','March','April','May','June',
                   'July','August','September','October','November','December'];

function rollover() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = [];

  log.push(clearDataArea_(ss));
  log.push(updateDateList_(ss));

  var msg = log.join('\n\n');
  Logger.log(msg);
  SpreadsheetApp.getUi().alert(
    (DRY_RUN ? 'DRY RUN - nothing written' : 'Rollover complete'), msg,
    SpreadsheetApp.getUi().ButtonSet.OK);
}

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
         ' x ' + lastCol + ' cols\n' +
         '  ' + cleared + ' typed values cleared\n' +
         '  ' + kept + ' formula cells preserved';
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
  var tz = ss.getSpreadsheetTimeZone();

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
         ', rows ' + startRow + '-' + (startRow + days - 1) + '):\n' +
         '  was: ' + oldCount + ' entries starting "' + sample + '"\n' +
         '  now: ' + days + ' entries for ' + MONTH_NAMES[MONTH - 1] + ' ' + YEAR +
         (isText ? ' (written as text)' : ' (written as dates)');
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

    var disp = sh.getRange(1, 1, lr, lc).getDisplayValues();
    var vals = sh.getRange(1, 1, lr, lc).getValues();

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
