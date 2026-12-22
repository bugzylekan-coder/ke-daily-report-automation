/**
 * ==============================================================================
 * KADUNA ELECTRIC — 11KV LOAD READING PROTECTION & AUTOMATION ENGINE
 * ==============================================================================
 * 
 * Features:
 *   1. applyFullProtection()  - Locks all headers, metadata (A:D), formulas (AC:AF),
 *                               subtotal/total rows, and summary tabs, while keeping
 *                               hourly input cells (E:AB) & operator details (AG:AH)
 *                               unlocked for data entry.
 *   2. clearMonthlyInputs()   - Safely resets all feeder hourly data for a new month
 *                               without deleting any subtotal/total formulas.
 *   3. verifyAndFixFormulas() - Restores and aligns all subtotal/total formulas across
 *                               Day1 through Day31 (including Talata Mafara, Gusau, etc.)
 *   4. unlockAllSheets()      - Removes protections for admin structural edits.
 * 
 * HOW TO INSTALL IN GOOGLE SHEETS:
 *   1. Open the 11kV load reading Google Sheet
 *   2. Go to: Extensions -> Apps Script
 *   3. Replace all content in Code.gs with this script.
 *   4. Click Save (Disk icon).
 *   5. Select 'applyFullProtection' from the function dropdown and click 'Run'.
 *   6. Grant the one-time Google authorization permissions when prompted.
 *   7. Refresh the Google Sheet — the "⚡ KE Operations" menu will appear!
 * ==============================================================================
 */

// Custom menu on spreadsheet open
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('⚡ KE Operations')
    .addItem('🔒 Apply Sheet & Formula Lock Protection', 'applyFullProtection')
    .addItem('🧹 Clear All Input Areas (New Month)', 'clearMonthlyInputs')
    .addItem('🛠️ Verify & Repair All Total Formulas', 'verifyAndFixFormulas')
    .addSeparator()
    .addItem('🔓 Unlock All Sheets (Admin Only)', 'unlockAllSheets')
    .addToUi();
}

/**
 * 1. FULL SHEET & FORMULA LOCK PROTECTION
 * Protects every sheet while allowing data entry strictly in feeder input cells.
 */
function applyFullProtection() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var me = Session.getEffectiveUser();
  var ui = SpreadsheetApp.getUi();
  
  var summarySheets = ['DashData', '11kV BAND Dashboard', 'HoS', 'Avrg Load', 'Peak Load', 'Energy(MWHr)'];
  var daySheetCount = 0;
  var totalUnprotectedRanges = 0;

  // A. Protect Daily Sheets (Day1 .. Day31)
  for (var d = 1; d <= 31; d++) {
    var sheetName = 'Day' + d;
    var sh = ss.getSheetByName(sheetName);
    if (!sh) continue;

    // Remove existing protections to prevent duplicates
    var existingSheetProts = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < existingSheetProts.length; i++) existingSheetProts[i].remove();
    var existingRangeProts = sh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    for (var j = 0; j < existingRangeProts.length; j++) existingRangeProts[j].remove();

    // Create base sheet protection (Locks everything by default)
    var protection = sh.protect().setDescription('Lock Protection for ' + sheetName);
    protection.setWarningOnly(false);

    // Restrict editor permissions to sheet owner
    var editors = protection.getEditors();
    for (var k = 0; k < editors.length; k++) {
      if (editors[k].getEmail() !== me.getEmail()) {
        protection.removeEditor(editors[k]);
      }
    }
    if (protection.canDomainEdit()) {
      protection.setDomainEdit(false);
    }

    // Identify feeder input ranges (Cols E:AB and AG:AH) to keep UNLOCKED
    var lastRow = Math.min(sh.getLastRow(), 249);
    var unprotectedRanges = [];

    // Collect continuous feeder row blocks for efficient range protection
    var blockStart = -1;
    var blockEnd = -1;

    for (var r = 2; r <= lastRow; r++) {
      var loadCenter = sh.getRange(r, 1).getValue();
      var areaOffice = sh.getRange(r, 2).getValue();
      var feederName = sh.getRange(r, 3).getValue();

      var isFeeder = (loadCenter !== '' || areaOffice !== '') && 
                     feederName !== '' && 
                     !String(feederName).toUpperCase().startsWith('SUM OF') && 
                     !String(feederName).toUpperCase().startsWith('POINT LOAD');

      if (isFeeder) {
        if (blockStart === -1) blockStart = r;
        blockEnd = r;
      } else {
        if (blockStart !== -1) {
          var numRows = blockEnd - blockStart + 1;
          unprotectedRanges.push(sh.getRange(blockStart, 5, numRows, 24)); // E..AB (Hours 1..24)
          unprotectedRanges.push(sh.getRange(blockStart, 33, numRows, 2)); // AG..AH (Operator & Payroll)
          blockStart = -1;
        }
      }
    }

    // Flush any pending trailing block
    if (blockStart !== -1) {
      var numRows = blockEnd - blockStart + 1;
      unprotectedRanges.push(sh.getRange(blockStart, 5, numRows, 24));
      unprotectedRanges.push(sh.getRange(blockStart, 33, numRows, 2));
    }

    if (unprotectedRanges.length > 0) {
      protection.setUnprotectedRanges(unprotectedRanges);
      totalUnprotectedRanges += unprotectedRanges.length;
    }
    daySheetCount++;
  }

  // B. Protect Summary & Dashboard Tabs (100% Locked)
  summarySheets.forEach(function(sname) {
    var sh = ss.getSheetByName(sname);
    if (!sh) return;
    var prots = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < prots.length; i++) prots[i].remove();
    var p = sh.protect().setDescription('Full Protection for ' + sname);
    p.setWarningOnly(false);
    var eds = p.getEditors();
    for (var k = 0; k < eds.length; k++) {
      if (eds[k].getEmail() !== me.getEmail()) p.removeEditor(eds[k]);
    }
    if (p.canDomainEdit()) p.setDomainEdit(false);
  });

  var msg = '✅ Protection Applied Successfully!\n\n' +
            '• ' + daySheetCount + ' Daily Sheets (Day1-Day31) protected.\n' +
            '• All Metadata (A:D), Formulas (AC:AF), & Subtotal rows locked.\n' +
            '• Feeder hourly input ranges (E:AB) & operator fields (AG:AH) unlocked for entry.\n' +
            '• All Summary & Dashboard sheets locked.';
  Logger.log(msg);
  try { ui.alert('Protection Engine', msg, ui.ButtonSet.OK); } catch(e) {}
}

/**
 * 2. CLEAR INPUT AREAS FOR NEW MONTH
 * Clears typed hourly readings and operator info without deleting subtotal formulas.
 */
function clearMonthlyInputs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  
  var response = ui.alert(
    'Confirm Clear',
    'Are you sure you want to clear all hourly readings and operator names across all 31 days for the new month?\n(All formulas will remain intact).',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  var clearedCount = 0;
  for (var d = 1; d <= 31; d++) {
    var sh = ss.getSheetByName('Day' + d);
    if (!sh) continue;

    var lastRow = Math.min(sh.getLastRow(), 249);
    for (var r = 2; r <= lastRow; r++) {
      var loadCenter = sh.getRange(r, 1).getValue();
      var areaOffice = sh.getRange(r, 2).getValue();
      var feederName = sh.getRange(r, 3).getValue();

      var isFeeder = (loadCenter !== '' || areaOffice !== '') && 
                     feederName !== '' && 
                     !String(feederName).toUpperCase().startsWith('SUM OF') && 
                     !String(feederName).toUpperCase().startsWith('POINT LOAD');

      if (isFeeder) {
        // Clear hourly columns (Cols 5..28 -> E..AB)
        sh.getRange(r, 5, 1, 24).clearContent();
        // Clear operator columns (Cols 33..34 -> AG..AH)
        sh.getRange(r, 33, 1, 2).clearContent();
        clearedCount++;
      }
    }
  }

  var msg = '🧹 Cleared input cells for ' + clearedCount + ' feeder entries across all 31 days.\nAll calculation formulas and total rows are preserved.';
  Logger.log(msg);
  ui.alert('Clear Inputs', msg, ui.ButtonSet.OK);
}

/**
 * 3. VERIFY & REPAIR ALL TOTAL FORMULAS
 * Audits and restores canonical summation formulas for all substations and transmission stations.
 */
function verifyAndFixFormulas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  
  // Canonical subtotal formulas by row
  var subtotalTemplates = {
    8:   'SUM({c}3:{c}7)',
    14:  'SUM({c}11:{c}13)',
    20:  'SUM({c}16:{c}19)',
    26:  'SUM({c}22:{c}25)',
    34:  'SUM({c}29:{c}33)',
    40:  'SUM({c}36:{c}39)',
    45:  'SUM({c}42:{c}44)',
    50:  'SUM({c}8,{c}14,{c}20,{c}26,{c}34,{c}40,{c}45)',
    56:  'SUM({c}52:{c}55)',
    64:  'SUM({c}58:{c}63)',
    74:  'SUM({c}67:{c}73)',
    81:  'SUM({c}76:{c}80)',
    86:  'SUM({c}84:{c}85)',
    94:  'SUM({c}90:{c}93)',
    98:  'SUM({c}96:{c}97)',
    102: 'SUM({c}100:{c}101)',
    108: 'SUM({c}106:{c}107)',
    109: 'SUM({c}56,{c}64,{c}74,{c}81,{c}86,{c}94,{c}98,{c}102,{c}108)',
    114: 'SUM({c}111:{c}113)',
    121: 'SUM({c}116:{c}120)',
    126: 'SUM({c}123:{c}125)',
    130: 'SUM({c}128:{c}129)',
    137: 'SUM({c}114,{c}121,{c}126,{c}130,{c}132)',
    141: 'SUM({c}139:{c}140)',
    145: 'SUM({c}143:{c}144)',
    149: 'SUM({c}147:{c}148)',
    157: 'SUM({c}141,{c}145,{c}149,{c}151,{c}153,{c}154)',
    167: 'SUM({c}159:{c}166)',
    173: 'SUM({c}169:{c}172)',
    178: 'SUM({c}176:{c}177)',
    183: 'SUM({c}180:{c}182)',
    187: 'SUM({c}167,{c}173,{c}178,{c}183)',
    192: 'SUM({c}188:{c}191)',
    196: 'SUM({c}194:{c}195)',
    203: 'SUM({c}198:{c}202)',
    207: 'SUM({c}205:{c}206)',
    217: 'SUM({c}211,{c}213:{c}216)',
    223: 'SUM({c}221:{c}222)',
    226: 'SUM({c}196,{c}203,{c}207,{c}217,{c}223,{c}225)',
    230: 'SUM({c}228:{c}229)',
    234: 'SUM({c}232:{c}233)',
    237: 'SUM({c}230,{c}234)',
    244: 'SUM({c}239:{c}243)',
    245: 'SUM({c}239:{c}243)'
  };

  var cols = ['E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB'];
  var fixes = 0;

  for (var d = 1; d <= 31; d++) {
    var sh = ss.getSheetByName('Day' + d);
    if (!sh) continue;

    for (var r in subtotalTemplates) {
      var rowNum = Number(r);
      var tpl = subtotalTemplates[r];
      var formulaRow = [];

      for (var c = 0; c < cols.length; c++) {
        var colLet = cols[c];
        var formula = '=' + tpl.replace(/\{c\}/g, colLet);
        formulaRow.push(formula);
      }

      sh.getRange(rowNum, 5, 1, 24).setFormulas([formulaRow]);
      fixes += 24;
    }
  }

  // Peak Load Day27 formula check
  var peakSh = ss.getSheetByName('Peak Load');
  if (peakSh) {
    for (var pr = 3; pr <= peakSh.getLastRow(); pr++) {
      var c29Formula = peakSh.getRange(pr, 29).getFormula();
      if (c29Formula.indexOf("'Day30'") !== -1) {
        peakSh.getRange(pr, 29).setFormula("=VLOOKUP(B:B,'Day27'!C:AF,30,0)");
      }
    }
  }

  var msg = '🛠️ Formula Audit Complete: Restored ' + fixes + ' subtotal formulas across all 31 days.';
  Logger.log(msg);
  ui.alert('Formula Repair', msg, ui.ButtonSet.OK);
}

/**
 * 4. UNLOCK ALL SHEETS (ADMIN)
 */
function unlockAllSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  
  var response = ui.alert(
    'Admin Unlock',
    'Are you sure you want to remove all sheet protections?',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  var sheets = ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    var sheetProts = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < sheetProts.length; i++) sheetProts[i].remove();
    var rangeProts = sh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    for (var j = 0; j < rangeProts.length; j++) rangeProts[j].remove();
  }

  ui.alert('Admin Unlock', '🔓 All sheets and ranges are now unlocked.', ui.ButtonSet.OK);
}
