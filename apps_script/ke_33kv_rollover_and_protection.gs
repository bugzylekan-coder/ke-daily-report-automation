/**
 * ke_33kv_rollover_and_protection.gs
 * ===========================================================================
 * KADUNA ELECTRIC — 33kV LOAD READING DATA ENTRY & PROTECTION ENGINE
 * Target Workbook: 33kV LOAD READING SEPTEMBER 2026
 *
 * This script provides a custom menu in Google Sheets to:
 *   1. Clear all data input areas across Day1..Day31 and DashData33.
 *   2. Verify and repair all calculation formulas (Day29 col C fix, AO Consp row 29 fix).
 *   3. Apply Calibri font and Center Alignment to all input and calculation cells.
 *   4. Apply complete Sheet Protection and Formula Locks (unlocking only data entry cells).
 * ===========================================================================
 */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('⚡ KE 33kV Automation')
    .addItem('1. 🧹 Clear Input Data & Repair Formulas (September 2026)', 'clearSeptemberDataAndRepair')
    .addItem('2. 🔒 Apply Sheet Protection & Formula Locks', 'protectSeptemberSheet')
    .addItem('3. 🚀 Run Complete Rollover & Protection (All-In-One)', 'runFullSeptemberRollover')
    .addToUi();
}

/**
 * All-In-One One-Click Setup
 */
function runFullSeptemberRollover() {
  clearSeptemberDataAndRepair();
  protectSeptemberSheet();
  SpreadsheetApp.getUi().alert(
    '🎉 Rollover & Protection Complete!',
    '1. All data input areas cleared across Day1..Day31 & DashData33.\n' +
    '2. Formulas verified & repaired (Day29 Hour 1 fix & AO Consp SAMINACA sum fix).\n' +
    '3. Calibri font and Center alignment applied.\n' +
    '4. Sheet protection & formula locks active across all tabs.',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * 1. Clears Data Input Areas, Repairs Formulas, and Applies Formatting
 */
function clearSeptemberDataAndRepair() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets();
  
  var feederRows = [
    [3, 15],  // KADUNA TOWN 1
    [17, 30], // KADUNA TOWN 2
    [32, 39], // ZARIA TS
    [41, 47], // GUSAU TS
    [49, 55], // SOKOTO TS
    [57, 60], // TALATA MAFARA TS
    [62, 72], // BIRNIN KEBBI TS
    [74, 77], // BIRNIN KEBBI NORTH
    [79, 82]  // OTHER TS
  ];
  
  var dayRegex = /^Day\d+$/i;
  
  sheets.forEach(function(sh) {
    var name = sh.getName();
    
    if (dayRegex.test(name)) {
      // Update Title
      sh.getRange("A1").setValue("33KV FEEDERS LOAD READING (MW) — September 2026");
      
      // Clear Feeder Hourly Readings (Cols C:Z) and restore Feeder Formulas (AA:AF)
      feederRows.forEach(function(rng) {
        var startR = rng[0];
        var endR = rng[1];
        var count = endR - startR + 1;
        
        // Blank input area (Cols C..Z -> 24 cols)
        var inputRng = sh.getRange(startR, 3, count, 24);
        inputRng.clearContent();
        inputRng.setHorizontalAlignment('center')
                .setVerticalAlignment('middle')
                .setFontFamily('Calibri');
        
        // Re-write & verify Feeder Calculation Formulas (Cols AA..AF)
        for (var r = startR; r <= endR; r++) {
          sh.getRange(r, 27).setFormula('=SUM(C' + r + ':Z' + r + ')');
          sh.getRange(r, 28).setFormula('=IFERROR(AA' + r + '/AE' + r + ',0)');
          sh.getRange(r, 29).setFormula('=MAX(C' + r + ':Z' + r + ')');
          sh.getRange(r, 30).setFormula('=MIN(C' + r + ':Z' + r + ')');
          sh.getRange(r, 31).setFormula('=COUNTIF(C' + r + ':Z' + r + ',">0")');
          sh.getRange(r, 32).setFormula('=IF(AE' + r + '>=20,"A",IF(AE' + r + '>=16,"B",IF(AE' + r + '>=12,"C",IF(AE' + r + '>=8,"D","E"))))');
          
          sh.getRange(r, 27, 1, 6)
            .setHorizontalAlignment('center')
            .setVerticalAlignment('middle')
            .setFontFamily('Calibri');
        }
      });
      
      // Standardize Subtotals & Row 84 Offtake
      var subtotalRows = [16, 31, 40, 48, 56, 61, 73, 78, 83, 84];
      subtotalRows.forEach(function(r) {
        sh.getRange(r, 3, 1, 28)
          .setHorizontalAlignment('center')
          .setVerticalAlignment('middle')
          .setFontFamily('Calibri');
      });
      
      // Clear Load Allocated (Row 85) & Total Generation (Row 86)
      sh.getRange(85, 3, 2, 24).clearContent();
      sh.getRange(85, 3, 2, 25).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
      sh.getRange(85, 27).setFormula('=SUM(C85:Z85)');
      sh.getRange(86, 27).setFormula('=SUM(C86:Z86)');
      
      // Clear Duty Roster (Rows 92..94)
      sh.getRange(92, 1, 3, 26).clearContent();
      sh.getRange(92, 2).setValue('08:00 - 18:00');
      sh.getRange(93, 2).setValue('18:00 - 08:00');
      sh.getRange(92, 1, 3, 26).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
      
      // Restore Actual Consumption Link Formulas (Cols AK..AM, Rows 3..26)
      for (var row = 3; row <= 26; row++) {
        var colLetter = String.fromCharCode(65 + row - 1); // Row 3 -> C, Row 4 -> D, etc.
        sh.getRange(row, 39).setFormula('=' + colLetter + '84');
        sh.getRange(row, 39).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
      }
      
    } else if (name === 'AO Estimated Consp.') {
      // Fix Row 29 sum formula across all days (Cols C..AG)
      for (var col = 3; col <= 33; col++) {
        var cLet = colLetter_(col);
        sh.getRange(29, col).setFormula('=SUM(' + cLet + '3:' + cLet + '28)');
        sh.getRange(29, col).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
      }
      sh.getRange("AH2").setValue("Total MWh");
      for (var r_ao = 3; r_ao <= 28; r_ao++) {
        sh.getRange(r_ao, 34).setFormula('=SUM(C' + r_ao + ':AG' + r_ao + ')');
        sh.getRange(r_ao, 34).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
      }
      sh.getRange(29, 34).setFormula('=SUM(AH3:AH28)');
      sh.getRange(29, 34).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
      
    } else if (name === 'DashData33') {
      // Clear static values in B2:D32
      sh.getRange(2, 2, 31, 3).clearContent();
      sh.getRange(1, 1, 32, 4).setHorizontalAlignment('center').setVerticalAlignment('middle').setFontFamily('Calibri');
    }
  });
  
  Logger.log('clearSeptemberDataAndRepair completed successfully.');
}

/**
 * 2. Applies Sheet Protections and Locks Formula Cells
 */
function protectSeptemberSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var me = Session.getEffectiveUser();
  var sheets = ss.getSheets();
  var dayRegex = /^Day\d+$/i;
  
  sheets.forEach(function(sh) {
    var name = sh.getName();
    
    // Remove existing protections to avoid duplicates
    var protections = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < protections.length; i++) {
      if (protections[i].canEdit()) protections[i].remove();
    }
    
    if (dayRegex.test(name)) {
      var p = sh.protect().setDescription('Day Sheet Protection: ' + name);
      p.removeEditors(p.getEditors());
      p.addEditor(me);
      if (p.canDomainEdit()) p.setDomainEdit(false);
      
      // Unprotect only the user entry ranges
      var unprotected = [
        sh.getRange("C3:Z15"),
        sh.getRange("C17:Z30"),
        sh.getRange("C32:Z39"),
        sh.getRange("C41:Z47"),
        sh.getRange("C49:Z55"),
        sh.getRange("C57:Z60"),
        sh.getRange("C62:Z72"),
        sh.getRange("C74:Z77"),
        sh.getRange("C79:Z82"),
        sh.getRange("C85:Z86"),
        sh.getRange("A92:D94")
      ];
      p.setUnprotectedRanges(unprotected);
      Logger.log('Protected Day sheet: ' + name + ' with unlocked data input cells.');
      
    } else if (name === 'DashData33') {
      var pDash = sh.protect().setDescription('DashData33 Protection');
      pDash.removeEditors(pDash.getEditors());
      pDash.addEditor(me);
      if (pDash.canDomainEdit()) pDash.setDomainEdit(false);
      pDash.setUnprotectedRanges([sh.getRange("B2:D32")]);
      
    } else {
      // Lock Summary Sheets completely
      var pSum = sh.protect().setDescription('Summary Tab Locked: ' + name);
      pSum.removeEditors(pSum.getEditors());
      pSum.addEditor(me);
      if (pSum.canDomainEdit()) pSum.setDomainEdit(false);
      Logger.log('Locked Summary sheet: ' + name);
    }
  });
}

function colLetter_(col) {
  var s = '';
  while (col > 0) {
    var m = (col - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    col = Math.floor((col - m - 1) / 26);
  }
  return s;
}
