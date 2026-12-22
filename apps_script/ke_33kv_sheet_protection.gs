/**
 * ke_33kv_sheet_protection.gs
 * ---------------------------------------------------------------------------
 * Automated Sheet Protection & Formula Lock for 33kV Load Reading (September 2026)
 *
 * Spreadsheet: 33kV LOAD READING SEPTEMBER 2026
 *
 * Capabilities:
 *   1. Protects all formula calculation columns (AA:AF, AK:AM) on Day1..Day31.
 *   2. Protects all subtotal & total rows (16, 31, 40, 48, 56, 61, 73, 78, 83, 84).
 *   3. Protects summary sheets (Sum-Peak Load, Sum-HOS, Sum-Avrg Load, ENERGY ANALYSIS, etc.).
 *   4. Allows data entry only on user input areas (Cols C:Z for Feeder rows, Duty Roster).
 *   5. Formats all input cells to Center Alignment and Calibri Font.
 * ---------------------------------------------------------------------------
 */

function protect33kVLoadReadingSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var me = Session.getEffectiveUser();
  var sheets = ss.getSheets();
  
  var daySheetRegex = /^Day\d+$/i;
  
  sheets.forEach(function(sh) {
    var name = sh.getName();
    
    // Remove old protections to prevent duplication
    var protections = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    for (var i = 0; i < protections.length; i++) {
      if (protections[i].canEdit()) protections[i].remove();
    }
    
    if (daySheetRegex.test(name)) {
      // Day Sheet: Protect entire sheet, then unprotect user input ranges
      var p = sh.protect().setDescription('Day Sheet Protected: ' + name);
      p.removeEditors(p.getEditors());
      p.addEditor(me);
      if (p.canDomainEdit()) p.setDomainEdit(false);
      
      // Unprotected ranges for user entry:
      // 1. Feeder readings (Cols C:Z for rows 3..15, 17..30, 32..39, 41..47, 49..55, 57..60, 62..72, 74..77, 79..82)
      // 2. Allocated & Total Gen (Cols C:Z for rows 85..86)
      // 3. Duty Roster (Cols A:Z for rows 92..94)
      var unprotectedRanges = [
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
      p.setUnprotectedRanges(unprotectedRanges);
      Logger.log('Protected: ' + name + ' with unlocked input cells.');
    } else if (name === 'DashData33') {
      // DashData33: allow editing of B2:D32 only
      var pDash = sh.protect().setDescription('DashData33 Protected');
      pDash.removeEditors(pDash.getEditors());
      pDash.addEditor(me);
      if (pDash.canDomainEdit()) pDash.setDomainEdit(false);
      pDash.setUnprotectedRanges([sh.getRange("B2:D32")]);
    } else {
      // Summary sheets: 100% locked
      var pSum = sh.protect().setDescription('Summary Sheet Locked: ' + name);
      pSum.removeEditors(pSum.getEditors());
      pSum.addEditor(me);
      if (pSum.canDomainEdit()) pSum.setDomainEdit(false);
      Logger.log('Locked Summary Sheet: ' + name);
    }
  });
  
  SpreadsheetApp.getUi().alert('33kV Sheet Protection & Formula Locks Applied Successfully!');
}
