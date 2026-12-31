/**
 * Keonepoko Elementary School - Staff Sign-In Web App (Code.gs)
 * 1. Run setupSpreadsheet() once to auto-build all 4 tabs, dropdowns, and formulas.
 * 2. Deploy as a Web App (Execute as: Me, Who has access: Anyone / Domain).
 */

/**
 * How many of the most recent Daily_Log rows to check for a duplicate
 * sign-in. Should comfortably exceed one day's worth of entries.
 */
const RECENT_LOG_ROWS_TO_CHECK = 500;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Keonepoko Elementary - Staff Sign-In Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * One-time setup: creates Staff_Directory, Daily_Log, Leave_Forms, and Daily_Dashboard.
 */
function setupSpreadsheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const staffTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([
      'Teacher',
      'Educational Assistant',
      'Custodian',
      'Cafeteria',
      'Clerk',
      'Administration',
      'Counselor',
      'Nurse / Health Aide',
      'Other'
    ], true)
    .setAllowInvalid(false)
    .build();

  const paperworkRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No', 'Pending'], true)
    .setAllowInvalid(false)
    .build();

  const activeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Yes', 'No'], true)
    .setAllowInvalid(false)
    .build();

  // 1. Staff_Directory
  let staffSheet = ss.getSheetByName('Staff_Directory');
  if (!staffSheet) {
    staffSheet = ss.insertSheet('Staff_Directory');
    staffSheet.appendRow(['Employee_ID', 'Full_Name', 'Staff_Type', 'Department', 'Email', 'Active', 'Notes']);
    staffSheet.appendRow(['10010001', 'Maria Santos', 'Teacher', 'Grade 3', 'msantos@school.edu', 'Yes', '']);
    staffSheet.appendRow(['10020002', 'David Chen', 'Educational Assistant', 'SPED', 'dchen@school.edu', 'Yes', '']);
    staffSheet.appendRow(['10030003', 'Keoni Patel', 'Administration', 'Front Office', 'kpatel@school.edu', 'Yes', '']);
    staffSheet.getRange('A1:G1').setFontWeight('bold').setBackground('#4a0e0e').setFontColor('#f3e5cc');
    staffSheet.setFrozenRows(1);
    staffSheet.getRange('C2:C200').setDataValidation(staffTypeRule);
    staffSheet.getRange('F2:F200').setDataValidation(activeRule);
  }

  // 2. Daily_Log
  let logSheet = ss.getSheetByName('Daily_Log');
  if (!logSheet) {
    logSheet = ss.insertSheet('Daily_Log');
    logSheet.appendRow(['Timestamp', 'Date', 'Time', 'Employee_ID', 'Full_Name', 'Staff_Type', 'Action', 'Initials', 'Reason', 'Notes']);
    logSheet.getRange('A1:J1').setFontWeight('bold').setBackground('#4a0e0e').setFontColor('#f3e5cc');
    logSheet.setFrozenRows(1);
    logSheet.getRange('F2:F1000').setDataValidation(staffTypeRule);
  }

  // 3. Leave_Forms
  let leaveSheet = ss.getSheetByName('Leave_Forms');
  if (!leaveSheet) {
    leaveSheet = ss.insertSheet('Leave_Forms');
    leaveSheet.appendRow(['Date', 'Employee_ID', 'Full_Name', 'Leave_Type', 'Paperwork_Submitted', 'Notes']);
    leaveSheet.getRange('A1:F1').setFontWeight('bold').setBackground('#4a0e0e').setFontColor('#f3e5cc');
    leaveSheet.setFrozenRows(1);
    leaveSheet.getRange('E2:E500').setDataValidation(paperworkRule);
  }

  // 4. Daily_Dashboard
  let dashSheet = ss.getSheetByName('Daily_Dashboard');
  if (!dashSheet) {
    dashSheet = ss.insertSheet('Daily_Dashboard');
    dashSheet.getRange('A1').setValue('Report Date:').setFontWeight('bold');
    dashSheet.getRange('B1').setFormula('=TODAY()').setNumberFormat('yyyy-mm-dd');
    dashSheet.getRange('A3:G3').setValues([[
      'Employee_ID',
      'Full_Name',
      'Staff_Type',
      'Signed In?',
      'Leave Paperwork Submitted?',
      'Alert Status',
      'Notes'
    ]]).setFontWeight('bold').setBackground('#c5a474').setFontColor('#3a0b0b');
    dashSheet.setFrozenRows(3);

    for (let r = 4; r <= 100; r++) {
      const sr = r - 2;
      dashSheet.getRange(r, 1).setFormula(`=IF(Staff_Directory!A${sr}="","",Staff_Directory!A${sr})`);
      dashSheet.getRange(r, 2).setFormula(`=IF(A${r}="","",Staff_Directory!B${sr})`);
      dashSheet.getRange(r, 3).setFormula(`=IF(A${r}="","",Staff_Directory!C${sr})`);
      dashSheet.getRange(r, 4).setFormula(`=IF(A${r}="","",IF(COUNTIFS(Daily_Log!$B:$B,$B$1,Daily_Log!$D:$D,A${r},Daily_Log!$G:$G,"Sign In")>0,"Yes","No"))`);
      dashSheet.getRange(r, 5).setFormula(`=IF(A${r}="","",IF(COUNTIFS(Leave_Forms!$A:$A,$B$1,Leave_Forms!$B:$B,A${r},Leave_Forms!$E:$E,"Yes")>0,"Yes",IF(COUNTIFS(Leave_Forms!$A:$A,$B$1,Leave_Forms!$B:$B,A${r},Leave_Forms!$E:$E,"Pending")>0,"Pending","No")))`);
      dashSheet.getRange(r, 6).setFormula(`=IF(A${r}="","",IF(D${r}="Yes","Present",IF(E${r}="Yes","Absent - Paperwork OK",IF(E${r}="Pending","Absent - Pending","MISSING LEAVE FORM"))))`);
    }

    dashSheet.getRange('C4:C100').setDataValidation(staffTypeRule);
    dashSheet.getRange('E4:E100').setDataValidation(paperworkRule);

    const alertRange = dashSheet.getRange('F4:F100');
    const missingRule = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('MISSING LEAVE FORM')
      .setBackground('#fee2e2')
      .setFontColor('#991b1b')
      .setBold(true)
      .setRanges([alertRange])
      .build();
    const pendingRule = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Absent - Pending')
      .setBackground('#fef3c7')
      .setFontColor('#92400e')
      .setBold(true)
      .setRanges([alertRange])
      .build();
    dashSheet.setConditionalFormatRules([missingRule, pendingRule]);
  }
}

/**
 * Looks up an employee's full name and staff type by their 8-digit Employee ID.
 */
function lookupEmployee(empId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName('Staff_Directory');
    if (!staffSheet) {
      return { found: false, message: 'Staff_Directory sheet not found.' };
    }
    const targetId = String(empId || '').trim();
    const data = staffSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      const rowId = String(data[i][0]).trim();
      const rowName = String(data[i][1]).trim();
      const rowStaffType = String(data[i][2]).trim();
      const rowActive = String(data[i][5]).trim().toLowerCase();
      if (rowId === targetId && (rowActive === 'yes' || rowActive === 'true' || rowActive === '')) {
        return { found: true, name: rowName, staffType: rowStaffType };
      }
    }
    return { found: false, message: 'Employee ID not found.' };
  } catch (err) {
    return { found: false, message: 'Lookup error: ' + err.message };
  }
}

/**
 * Called by Index.html when an employee submits Sign In or Early Sign-Out.
 */
function recordAttendance(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName('Staff_Directory');
    const logSheet = ss.getSheetByName('Daily_Log');

    if (!staffSheet || !logSheet) {
      return { success: false, message: 'Spreadsheet not set up yet. Please run setupSpreadsheet() in Apps Script.' };
    }

    const empId = String(payload.employeeId || '').trim();
    const initials = String(payload.initials || '').trim().toUpperCase();
    const action = payload.action === 'Early Sign-Out' ? 'Early Sign-Out' : 'Sign In';
    const reason = action === 'Early Sign-Out' ? String(payload.reason || '').trim() : '';

    if (!empId || !initials) {
      return { success: false, message: 'Employee ID and initials are required.' };
    }
    if (action === 'Early Sign-Out' && !reason) {
      return { success: false, message: 'Please provide a reason for signing out early.' };
    }

    const staffData = staffSheet.getDataRange().getValues();
    let matchedName = null;
    let matchedStaffType = '';
    for (let i = 1; i < staffData.length; i++) {
      const rowId = String(staffData[i][0]).trim();
      const rowName = String(staffData[i][1]).trim();
      const rowStaffType = String(staffData[i][2]).trim();
      const rowActive = String(staffData[i][5]).trim().toLowerCase();
      if (rowId === empId && (rowActive === 'yes' || rowActive === 'true' || rowActive === '')) {
        matchedName = rowName;
        matchedStaffType = rowStaffType;
        break;
      }
    }

    if (!matchedName) {
      return { success: false, message: 'Employee ID "' + empId + '" was not found in the active Staff Directory.' };
    }

    const now = new Date();
    const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
    const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const timeStr = Utilities.formatDate(now, tz, 'h:mm:ss a');

    if (action === 'Sign In') {
      // Only scan the most recent rows: new entries are always appended at the
      // bottom, so today's sign-ins are near the end. This keeps sign-in fast
      // even after the log has grown to thousands of rows.
      const lastRow = logSheet.getLastRow();
      const startRow = Math.max(2, lastRow - RECENT_LOG_ROWS_TO_CHECK + 1);
      const numRows = lastRow - startRow + 1;
      const logData = numRows > 0
        ? logSheet.getRange(startRow, 1, numRows, 7).getValues()
        : [];
      for (let j = 0; j < logData.length; j++) {
        const rawDate = logData[j][1];
        if (!rawDate) continue;
        const logDate = rawDate instanceof Date
          ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd')
          : String(rawDate).trim();
        const logId = String(logData[j][3]).trim();
        const logAction = String(logData[j][6]).trim();
        if (logDate === dateStr && logId === empId && logAction === 'Sign In') {
          return { success: false, message: matchedName + ', you have already signed in today.' };
        }
      }
    }

    logSheet.appendRow([now, dateStr, timeStr, empId, matchedName, matchedStaffType, action, initials, reason, '']);

    return {
      success: true,
      message: action + ' recorded for ' + matchedName + ' at ' + timeStr + ' (Initials: ' + initials + ').'
    };
  } catch (err) {
    return { success: false, message: 'Server error: ' + err.message };
  }
}
