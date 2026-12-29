/**
 * Keonepoko Elementary School - Staff Sign-In Web App (Code.gs)
 * 1. Run setupSpreadsheet() once to auto-build all 4 tabs, dropdowns, and formulas.
 * 2. Deploy as a Web App (Execute as: Me, Who has access: Anyone / Domain).
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Keonepoko Elementary - Staff Sign-In Portal')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * One-time setup: creates Staff_Directory, Daily_Log, Leave_Forms, Daily_Dashboard, and Recorded_Hours.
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

  const employmentTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Certificated', 'Classified', 'Casual'], true)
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
    staffSheet.appendRow([
      'Employee_ID',
      'Full_Name',
      'Staff_Type',
      'Employment_Type',
      'Department',
      'Email',
      'Active',
      'Notes'
    ]);
    staffSheet.appendRow(['10010001', 'Maria Santos', 'Teacher', 'Certificated', 'Grade 3', 'msantos@school.edu', 'Yes', '']);
    staffSheet.appendRow(['10020002', 'David Chen', 'Educational Assistant', 'Classified', 'SPED', 'dchen@school.edu', 'Yes', '']);
    staffSheet.appendRow(['10030003', 'Keoni Patel', 'Clerk', 'Casual', 'Front Office', 'kpatel@school.edu', 'Yes', '']);
    staffSheet.getRange('A1:H1').setFontWeight('bold').setBackground('#4a0e0e').setFontColor('#f3e5cc');
    staffSheet.setFrozenRows(1);
    staffSheet.getRange('C2:C200').setDataValidation(staffTypeRule);
    staffSheet.getRange('D2:D200').setDataValidation(employmentTypeRule);
    staffSheet.getRange('G2:G200').setDataValidation(activeRule);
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

  // 5. Recorded_Hours (for Classified and Casual daily hours tracking)
  getOrCreateRecordedHoursSheet_(ss);

  // 6. Trigger_Settings (for editing the daily workday missing sign-in trigger)
  if (typeof getOrCreateTriggerSettingsSheet_ === 'function') {
    getOrCreateTriggerSettingsSheet_(ss);
  }
}

/**
 * Resolves column indices dynamically from Staff_Directory's header row so custom column positions work seamlessly.
 */
function getStaffDirectoryColumns_(headerRow) {
  const normalized = (headerRow || []).map(h =>
    String(h || '').trim().toLowerCase().replace(/[\s-]+/g, '_')
  );
  const findCol = (name, fallback) => {
    const idx = normalized.indexOf(name);
    return idx !== -1 ? idx : fallback;
  };
  return {
    empId: findCol('employee_id', 0),
    fullName: findCol('full_name', 1),
    staffType: findCol('staff_type', 2),
    employmentType: findCol('employment_type', -1),
    department: findCol('department', 3),
    email: findCol('email', 4),
    active: findCol('active', 5),
    notes: findCol('notes', 6)
  };
}

/**
 * Normalizes Employment_Type values to canonical labels ('Certificated', 'Classified', 'Casual', or '').
 */
function normalizeEmploymentType_(raw) {
  const val = String(raw || '').trim().toLowerCase();
  if (val === 'certificated') return 'Certificated';
  if (val === 'classified') return 'Classified';
  if (val === 'casual') return 'Casual';
  return String(raw || '').trim();
}

/**
 * Returns true for employment types that track daily hours and can select "End of Shift" (Classified & Casual).
 */
function isHourlyTrackedEmploymentType_(employmentType) {
  const norm = normalizeEmploymentType_(employmentType);
  return norm === 'Classified' || norm === 'Casual';
}

/**
 * Looks up an employee's full name, staff type, and employment type by their 8-digit Employee ID.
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
    if (data.length === 0) {
      return { found: false, message: 'Staff_Directory is empty.' };
    }
    const cols = getStaffDirectoryColumns_(data[0]);

    for (let i = 1; i < data.length; i++) {
      const rowId = String(data[i][cols.empId] || '').trim();
      const rowName = String(data[i][cols.fullName] || '').trim();
      const rowStaffType = String(data[i][cols.staffType] || '').trim();
      const rowEmploymentType = cols.employmentType !== -1
        ? normalizeEmploymentType_(data[i][cols.employmentType])
        : '';
      const rowActive = String(data[i][cols.active] || '').trim().toLowerCase();

      if (rowId === targetId && (rowActive === 'yes' || rowActive === 'true' || rowActive === '')) {
        return {
          found: true,
          name: rowName,
          staffType: rowStaffType,
          employmentType: rowEmploymentType
        };
      }
    }
    return { found: false, message: 'Employee ID not found.' };
  } catch (err) {
    return { found: false, message: 'Lookup error: ' + err.message };
  }
}

/**
 * Called by Index.html when an employee submits Sign In or Sign Out.
 */
function recordAttendance(payload) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const staffSheet = ss.getSheetByName('Staff_Directory');
    const logSheet = ss.getSheetByName('Daily_Log');

    if (!staffSheet || !logSheet) {
      return { success: false, message: 'Spreadsheet not set up yet. Please run setupSpreadsheet() in Apps Script.' };
    }

    const empId = String(payload.employeeId || '').trim();
    const initials = String(payload.initials || '').trim().toUpperCase();
    const isSignOut = payload.action === 'Sign Out' || payload.action === 'Early Sign-Out';
    const actionMode = isSignOut ? 'Sign Out' : 'Sign In';
    const signOutType = isSignOut ? String(payload.signOutType || '').trim() : '';
    const reason = isSignOut && signOutType === 'Leaving Early'
      ? String(payload.reason || '').trim()
      : '';

    if (!empId || !initials) {
      return { success: false, message: 'Employee ID and initials are required.' };
    }

    const staffData = staffSheet.getDataRange().getValues();
    const cols = staffData.length > 0 ? getStaffDirectoryColumns_(staffData[0]) : getStaffDirectoryColumns_([]);
    let matchedName = null;
    let matchedStaffType = '';
    let matchedEmploymentType = '';

    for (let i = 1; i < staffData.length; i++) {
      const rowId = String(staffData[i][cols.empId] || '').trim();
      const rowName = String(staffData[i][cols.fullName] || '').trim();
      const rowStaffType = String(staffData[i][cols.staffType] || '').trim();
      const rowEmploymentType = cols.employmentType !== -1
        ? normalizeEmploymentType_(staffData[i][cols.employmentType])
        : '';
      const rowActive = String(staffData[i][cols.active] || '').trim().toLowerCase();

      if (rowId === empId && (rowActive === 'yes' || rowActive === 'true' || rowActive === '')) {
        matchedName = rowName;
        matchedStaffType = rowStaffType;
        matchedEmploymentType = rowEmploymentType;
        break;
      }
    }

    if (!matchedName) {
      return { success: false, message: 'Employee ID "' + empId + '" was not found in the active Staff Directory.' };
    }

    const isHourlyStaff = isHourlyTrackedEmploymentType_(matchedEmploymentType);

    if (actionMode === 'Sign Out') {
      if (signOutType !== 'End of Shift' && signOutType !== 'Leaving Early') {
        return { success: false, message: 'Please select "End of Shift" or "Leaving Early" to sign out.' };
      }
      if (signOutType === 'End of Shift' && !isHourlyStaff) {
        return { success: false, message: '"End of Shift" is only available for Classified and Casual employees.' };
      }
      if (signOutType === 'Leaving Early' && !reason) {
        return { success: false, message: 'Please provide a reason for leaving early.' };
      }
    }

    const now = new Date();
    const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
    const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
    const timeStr = Utilities.formatDate(now, tz, 'h:mm:ss a');

    // Scan today's Daily_Log entries for this employee
    const logData = logSheet.getDataRange().getValues();
    let existingSignInRow = null;
    let hasSignedOutToday = false;

    for (let j = 1; j < logData.length; j++) {
      const rawDate = logData[j][1];
      if (!rawDate) continue;
      const logDate = isValidDate_(rawDate)
        ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd')
        : String(rawDate).trim();
      const logId = String(logData[j][3] || '').trim();
      const logAction = String(logData[j][6] || '').trim();

      if (logDate === dateStr && logId === empId) {
        if (logAction === 'Sign In' && !existingSignInRow) {
          existingSignInRow = logData[j];
        } else if (
          logAction === 'Sign Out' ||
          logAction === 'Early Sign-Out' ||
          logAction.indexOf('Sign Out') === 0
        ) {
          hasSignedOutToday = true;
        }
      }
    }

    if (actionMode === 'Sign In') {
      if (existingSignInRow) {
        return { success: false, message: matchedName + ', you have already signed in today.' };
      }

      logSheet.appendRow([now, dateStr, timeStr, empId, matchedName, matchedStaffType, 'Sign In', initials, '', '']);

      if (isHourlyStaff) {
        upsertRecordedHoursOnSignIn_(ss, {
          dateStr: dateStr,
          empId: empId,
          fullName: matchedName,
          employmentType: matchedEmploymentType,
          staffType: matchedStaffType,
          signInTimeStr: timeStr
        });
      }

      return {
        success: true,
        message: 'Sign In recorded for ' + matchedName + ' at ' + timeStr + ' (Initials: ' + initials + ').'
      };
    }

    // Sign Out handling: require a recorded Sign In earlier today
    if (!existingSignInRow) {
      return {
        success: false,
        message: matchedName + ', no sign-in record was found for you today. Sign-out could not be recorded — please notify the front office staff of your missed sign-in.'
      };
    }

    if (hasSignedOutToday) {
      return {
        success: false,
        message: matchedName + ', you have already signed out today. Please notify the front office staff if your record needs an adjustment.'
      };
    }

    const logActionLabel = 'Sign Out - ' + signOutType;
    logSheet.appendRow([now, dateStr, timeStr, empId, matchedName, matchedStaffType, logActionLabel, initials, reason, '']);

    let hoursSummary = null;
    if (isHourlyStaff) {
      const signInDate = parseSignInDateTime_(existingSignInRow[0], dateStr, existingSignInRow[2], tz);
      const signInTimeFormatted = formatLogTimeDisplay_(existingSignInRow[2], signInDate, tz);
      const calc = calculateHoursWorked_(signInDate, now);

      upsertRecordedHoursOnSignOut_(ss, tz, {
        dateStr: dateStr,
        empId: empId,
        fullName: matchedName,
        employmentType: matchedEmploymentType,
        staffType: matchedStaffType,
        signInTimeStr: signInTimeFormatted,
        signOutTimeStr: timeStr,
        signOutType: signOutType,
        decimalHours: calc.decimalHours,
        durationText: calc.durationText,
        notes: reason
      });

      hoursSummary = {
        employmentType: matchedEmploymentType,
        signInTime: signInTimeFormatted,
        signOutTime: timeStr,
        signOutType: signOutType,
        decimalHours: calc.decimalHours,
        decimalFormatted: calc.decimalHours.toFixed(2),
        durationText: calc.durationText
      };
    }

    return {
      success: true,
      message: 'Sign Out (' + signOutType + ') recorded for ' + matchedName + ' at ' + timeStr + ' (Initials: ' + initials + ').',
      hoursSummary: hoursSummary
    };
  } catch (err) {
    return { success: false, message: 'Server error: ' + err.message };
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

/**
 * Checks whether a value is a valid Date object (safe across Apps Script V8 realms).
 */
function isValidDate_(val) {
  return Boolean(val && typeof val.getTime === 'function' && !isNaN(val.getTime()));
}

/**
 * Gets or creates the Recorded_Hours tab for Classified and Casual staff.
 */
function getOrCreateRecordedHoursSheet_(ss) {
  const sheetName = 'Recorded_Hours';
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    const headers = [
      'Date',
      'Employee_ID',
      'Full_Name',
      'Employment_Type',
      'Staff_Type',
      'Sign_In_Time',
      'Sign_Out_Time',
      'Sign_Out_Type',
      'Hours_Worked',
      'Duration',
      'Notes'
    ];
    sheet.getRange(1, 1, 1, headers.length)
      .setValues([headers])
      .setFontWeight('bold')
      .setBackground('#4a0e0e')
      .setFontColor('#f3e5cc');
    sheet.setFrozenRows(1);
    sheet.getRange('I2:I1000').setNumberFormat('0.00');
  }
  return sheet;
}

/**
 * Records an initial daily row in Recorded_Hours when a Classified or Casual employee signs in.
 */
function upsertRecordedHoursOnSignIn_(ss, entry) {
  const sheet = getOrCreateRecordedHoursSheet_(ss);
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const rowDate = isValidDate_(data[i][0])
      ? Utilities.formatDate(data[i][0], tz, 'yyyy-MM-dd')
      : String(data[i][0] || '').trim();
    const rowEmpId = String(data[i][1] || '').trim();
    if (rowDate === entry.dateStr && rowEmpId === entry.empId) {
      sheet.getRange(i + 1, 6).setValue(entry.signInTimeStr);
      return;
    }
  }

  sheet.appendRow([
    entry.dateStr,
    entry.empId,
    entry.fullName,
    entry.employmentType,
    entry.staffType,
    entry.signInTimeStr,
    '',
    '',
    '',
    '',
    ''
  ]);
}

/**
 * Updates (or appends if Sign-In was manually added to Daily_Log) today's Recorded_Hours row on Sign Out.
 */
function upsertRecordedHoursOnSignOut_(ss, tz, entry) {
  const sheet = getOrCreateRecordedHoursSheet_(ss);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const rowDate = isValidDate_(data[i][0])
      ? Utilities.formatDate(data[i][0], tz, 'yyyy-MM-dd')
      : String(data[i][0] || '').trim();
    const rowEmpId = String(data[i][1] || '').trim();
    if (rowDate === entry.dateStr && rowEmpId === entry.empId) {
      if (!String(data[i][5] || '').trim()) {
        sheet.getRange(i + 1, 6).setValue(entry.signInTimeStr);
      }
      sheet.getRange(i + 1, 7, 1, 5).setValues([[
        entry.signOutTimeStr,
        entry.signOutType,
        entry.decimalHours,
        entry.durationText,
        entry.notes || String(data[i][10] || '')
      ]]);
      sheet.getRange(i + 1, 9).setNumberFormat('0.00');
      return;
    }
  }

  sheet.appendRow([
    entry.dateStr,
    entry.empId,
    entry.fullName,
    entry.employmentType,
    entry.staffType,
    entry.signInTimeStr,
    entry.signOutTimeStr,
    entry.signOutType,
    entry.decimalHours,
    entry.durationText,
    entry.notes || ''
  ]);
  sheet.getRange(sheet.getLastRow(), 9).setNumberFormat('0.00');
}

/**
 * Parses the Sign-In Date/Time from Daily_Log (handling Date timestamps as well as manual office time strings).
 */
function parseSignInDateTime_(rawTimestamp, dateStr, rawTimeVal, tz) {
  if (isValidDate_(rawTimestamp)) {
    const tsDateStr = Utilities.formatDate(rawTimestamp, tz, 'yyyy-MM-dd');
    if (tsDateStr === dateStr) {
      return rawTimestamp;
    }
  }

  // Fallback for manually entered Daily_Log rows where Timestamp was omitted or date-only
  if (isValidDate_(rawTimeVal)) {
    const timePart = Utilities.formatDate(rawTimeVal, tz, 'HH:mm:ss');
    const parsed = Utilities.parseDate(dateStr + ' ' + timePart, tz, 'yyyy-MM-dd HH:mm:ss');
    if (parsed) return parsed;
  }

  const timeText = String(rawTimeVal || '').trim();
  const match = timeText.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
  if (match) {
    let hours = parseInt(match[1], 10);
    const mins = parseInt(match[2], 10);
    const secs = match[3] ? parseInt(match[3], 10) : 0;
    const meridiem = (match[4] || '').toUpperCase();
    if (meridiem === 'PM' && hours < 12) hours += 12;
    if (meridiem === 'AM' && hours === 12) hours = 0;
    const pad = n => (n < 10 ? '0' + n : String(n));
    const parsed = Utilities.parseDate(
      dateStr + ' ' + pad(hours) + ':' + pad(mins) + ':' + pad(secs),
      tz,
      'yyyy-MM-dd HH:mm:ss'
    );
    if (parsed) return parsed;
  }

  return isValidDate_(rawTimestamp) ? rawTimestamp : new Date();
}

function formatLogTimeDisplay_(rawTimeVal, fallbackDate, tz) {
  if (isValidDate_(rawTimeVal)) {
    return Utilities.formatDate(rawTimeVal, tz, 'h:mm:ss a');
  }
  const str = String(rawTimeVal || '').trim();
  if (str) return str;
  return Utilities.formatDate(fallbackDate, tz, 'h:mm:ss a');
}

function calculateHoursWorked_(signInDate, signOutDate) {
  const diffMs = Math.max(0, signOutDate.getTime() - signInDate.getTime());
  const decimalHours = Number((diffMs / 3600000).toFixed(2));
  const totalMins = Math.round(diffMs / 60000);
  const hrs = Math.floor(totalMins / 60);
  const mins = totalMins % 60;
  const durationText =
    hrs + (hrs === 1 ? ' hr ' : ' hrs ') +
    mins + (mins === 1 ? ' min' : ' mins');
  return { decimalHours: decimalHours, durationText: durationText };
}

