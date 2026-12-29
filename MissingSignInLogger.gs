/**
 * Configuration for Daily Missing Sign-In Logger & Emailer
 */
const MISSING_LOG_CONFIG = {
  DASHBOARD_SHEET: 'Daily_Dashboard',
  DIRECTORY_SHEET: 'Staff_Directory',
  ARCHIVE_SHEET: 'Missing_Sign_In_Log',
  SETTINGS_SHEET: 'Trigger_Settings',
  TRIGGER_HOUR_HST: 9, // Default fallback hour (9:00 AM HST)
  TRIGGER_MINUTE_HST: 0, // Default fallback minute
  SKIP_EMAIL_IF_LEAVE_SUBMITTED: true, // Don't email staff who already turned in a leave form
  // Default holidays seeded into Trigger_Settings when first created
  HOLIDAYS: [
    '2026-12-25',
    '2027-01-01'
  ],
  EMAIL_SUBJECT_PREFIX: 'Reminder: Daily Sign-In Missed',
  EMAIL_BODY_TEMPLATE:
    'Aloha,\n\n' +
    'Our records show that you did not sign in on {{DATE}}. ' +
    'Please stop by the front office or reply to confirm whether you were on campus or need to submit a leave form.\n\n' +
    'Mahalo,\nFront Office'
};

/**
 * Adds the Office Manager menu to the Google Sheet.
 * NOTE: If your existing Code.gs already has an onOpen() function,
 * remove this onOpen() wrapper and call addMissingSignInMenu() inside your existing onOpen().
 */
function onOpen() {
  addMissingSignInMenu();
}

function addMissingSignInMenu() {
  SpreadsheetApp.getUi()
    .createMenu('Sign-In Admin')
    .addItem('1. Log Today\'s Missing Sign-Ins Now', 'logDailyMissingSignInsManual')
    .addSeparator()
    .addItem('2. Create BCC Gmail Draft for Today', 'createBccDraftForToday')
    .addItem('3. Send Individual Reminder Emails for Today', 'sendIndividualEmailsForToday')
    .addSeparator()
    .addItem('Edit Daily Workday Trigger (Settings Tab)', 'openTriggerSettingsTab')
    .addItem('Apply / Sync Trigger Settings', 'applyWorkdayTriggerSettings')
    .addSeparator()
    .addItem('Setup Recorded Hours Tab', 'setupRecordedHoursTabManual')
    .addToUi();
}

/**
 * Menu helper so the Office Manager can initialize the Recorded_Hours tab anytime.
 */
function setupRecordedHoursTabManual() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (typeof getOrCreateRecordedHoursSheet_ === 'function') {
    getOrCreateRecordedHoursSheet_(ss);
  }
  SpreadsheetApp.getUi().alert('The "Recorded_Hours" tab is ready.');
}

/**
 * Trigger handler for automated daily runs (reads live schedule, status, weekdays, and holidays from Trigger_Settings).
 */
function logDailyMissingSignIns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const now = new Date();
  const dayOfWeek = Number(Utilities.formatDate(now, tz, 'u')); // 1 = Mon ... 7 = Sun
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

  const settings = getWorkdayTriggerSettings_(ss, tz);

  // Skip if trigger is Paused or Off
  if (settings.status !== 'Enabled') return;

  // Skip if today's day of week is unchecked
  if (!settings.activeDays[dayOfWeek]) return;

  // Skip if today matches a configured holiday or holiday date range
  if (isHolidayDate_(todayStr, settings.holidays)) return;

  recordMissingForDate_(ss, todayStr, false);
}

/**
 * Manual menu trigger so the Office Manager can run a snapshot anytime with feedback.
 */
function logDailyMissingSignInsManual() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const addedCount = recordMissingForDate_(ss, todayStr, true);

  SpreadsheetApp.getUi().alert(
    `Logged ${addedCount} new missing sign-in record(s) for ${todayStr} (Certificated & Classified) in "${MISSING_LOG_CONFIG.ARCHIVE_SHEET}".`
  );
}

/**
 * Builds a lookup map from Staff_Directory using header names so column order changes don't break lookups.
 */
function buildDirectoryLookup_(dirSheet) {
  const dirValues = dirSheet.getDataRange().getValues();
  const directoryMap = new Map();
  if (dirValues.length === 0) {
    return { directoryMap: directoryMap, hasEmploymentTypeCol: false };
  }

  const cols = typeof getStaffDirectoryColumns_ === 'function'
    ? getStaffDirectoryColumns_(dirValues[0])
    : (function (headerRow) {
        const norm = (headerRow || []).map(h =>
          String(h || '').trim().toLowerCase().replace(/[\s-]+/g, '_')
        );
        const idx = (name, fb) => (norm.indexOf(name) !== -1 ? norm.indexOf(name) : fb);
        return {
          empId: idx('employee_id', 0),
          fullName: idx('full_name', 1),
          staffType: idx('staff_type', 2),
          employmentType: idx('employment_type', -1),
          email: idx('email', 4),
          active: idx('active', 5)
        };
      })(dirValues[0]);

  const hasEmploymentTypeCol = cols.employmentType !== -1;

  for (let i = 1; i < dirValues.length; i++) {
    const empId = String(dirValues[i][cols.empId] || '').trim();
    if (!empId) continue;
    const email = String(dirValues[i][cols.email] || '').trim();
    const activeVal = String(dirValues[i][cols.active] || '').trim().toLowerCase();
    const staffType = String(dirValues[i][cols.staffType] || '').trim();
    const employmentType = hasEmploymentTypeCol
      ? String(dirValues[i][cols.employmentType] || '').trim()
      : '';

    // Keep entry with an email if duplicate IDs exist in Staff_Directory
    if (!directoryMap.has(empId) || (!directoryMap.get(empId).email && email)) {
      directoryMap.set(empId, {
        email: email,
        isActive: activeVal !== 'no' && activeVal !== 'false',
        staffType: staffType,
        employmentType: employmentType
      });
    }
  }

  return { directoryMap: directoryMap, hasEmploymentTypeCol: hasEmploymentTypeCol };
}

/**
 * Only Certificated and Classified staff are tracked and emailed for missing sign-ins.
 */
function isTrackedForMissingSignIn_(employmentType, hasEmploymentTypeCol) {
  if (!hasEmploymentTypeCol) return true;
  const norm = String(employmentType || '').trim().toLowerCase();
  return norm === 'certificated' || norm === 'classified';
}

/**
 * Core function that snapshots missing sign-ins into Missing_Sign_In_Log.
 */
function recordMissingForDate_(ss, todayStr, isManual) {
  SpreadsheetApp.flush(); // Ensure Daily_Dashboard formulas recalculate first

  const dashSheet = ss.getSheetByName(MISSING_LOG_CONFIG.DASHBOARD_SHEET);
  const dirSheet = ss.getSheetByName(MISSING_LOG_CONFIG.DIRECTORY_SHEET);
  if (!dashSheet || !dirSheet) {
    throw new Error('Could not find Daily_Dashboard or Staff_Directory tabs.');
  }

  const archiveSheet = getOrCreateArchiveSheet_(ss);
  const { directoryMap, hasEmploymentTypeCol } = buildDirectoryLookup_(dirSheet);

  // Check existing archive rows for today to prevent duplicates
  const archiveValues = archiveSheet.getDataRange().getValues();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const alreadyLoggedIds = new Set();
  for (let i = 1; i < archiveValues.length; i++) {
    const rowDate = formatCellDate_(archiveValues[i][0], tz);
    const rowEmpId = String(archiveValues[i][1]).trim();
    if (rowDate === todayStr && rowEmpId) {
      alreadyLoggedIds.add(rowEmpId);
    }
  }

  // Read Daily_Dashboard:
  // Col A: Employee_ID | B: Full_Name | C: Staff_Type | D: Signed In? | E: Leave Paperwork Submitted? | F: Alert Status
  const dashValues = dashSheet.getDataRange().getValues();
  const rowsToAppend = [];

  let dashStartRow = 1;
  for (let r = 0; r < dashValues.length; r++) {
    if (String(dashValues[r][0]).trim() === 'Employee_ID') {
      dashStartRow = r + 1;
      break;
    }
  }

  for (let i = dashStartRow; i < dashValues.length; i++) {
    const empId = String(dashValues[i][0]).trim();
    const fullName = String(dashValues[i][1]).trim();
    if (!empId || !fullName || empId.startsWith('#') || fullName.startsWith('#')) continue;
    if (alreadyLoggedIds.has(empId)) continue;

    const signedIn = String(dashValues[i][3]).trim().toLowerCase();
    if (signedIn === 'yes') continue;

    const dirInfo = directoryMap.get(empId);
    if (!dirInfo || !dirInfo.isActive) continue;
    if (!isTrackedForMissingSignIn_(dirInfo.employmentType, hasEmploymentTypeCol)) continue;

    const staffType = String(dashValues[i][2] || dirInfo.staffType).trim();
    const leaveSubmitted = String(dashValues[i][4] || 'No').trim();
    const alertStatus = String(dashValues[i][5] || '').trim();

    rowsToAppend.push([
      todayStr,
      empId,
      fullName,
      staffType,
      dirInfo.email,
      leaveSubmitted,
      alertStatus,
      'Not Sent'
    ]);
    alreadyLoggedIds.add(empId); // Deduplicate within the same run
  }

  if (rowsToAppend.length > 0) {
    archiveSheet
      .getRange(archiveSheet.getLastRow() + 1, 1, rowsToAppend.length, rowsToAppend[0].length)
      .setValues(rowsToAppend);
  }

  return rowsToAppend.length;
}

/**
 * Option A: Creates a single Gmail Draft with all of today's un-emailed missing staff in BCC.
 */
function createBccDraftForToday() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  // Ensure today's log is up to date first
  recordMissingForDate_(ss, todayStr, true);

  const archiveSheet = getOrCreateArchiveSheet_(ss);
  const dirSheet = ss.getSheetByName(MISSING_LOG_CONFIG.DIRECTORY_SHEET);
  const dirLookup = dirSheet ? buildDirectoryLookup_(dirSheet) : null;
  const targets = getTodaysEmailTargets_(archiveSheet, todayStr, tz, dirLookup);

  if (targets.validEmails.length === 0) {
    ui.alert(
      `No un-emailed Certificated or Classified staff with valid email addresses found for ${todayStr}.` +
      (targets.missingEmailNames.length > 0
        ? `\n\nMissing email in Staff_Directory for (${targets.missingEmailNames.length}):\n` +
          targets.missingEmailNames.slice(0, 10).join(', ') +
          (targets.missingEmailNames.length > 10 ? '...' : '')
        : '')
    );
    return;
  }

  const subject = `${MISSING_LOG_CONFIG.EMAIL_SUBJECT_PREFIX} (${todayStr})`;
  const body = MISSING_LOG_CONFIG.EMAIL_BODY_TEMPLATE.replace('{{DATE}}', todayStr);
  const currentUserEmail = Session.getActiveUser().getEmail();

  GmailApp.createDraft(currentUserEmail, subject, body, {
    bcc: targets.validEmails.join(',')
  });

  const stamp = `Draft Created (${Utilities.formatDate(new Date(), tz, 'HH:mm')})`;
  targets.rowNumbers.forEach(rowNum => {
    archiveSheet.getRange(rowNum, 8).setValue(stamp);
  });

  let msg = `Gmail Draft created with ${targets.validEmails.length} recipient(s) in BCC.\nOpen Gmail > Drafts to review and click Send.`;
  if (targets.missingEmailNames.length > 0) {
    msg += `\n\nNote: ${targets.missingEmailNames.length} logged staff member(s) had no email in Staff_Directory.`;
  }
  ui.alert(msg);
}

/**
 * Option B: Sends individual reminder emails directly after confirmation.
 */
function sendIndividualEmailsForToday() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  recordMissingForDate_(ss, todayStr, true);

  const archiveSheet = getOrCreateArchiveSheet_(ss);
  const dirSheet = ss.getSheetByName(MISSING_LOG_CONFIG.DIRECTORY_SHEET);
  const dirLookup = dirSheet ? buildDirectoryLookup_(dirSheet) : null;
  const targets = getTodaysEmailTargets_(archiveSheet, todayStr, tz, dirLookup);

  if (targets.items.length === 0) {
    ui.alert(`No un-emailed Certificated or Classified staff with valid email addresses found for ${todayStr}.`);
    return;
  }

  const confirm = ui.alert(
    'Confirm Individual Emails',
    `Send individual reminder emails to ${targets.items.length} Certificated/Classified staff member(s) for ${todayStr}?`,
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const subject = `${MISSING_LOG_CONFIG.EMAIL_SUBJECT_PREFIX} (${todayStr})`;
  const stamp = `Sent (${Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm')})`;

  targets.items.forEach(item => {
    const personalizedBody =
      `Aloha ${item.name},\n\n` +
      `Our records show that you did not sign in on ${todayStr}. ` +
      `Please stop by the front office or reply to confirm whether you were on campus or need to submit a leave form.\n\n` +
      `Mahalo,\nFront Office`;

    MailApp.sendEmail(item.email, subject, personalizedBody);
    archiveSheet.getRange(item.rowNum, 8).setValue(stamp);
  });

  ui.alert(`Sent ${targets.items.length} reminder email(s).`);
}

/**
 * Opens (and creates if needed) the Trigger_Settings tab and enables automatic sync on edit.
 */
function openTriggerSettingsTab() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const sheet = getOrCreateTriggerSettingsSheet_(ss);
  ensureSettingsAutoSyncTrigger_(ss);
  refreshTriggerStatusDisplay_(ss, tz);
  ss.setActiveSheet(sheet);
}

/**
 * Reads Trigger_Settings, installs/updates/removes the daily clock trigger, and shows confirmation.
 */
function applyWorkdayTriggerSettings() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const sheet = getOrCreateTriggerSettingsSheet_(ss);
  const settings = getWorkdayTriggerSettings_(ss, tz);

  if (!settings.timeValid) {
    ss.setActiveSheet(sheet);
    ui.alert(
      'Invalid Trigger Time',
      'Please enter a valid time in "Trigger Time (HST)" (for example: 8:30 AM, 9:00 AM, or 14:15), then try again.',
      ui.ButtonSet.OK
    );
    return;
  }

  const summary = syncWorkdayClockTrigger_(ss, settings, tz);
  ui.alert('Daily Workday Trigger Updated', summary, ui.ButtonSet.OK);
}

/**
 * Backwards-compatible alias for setupWorkdayTrigger().
 */
function setupWorkdayTrigger() {
  applyWorkdayTriggerSettings();
}

/**
 * Installable onEdit handler that auto-syncs clock triggers when Trigger_Settings is edited.
 */
function handleTriggerSettingsEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (!sheet || sheet.getName() !== MISSING_LOG_CONFIG.SETTINGS_SHEET) return;

  const startRow = e.range.getRow();
  const endRow = e.range.getLastRow();
  const startCol = e.range.getColumn();
  const endCol = e.range.getLastColumn();

  // Ignore header row or programmatic status row (row 12)
  if (endRow <= 1 || (startRow === 12 && endRow === 12 && startCol <= 3)) return;

  const ss = sheet.getParent();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const settings = getWorkdayTriggerSettings_(ss, tz);

  const editedStatusOrTime = startCol <= 2 && endCol >= 2 && startRow <= 3 && endRow >= 2;
  const editedDays = startCol <= 2 && endCol >= 2 && startRow <= 10 && endRow >= 4;
  const editedHolidays = startCol <= 7 && endCol >= 5 && endRow >= 2;

  if (editedStatusOrTime) {
    if (!settings.timeValid) {
      updateStatusRowCells_(
        sheet,
        'Invalid Time Format',
        'Enter a valid HST time in B3 (e.g., 8:30 AM or 9:00 AM).'
      );
      if (typeof ss.toast === 'function') {
        ss.toast('Invalid time in Trigger Time (HST). Use formats like 8:30 AM.', 'Trigger Settings', 6);
      }
      return;
    }
    syncWorkdayClockTrigger_(ss, settings, tz);
    if (typeof ss.toast === 'function') {
      ss.toast(
        `Trigger synced: ${settings.status} (${settings.timeDisplay} HST, ${formatActiveDaysSummary_(settings.activeDays)}).`,
        'Sign-In Admin',
        5
      );
    }
  } else if (editedDays || editedHolidays) {
    refreshTriggerStatusDisplay_(ss, tz);
    if (typeof ss.toast === 'function') {
      ss.toast('Workday schedule and holiday exclusions saved.', 'Sign-In Admin', 4);
    }
  }
}

/**
 * Installs/deletes the daily clock trigger to match Trigger_Settings and updates the Live Trigger Status row.
 */
function syncWorkdayClockTrigger_(ss, settings, tz) {
  const handlerName = 'logDailyMissingSignIns';
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ensureSettingsAutoSyncTrigger_(ss);

  if (settings.status !== 'Off') {
    createDailyClockTriggerAt_(handlerName, settings.hour, settings.minute);
  }

  return refreshTriggerStatusDisplay_(ss, tz);
}

function createDailyClockTriggerAt_(handlerName, hour, minute) {
  try {
    const builder = ScriptApp.newTrigger(handlerName)
      .timeBased()
      .everyDays(1)
      .atHour(hour);
    if (typeof builder.nearMinute === 'function') {
      builder.nearMinute(minute);
    }
    builder.inTimezone('Pacific/Honolulu').create();
  } catch (_) {
    // Fallback to nearest 15-minute bucket or hour-only if Apps Script rejects a specific minute
    const snapped = (Math.round(minute / 15) * 15) % 60;
    const fallbackBuilder = ScriptApp.newTrigger(handlerName)
      .timeBased()
      .everyDays(1)
      .atHour(hour);
    if (typeof fallbackBuilder.nearMinute === 'function' && snapped > 0) {
      fallbackBuilder.nearMinute(snapped);
    }
    fallbackBuilder.inTimezone('Pacific/Honolulu').create();
  }
}

/**
 * Ensures an installable spreadsheet onEdit trigger exists so edits in Trigger_Settings sync automatically.
 */
function ensureSettingsAutoSyncTrigger_(ss) {
  const editHandler = 'handleTriggerSettingsEdit';
  const exists = ScriptApp.getProjectTriggers().some(
    t => t.getHandlerFunction() === editHandler
  );
  if (!exists) {
    ScriptApp.newTrigger(editHandler)
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  }
}

/**
 * Creates the Trigger_Settings tab with dropdowns, weekday checkboxes, and a holiday calendar table if not present.
 */
function getOrCreateTriggerSettingsSheet_(ss) {
  let sheet = ss.getSheetByName(MISSING_LOG_CONFIG.SETTINGS_SHEET);
  if (sheet) return sheet;

  sheet = ss.insertSheet(MISSING_LOG_CONFIG.SETTINGS_SHEET);

  const defaultTime = formatHourMinute12_(
    MISSING_LOG_CONFIG.TRIGGER_HOUR_HST,
    MISSING_LOG_CONFIG.TRIGGER_MINUTE_HST || 0
  );

  const configRows = [
    ['Trigger Setting', 'Value', 'Notes / Instructions'],
    ['Trigger Status', 'Enabled', 'Enabled = active; Paused = temporarily skip runs; Off = remove daily background trigger.'],
    ['Trigger Time (HST)', defaultTime, 'Pick or type a time in HST (e.g., 8:30 AM, 9:00 AM, 2:15 PM). Apps Script fires within +/- 15 mins.'],
    ['Monday', true, 'Check the days of the week when missing sign-ins should be logged.'],
    ['Tuesday', true, ''],
    ['Wednesday', true, ''],
    ['Thursday', true, ''],
    ['Friday', true, ''],
    ['Saturday', false, ''],
    ['Sunday', false, ''],
    ['', '', ''],
    ['Live Trigger Status', 'Not Synced Yet', 'Click "Sign-In Admin > Apply / Sync Trigger Settings" once to activate.']
  ];

  sheet.getRange(1, 1, configRows.length, 3).setValues(configRows);
  sheet.getRange('A1:C1').setFontWeight('bold').setBackground('#4a0e0e').setFontColor('#f3e5cc');
  sheet.getRange('A2:A10').setFontWeight('bold');
  sheet.getRange('C2:C10').setFontColor('#57534e');
  sheet.getRange('A12:C12').setBackground('#fdf6ec');
  sheet.getRange('A12:B12').setFontWeight('bold').setFontColor('#4a0e0e');

  // Status dropdown (B2)
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Enabled', 'Paused', 'Off'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('B2').setDataValidation(statusRule);

  // Time dropdown (B3) - allow custom typed times as well
  const timeOptions = [
    '6:00 AM', '6:30 AM',
    '7:00 AM', '7:15 AM', '7:30 AM', '7:45 AM',
    '8:00 AM', '8:15 AM', '8:30 AM', '8:45 AM',
    '9:00 AM', '9:15 AM', '9:30 AM', '9:45 AM',
    '10:00 AM', '10:15 AM', '10:30 AM', '10:45 AM',
    '11:00 AM', '11:30 AM',
    '12:00 PM', '12:30 PM',
    '1:00 PM', '1:30 PM',
    '2:00 PM', '2:30 PM',
    '3:00 PM', '3:30 PM',
    '4:00 PM'
  ];
  const timeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(timeOptions, true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange('B3').setNumberFormat('@').setDataValidation(timeRule).setValue(defaultTime);

  // Weekday checkboxes (B4:B10)
  const checkboxBuilder = SpreadsheetApp.newDataValidation();
  if (typeof checkboxBuilder.requireCheckbox === 'function') {
    sheet.getRange('B4:B10').setDataValidation(checkboxBuilder.requireCheckbox().build());
  }

  // Holiday / Non-Workday table (Columns E:G)
  sheet.getRange('E1:G1')
    .setValues([['Holiday_Start_Date', 'Holiday_End_Date (Optional)', 'Holiday / Break Description']])
    .setFontWeight('bold')
    .setBackground('#4a0e0e')
    .setFontColor('#f3e5cc');

  const defaultHolidays = (MISSING_LOG_CONFIG.HOLIDAYS || []).map(d => {
    let label = 'Holiday / Non-Workday';
    if (d.endsWith('-12-25')) label = 'Christmas Day';
    else if (d.endsWith('-01-01')) label = 'New Year\'s Day';
    return [d, '', label];
  });
  if (defaultHolidays.length > 0) {
    sheet.getRange(2, 5, defaultHolidays.length, 3).setValues(defaultHolidays);
  }

  const dateValidationBuilder = SpreadsheetApp.newDataValidation();
  if (typeof dateValidationBuilder.requireDate === 'function') {
    const dateRule = dateValidationBuilder.requireDate().setAllowInvalid(false).build();
    sheet.getRange('E2:F200').setDataValidation(dateRule).setNumberFormat('yyyy-mm-dd');
  }

  // Conditional formatting for Trigger Status cell (B2)
  if (typeof SpreadsheetApp.newConditionalFormatRule === 'function') {
    const statusCell = sheet.getRange('B2');
    const enabledFmt = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Enabled')
      .setBackground('#dcfce7')
      .setFontColor('#166534')
      .setBold(true)
      .setRanges([statusCell])
      .build();
    const pausedFmt = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Paused')
      .setBackground('#fef3c7')
      .setFontColor('#92400e')
      .setBold(true)
      .setRanges([statusCell])
      .build();
    const offFmt = SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Off')
      .setBackground('#fee2e2')
      .setFontColor('#991b1b')
      .setBold(true)
      .setRanges([statusCell])
      .build();
    sheet.setConditionalFormatRules([enabledFmt, pausedFmt, offFmt]);
  }

  sheet.setFrozenRows(1);
  if (typeof sheet.setColumnWidth === 'function') {
    sheet.setColumnWidth(1, 185);
    sheet.setColumnWidth(2, 165);
    sheet.setColumnWidth(3, 420);
    sheet.setColumnWidth(4, 30);
    sheet.setColumnWidth(5, 155);
    sheet.setColumnWidth(6, 195);
    sheet.setColumnWidth(7, 240);
  }

  return sheet;
}

/**
 * Reads current workday trigger settings from Trigger_Settings (or falls back to MISSING_LOG_CONFIG defaults).
 */
function getWorkdayTriggerSettings_(ss, tz) {
  const defaultHour = MISSING_LOG_CONFIG.TRIGGER_HOUR_HST;
  const defaultMin = MISSING_LOG_CONFIG.TRIGGER_MINUTE_HST || 0;
  const defaults = {
    status: 'Enabled',
    hour: defaultHour,
    minute: defaultMin,
    timeDisplay: formatHourMinute12_(defaultHour, defaultMin),
    timeValid: true,
    activeDays: { 1: true, 2: true, 3: true, 4: true, 5: true, 6: false, 7: false },
    holidays: (MISSING_LOG_CONFIG.HOLIDAYS || []).map(d => ({ start: d, end: d }))
  };

  const sheet = ss.getSheetByName(MISSING_LOG_CONFIG.SETTINGS_SHEET);
  if (!sheet) return defaults;

  const values = sheet.getDataRange().getValues();
  if (values.length <= 1) return defaults;

  const dayNameToIso = {
    monday: 1,
    tuesday: 2,
    wednesday: 3,
    thursday: 4,
    friday: 5,
    saturday: 6,
    sunday: 7
  };

  let status = defaults.status;
  let hour = defaults.hour;
  let minute = defaults.minute;
  let timeDisplay = defaults.timeDisplay;
  let timeValid = true;
  const activeDays = Object.assign({}, defaults.activeDays);

  for (let r = 1; r < values.length; r++) {
    const rawKey = String(values[r][0] || '').trim().toLowerCase();
    const rawVal = values[r][1];
    if (!rawKey) continue;

    if (rawKey === 'trigger status') {
      const s = String(rawVal || '').trim().toLowerCase();
      if (s === 'paused') status = 'Paused';
      else if (s === 'off' || s === 'disabled' || s === 'no' || s === 'false') status = 'Off';
      else status = 'Enabled';
    } else if (rawKey.indexOf('trigger time') === 0) {
      const parsedTime = parseTriggerTimeCell_(rawVal, tz);
      if (parsedTime.valid) {
        hour = parsedTime.hour;
        minute = parsedTime.minute;
        timeDisplay = parsedTime.display;
      } else {
        timeValid = false;
      }
    } else {
      for (const dayName in dayNameToIso) {
        if (rawKey === dayName || rawKey.endsWith(dayName)) {
          activeDays[dayNameToIso[dayName]] = parseCheckboxBool_(rawVal);
        }
      }
    }
  }

  // Parse Holidays from Columns E (index 4) and F (index 5)
  const holidays = [];
  for (let r = 1; r < values.length; r++) {
    const startStr = normalizeSheetDateStr_(values[r][4], tz);
    const endStr = normalizeSheetDateStr_(values[r][5], tz);
    if (!startStr && !endStr) continue;
    const effectiveStart = startStr || endStr;
    const effectiveEnd = endStr || startStr;
    const lo = effectiveStart <= effectiveEnd ? effectiveStart : effectiveEnd;
    const hi = effectiveStart <= effectiveEnd ? effectiveEnd : effectiveStart;
    holidays.push({ start: lo, end: hi });
  }

  return {
    status: status,
    hour: hour,
    minute: minute,
    timeDisplay: timeDisplay,
    timeValid: timeValid,
    activeDays: activeDays,
    holidays: holidays
  };
}

function isHolidayDate_(todayStr, holidays) {
  for (let i = 0; i < (holidays || []).length; i++) {
    const h = holidays[i];
    if (!h || !h.start) continue;
    const end = h.end || h.start;
    if (todayStr >= h.start && todayStr <= end) {
      return true;
    }
  }
  return false;
}

function parseCheckboxBool_(val) {
  if (val === true) return true;
  if (val === false || val === null || val === undefined) return false;
  const s = String(val).trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1' || s === 'checked';
}

function parseTriggerTimeCell_(rawVal, tz) {
  if (rawVal && typeof rawVal.getTime === 'function' && !isNaN(rawVal.getTime())) {
    const h = Number(Utilities.formatDate(rawVal, tz, 'H'));
    const m = Number(Utilities.formatDate(rawVal, tz, 'm'));
    return { valid: true, hour: h, minute: m, display: formatHourMinute12_(h, m) };
  }

  if (typeof rawVal === 'number' && !isNaN(rawVal)) {
    if (Number.isInteger(rawVal) && rawVal >= 0 && rawVal <= 23) {
      return { valid: true, hour: rawVal, minute: 0, display: formatHourMinute12_(rawVal, 0) };
    }
    if (rawVal >= 0 && rawVal < 1) {
      const totalMins = Math.round(rawVal * 1440) % 1440;
      const h = Math.floor(totalMins / 60);
      const m = totalMins % 60;
      return { valid: true, hour: h, minute: m, display: formatHourMinute12_(h, m) };
    }
  }

  const str = String(rawVal || '').trim();
  const match = str.match(/^(\d{1,2})(?::(\d{2}))?(?::\d{2})?\s*(AM|PM)?$/i);
  if (!match) {
    return { valid: false, hour: 9, minute: 0, display: '' };
  }

  let h = parseInt(match[1], 10);
  const m = match[2] !== undefined ? parseInt(match[2], 10) : 0;
  const meridiem = (match[3] || '').toUpperCase();

  if (m < 0 || m > 59) return { valid: false, hour: 9, minute: 0, display: '' };

  if (meridiem) {
    if (h < 1 || h > 12) return { valid: false, hour: 9, minute: 0, display: '' };
    if (meridiem === 'PM' && h < 12) h += 12;
    if (meridiem === 'AM' && h === 12) h = 0;
  } else if (h < 0 || h > 23) {
    return { valid: false, hour: 9, minute: 0, display: '' };
  }

  return { valid: true, hour: h, minute: m, display: formatHourMinute12_(h, m) };
}

function formatHourMinute12_(hour, minute) {
  const ampm = hour >= 12 ? 'PM' : 'AM';
  const h12 = hour % 12 || 12;
  const mm = minute < 10 ? '0' + minute : String(minute);
  return `${h12}:${mm} ${ampm}`;
}

function formatActiveDaysSummary_(activeDays) {
  const names = [
    [1, 'Mon'],
    [2, 'Tue'],
    [3, 'Wed'],
    [4, 'Thu'],
    [5, 'Fri'],
    [6, 'Sat'],
    [7, 'Sun']
  ];
  const enabled = names.filter(([d]) => activeDays[d]).map(([, label]) => label);
  if (enabled.length === 0) return 'No days selected';
  if (enabled.join(',') === 'Mon,Tue,Wed,Thu,Fri') return 'Mon–Fri';
  if (enabled.length === 7) return 'Every day';
  return enabled.join(', ');
}

function normalizeSheetDateStr_(val, tz) {
  if (!val && val !== 0) return '';
  if (val && typeof val.getTime === 'function' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  const str = String(val).trim();
  if (!str) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(str)) return str;
  const usMatch = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (usMatch) {
    const mm = usMatch[1].padStart(2, '0');
    const dd = usMatch[2].padStart(2, '0');
    return `${usMatch[3]}-${mm}-${dd}`;
  }
  return '';
}

function refreshTriggerStatusDisplay_(ss, tz) {
  const sheet = ss.getSheetByName(MISSING_LOG_CONFIG.SETTINGS_SHEET);
  const settings = getWorkdayTriggerSettings_(ss, tz);
  const hasClockTrigger = ScriptApp.getProjectTriggers().some(
    t => t.getHandlerFunction() === 'logDailyMissingSignIns'
  );
  const daysSummary = formatActiveDaysSummary_(settings.activeDays);
  const holidayCount = settings.holidays.length;
  const stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');

  let stateText = '';
  let detailText = '';

  if (settings.status === 'Off' || !hasClockTrigger) {
    stateText = settings.status === 'Off' ? 'Off (Trigger Removed)' : 'Not Installed Yet';
    detailText = settings.status === 'Off'
      ? `Daily background trigger removed (${stamp} HST). Set Status to Enabled to reactivate.`
      : 'Click "Sign-In Admin > Apply / Sync Trigger Settings" to activate.';
  } else if (settings.status === 'Paused') {
    stateText = 'Paused';
    detailText = `Trigger is paused — scheduled runs (${settings.timeDisplay} HST, ${daysSummary}) are skipped until re-enabled. (${stamp} HST)`;
  } else {
    stateText = `Active (~${settings.timeDisplay} HST)`;
    detailText = `Runs ${daysSummary} (~${settings.timeDisplay} HST, +/- 15m), skipping ${holidayCount} holiday entry/entries. Synced ${stamp} HST.`;
  }

  if (sheet) {
    updateStatusRowCells_(sheet, stateText, detailText);
  }

  return `${stateText}\n${detailText}`;
}

function updateStatusRowCells_(sheet, stateText, detailText) {
  const data = sheet.getDataRange().getValues();
  let statusRow = 12;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][0] || '').trim().toLowerCase() === 'live trigger status') {
      statusRow = r + 1;
      break;
    }
  }
  sheet.getRange(statusRow, 2, 1, 2).setValues([[stateText, detailText]]);
}

/**
 * Helpers
 */
function getOrCreateArchiveSheet_(ss) {
  let sheet = ss.getSheetByName(MISSING_LOG_CONFIG.ARCHIVE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(MISSING_LOG_CONFIG.ARCHIVE_SHEET);
    const headers = [
      'Date',
      'Employee_ID',
      'Full_Name',
      'Staff_Type',
      'Email',
      'Leave_Paperwork_Submitted',
      'Alert_Status',
      'Email_Status'
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getTodaysEmailTargets_(archiveSheet, todayStr, tz, dirLookup) {
  const values = archiveSheet.getDataRange().getValues();
  const validEmails = [];
  const rowNumbers = [];
  const missingEmailNames = [];
  const items = [];

  for (let i = 1; i < values.length; i++) {
    const rowDate = formatCellDate_(values[i][0], tz);
    if (rowDate !== todayStr) continue;

    const empId = String(values[i][1] || '').trim();
    const fullName = String(values[i][2]).trim();
    const email = String(values[i][4]).trim();
    const leaveSubmitted = String(values[i][5]).trim().toLowerCase();
    const emailStatus = String(values[i][7]).trim().toLowerCase();

    // Verify employment type eligibility from Staff_Directory if available
    if (dirLookup && empId) {
      const dirInfo = dirLookup.directoryMap.get(empId);
      if (!dirInfo || !dirInfo.isActive) continue;
      if (!isTrackedForMissingSignIn_(dirInfo.employmentType, dirLookup.hasEmploymentTypeCol)) continue;
    }

    // Skip if already emailed/drafted
    if (emailStatus.startsWith('sent') || emailStatus.startsWith('draft')) continue;
    // Optionally skip staff who already submitted leave paperwork
    if (MISSING_LOG_CONFIG.SKIP_EMAIL_IF_LEAVE_SUBMITTED && leaveSubmitted === 'yes') continue;

    if (email && email.includes('@')) {
      validEmails.push(email);
      rowNumbers.push(i + 1);
      items.push({ rowNum: i + 1, name: fullName, email: email });
    } else {
      missingEmailNames.push(fullName);
    }
  }

  return { validEmails, rowNumbers, missingEmailNames, items };
}

function formatCellDate_(val, tz) {
  if (val && typeof val.getTime === 'function' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).trim();
}


