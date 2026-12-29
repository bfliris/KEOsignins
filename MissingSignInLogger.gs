/**
 * Configuration for Daily Missing Sign-In Logger & Emailer
 */
const MISSING_LOG_CONFIG = {
  DASHBOARD_SHEET: 'Daily_Dashboard',
  DIRECTORY_SHEET: 'Staff_Directory',
  ARCHIVE_SHEET: 'Missing_Sign_In_Log',
  TRIGGER_HOUR_HST: 9, // 9 = 9:00–10:00 AM window (change to 8, 15, etc. as needed)
  SKIP_EMAIL_IF_LEAVE_SUBMITTED: true, // Don't email staff who already turned in a leave form
  // Add non-workdays / state holidays in 'yyyy-MM-dd' format so breaks aren't logged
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
    .addItem('Setup Daily Workday Trigger', 'setupWorkdayTrigger')
    .addToUi();
}

/**
 * Trigger handler for automated daily runs (skips weekends and listed holidays).
 */
function logDailyMissingSignIns() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Pacific/Honolulu';
  const now = new Date();
  const dayOfWeek = Number(Utilities.formatDate(now, tz, 'u')); // 1 = Mon ... 7 = Sun
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');

  // Skip Saturday (6), Sunday (7), and configured holidays
  if (dayOfWeek === 6 || dayOfWeek === 7) return;
  if (MISSING_LOG_CONFIG.HOLIDAYS.includes(todayStr)) return;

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
    `Logged ${addedCount} new missing sign-in record(s) for ${todayStr} in "${MISSING_LOG_CONFIG.ARCHIVE_SHEET}".`
  );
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

  // Build lookup map from Staff_Directory: Employee_ID -> { email, active, staffType }
  const dirValues = dirSheet.getDataRange().getValues();
  const directoryMap = new Map();
  for (let i = 1; i < dirValues.length; i++) {
    const empId = String(dirValues[i][0]).trim();
    if (!empId) continue;
    const email = String(dirValues[i][4] || '').trim();
    const activeVal = String(dirValues[i][5] || '').trim().toLowerCase();
    const staffType = String(dirValues[i][2] || '').trim();

    // Keep entry with an email if duplicate IDs exist in Staff_Directory
    if (!directoryMap.has(empId) || (!directoryMap.get(empId).email && email)) {
      directoryMap.set(empId, {
        email: email,
        isActive: activeVal !== 'no', // Treats "Yes" or blank as active; "No" as inactive
        staffType: staffType
      });
    }
  }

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

    const dirInfo = directoryMap.get(empId) || { email: '', isActive: true, staffType: '' };
    if (!dirInfo.isActive) continue;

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
  const targets = getTodaysEmailTargets_(archiveSheet, todayStr, tz);

  if (targets.validEmails.length === 0) {
    ui.alert(
      `No un-emailed staff with valid email addresses found for ${todayStr}.` +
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
  const targets = getTodaysEmailTargets_(archiveSheet, todayStr, tz);

  if (targets.items.length === 0) {
    ui.alert(`No un-emailed staff with valid email addresses found for ${todayStr}.`);
    return;
  }

  const confirm = ui.alert(
    'Confirm Individual Emails',
    `Send individual reminder emails to ${targets.items.length} staff member(s) for ${todayStr}?`,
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
 * Installs (or refreshes) the daily time-driven trigger. Run once to activate.
 */
function setupWorkdayTrigger() {
  const handlerName = 'logDailyMissingSignIns';
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  ScriptApp.newTrigger(handlerName)
    .timeBased()
    .everyDays(1)
    .atHour(MISSING_LOG_CONFIG.TRIGGER_HOUR_HST)
    .inTimezone('Pacific/Honolulu')
    .create();

  SpreadsheetApp.getUi().alert(
    `Daily workday trigger set! Missing sign-ins will be logged Monday–Friday between ${MISSING_LOG_CONFIG.TRIGGER_HOUR_HST}:00 and ${MISSING_LOG_CONFIG.TRIGGER_HOUR_HST + 1}:00 HST.`
  );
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

function getTodaysEmailTargets_(archiveSheet, todayStr, tz) {
  const values = archiveSheet.getDataRange().getValues();
  const validEmails = [];
  const rowNumbers = [];
  const missingEmailNames = [];
  const items = [];

  for (let i = 1; i < values.length; i++) {
    const rowDate = formatCellDate_(values[i][0], tz);
    if (rowDate !== todayStr) continue;

    const fullName = String(values[i][2]).trim();
    const email = String(values[i][4]).trim();
    const leaveSubmitted = String(values[i][5]).trim().toLowerCase();
    const emailStatus = String(values[i][7]).trim().toLowerCase();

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
  if (val instanceof Date) {
    return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  }
  return String(val).trim();
}
