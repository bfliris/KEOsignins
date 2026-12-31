/**
 * KEONEPOKO ELEMENTARY - STAFF SIGN-IN
 * In the spreadsheet that has the office's Staff_Directory tab: Extensions > Apps Script.
 * Paste this in as Code.gs, add Index.html, save, reload the spreadsheet,
 * then choose Staff Sign-In > Set up / repair.
 *
 * The kiosk (Index.html) logs sign-ins and sign-outs all day and fills in the yellow Actual
 * columns on Staff_Directory. Those clear overnight; Sign-In Log keeps every day. At Daily
 * Report Time, anyone missing or gone early is added to Review and emailed to the office manager.
 *
 * Functions ending in _ cannot be called from the kiosk page. Every other function can, so
 * menu functions call SpreadsheetApp.getUi() first, which fails outside the spreadsheet.
 */

const TZ = 'Pacific/Honolulu';

// The office's own tab, read by position. Only sign-in, sign-out and hours (J:L) are ever written to.
const DIR = 'Staff_Directory';
const COL = { id: 1, name: 2, type: 3, staff: 4, days: 5, start: 6, end: 7, hours: 8, job: 9, timeIn: 10, timeOut: 11, actual: 12, email: 13, active: 14, notes: 15 };
// What row 1 must say in each column, A to O. Checked before the script reads or writes the tab,
// so a moved column stops the script instead of overwriting the office's data.
const DIR_HEADS = [/employee id/i, /name/i, /employment/i, /staff type/i, /days/i, /start/i, /end/i, /hours/i, /job/i,
  /actual sign/i, /actual sign/i, /actual hours/i, /e-?mail/i, /active/i, /notes/i];

const NAME = 'Full Name (Last, First)', TYPE = 'Employment Type', IN = 'Actual Sign-In', OUT = 'Actual Sign-Out', JOB = 'T-SEAS JOB#';
const TABS = {
  'Sign-In Log': ['Date', 'Employee ID', NAME, TYPE, 'Staff Type', 'Scheduled Start', 'Scheduled End', JOB, IN, OUT, 'Actual Hours', 'Initials', 'Notes'],
  'Review': ['Date', NAME, TYPE, 'Staff Type', 'Issue', 'Review', 'Paperwork', 'Notes', 'Emailed'],
  'Casual Schedule': ['Date', NAME, 'Scheduled Start', 'Scheduled End', JOB],
  'Days Off': ['Date', 'Notes'],
  'Settings': ['Setting', 'Value', 'What it does']
};

const REVIEW = { SCHEDULED: 'Scheduled absence', UNEXPECTED: 'Unexpected absence', HERE: 'Was here', NONE: 'No leave needed' };
const NO_IN = 'No sign-in', NO_OUT = 'No sign-out', EARLY = 'Left early', SELF_EARLY = 'Early Sign-Out'; // SELF_EARLY: reported at the kiosk
const ACTIONS = ['Sign In', 'Sign Out', 'Early Sign-Out'];

/* ------------------------------------------------------------------ setup */

/** Creates the tabs, settings and trigger. Safe to run again. */
function setup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dir = tab_(DIR);
  if (!dir) throw new Error('This spreadsheet needs the office\'s Staff_Directory tab first.');
  checkDir_();
  Object.keys(TABS).forEach(function (n) {
    if (tab_(n) && tab_(n).getRange(1, 1, 1, TABS[n].length).getDisplayValues()[0].join() !== TABS[n].join()) {
      throw new Error('The "' + n + '" tab is from an older version. Delete or rename it, then run setup again.');
    }
  });
  ss.setSpreadsheetTimeZone(TZ);
  dir.getRange(1, COL.timeIn, 1, 2).setValues([[IN, OUT]]); // the office's file has "Actual Sign-Out" twice
  dir.getRange(2, COL.timeIn, dir.getMaxRows() - 1, 2).setNumberFormat('h:mm am/pm');
  dir.getRange(2, COL.actual, dir.getMaxRows() - 1, 1).setNumberFormat('0.00');

  const isNew = !tab_('Review');
  Object.keys(TABS).forEach(function (name) {
    if (tab_(name)) return;
    const sh = ss.insertSheet(name, ss.getSheets().length), heads = TABS[name];
    sh.getRange(1, 1, 1, heads.length).setValues([heads]).setFontWeight('bold').setBackground('#4a0e0e').setFontColor('#f3e5cc').setWrap(true);
    sh.setFrozenRows(1);
    heads.forEach(function (h, c) {
      const col = column_(name, h);
      if (h === 'Date' || h === 'Emailed') col.setNumberFormat('ddd m/d/yyyy').setDataValidation(rule_().requireDate().setAllowInvalid(false).build());
      if (/Start|End|Sign-|ID|JOB|Value/.test(h)) col.setNumberFormat('@'); // text keeps leading zeros and typed times as they are
      if (/JOB|Actual|Review|Paperwork/.test(h)) col.setBackground('#fff2cc');
      const wide = { Issue: 180, Review: 170, Notes: 280, 'Staff Type': 160, Setting: 190, Value: 460, 'What it does': 420 };
      wide[NAME] = 190;
      sh.setColumnWidth(c + 1, wide[h] || 115);
    });
  });

  if (isNew) {
    [
      ['Office Manager Email', Session.getEffectiveUser().getEmail(), 'Gets the daily report'],
      ['Daily Report Time', '5:00 PM', 'Set this after the last shift ends'],
      ['Early Leave Minutes', '15', 'Signing out more than this many minutes before End Time is flagged'],
      ['Deduct Break After Hours', '5', 'Shifts this long or longer lose the unpaid break in the person\'s schedule (for example 7:00 to 3:30 scheduled as 8 hours = 30 minutes)'],
      ['Email Subject', 'Absence paperwork needed', 'Subject of the email to staff'],
      ['Email Message', 'Aloha,\n\nThe office does not have your leave form for your absence or early departure on {dates}. Please turn it in as soon as you can so your leave is recorded correctly.\n\nIf you already sent it, or you were at work and missed signing in, please reply and let me know.\n\nMahalo,\nFront Office',
        'Goes by BCC to everyone absent on the same date(s), so do not include names. {dates} becomes the date of the absence, for example Tue, Jan 5.']
    ].forEach(function (r) { tab_('Settings').appendRow(r); });

    column_('Review', 'Review').setDataValidation(list_(Object.keys(REVIEW).map(function (k) { return REVIEW[k]; })));
    column_('Review', 'Paperwork').setDataValidation(list_(['Needed', 'Received']));
    ['Review', 'Sign-In Log', 'Casual Schedule'].forEach(function (t) {
      column_(t, NAME).setDataValidation(rule_().requireValueInRange(dir.getRange(2, COL.name, dir.getMaxRows() - 1, 1), true).setAllowInvalid(false).build());
    });

    const red = '#fbd9d3', green = '#d5ecd9', blue = '#dfe3f4';
    tab_('Review').setConditionalFormatRules([
      color_('Review', 'Review', REVIEW.UNEXPECTED, red), color_('Review', 'Review', REVIEW.SCHEDULED, blue),
      color_('Review', 'Review', REVIEW.HERE, green), color_('Review', 'Review', REVIEW.NONE, green),
      color_('Review', 'Paperwork', 'Needed', red), color_('Review', 'Paperwork', 'Received', green)
    ]);
  }

  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('tick').timeBased().everyMinutes(10).create();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('boardDay')) props.setProperty('boardDay', today_());
}

/* ------------------------------------------------------------ office menu */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Staff Sign-In')
    .addItem('Email staff who owe paperwork', 'menuEmail')
    .addItem('Run today\'s report now', 'menuReport')
    .addSeparator()
    .addItem('Set up / repair', 'menuSetup')
    .addToUi();
}

function menuSetup() {
  const ui = SpreadsheetApp.getUi(); // also stops this from running on the kiosk page
  setup_();
  ui.alert('Setup is done.\n\nCheck the Settings tab, add school holidays to Days Off, then deploy the kiosk (Deploy > New deployment > Web app).');
}

function menuReport() {
  const ui = SpreadsheetApp.getUi(); // also stops this from running on the kiosk page
  const today = today_();
  const n = locked_(function () { return report_(today, false); });
  emailReport_(today);
  ui.alert(n + (n === 1 ? ' line' : ' lines') + ' added to Review, and today\'s report was emailed.\n\nThe usual report still runs later and adds anything new.');
}

/**
 * Opens Gmail drafts, from whoever clicked the menu, for everyone who owes paperwork.
 * Everyone in one draft is in BCC and gets the same text, so people are grouped by their
 * absence dates: one draft per date (or set of dates), with {dates} filled in.
 */
function menuEmail() {
  const ui = SpreadsheetApp.getUi(), s = settings_(), mail = {}, dates = {}, none = [];
  const people = employees_(true);
  Object.keys(people).forEach(function (n) { mail[n] = people[n].email; });
  const lines = read_('Review');
  const need = lines.filter(function (r) { return r['Paperwork'] === 'Needed'; });
  need.forEach(function (r) {
    const n = r[NAME], day = toDay_(r._v['Date']);
    if (!mail[n]) { if (none.indexOf(n) < 0) none.push(n); return; }
    dates[n] = dates[n] || [];
    if (day && dates[n].indexOf(day) < 0) dates[n].push(day);
  });
  const waiting = lines.filter(function (r) { return r['Issue'] && !r['Review']; }).length;
  const extra = (none.length ? '\n\nNo email on file: ' + none.join('; ') : '') + (waiting ? '\n\nLines not reviewed yet, so not included: ' + waiting : '');
  if (!Object.keys(dates).length) { ui.alert('Nobody to email. No one has Paperwork set to Needed.' + extra); return; }

  const groups = {}; // 'yyyy-MM-dd,yyyy-MM-dd' -> names
  Object.keys(dates).sort().forEach(function (n) {
    const key = dates[n].sort().join(',');
    (groups[key] = groups[key] || []).push(n);
  });
  let html = '';
  const size = 40; // very long links stop working, so big groups are split
  Object.keys(groups).sort().forEach(function (key) {
    const names = groups[key], when = words_(key ? key.split(',').map(nice_) : ['a recent date']);
    html += '<h3>' + esc_(when) + '</h3><p>' + esc_(names.join('; ')) + '</p>';
    for (let i = 0; i < names.length; i += size) {
      const url = 'https://mail.google.com/mail/?view=cm&fs=1&bcc=' + encodeURIComponent(names.slice(i, i + size).map(function (n) { return mail[n]; }).join(',')) +
        '&su=' + encodeURIComponent(s['Email Subject'] || '') + '&body=' + encodeURIComponent(message_(s['Email Message'] || '', when));
      html += '<p><a class="b" target="_blank" href="' + esc_(url) + '">Open draft in Gmail' + (names.length > size ? ' (' + (i / size + 1) + ')' : '') + '</a></p>';
    }
  });
  need.forEach(function (r) { if (mail[r[NAME]]) set_('Review', r._row, 'Emailed', date_(today_())); });
  const count = Object.keys(groups).length;
  ui.showModalDialog(HtmlService.createHtmlOutput(
    '<style>body{font:15px/1.5 Arial,sans-serif;color:#15292d}h3{margin:18px 0 0;color:#4a0e0e}.b{display:inline-block;background:#4a0e0e;color:#fff;padding:10px 18px;border-radius:6px;text-decoration:none}p{white-space:pre-line}</style>' +
    '<p>' + (count === 1 ? 'One draft.' : count + ' drafts, one for each absence date.') + ' Everyone is in BCC. Check each draft, then press Send.' + esc_(extra) + '</p>' + html)
    .setWidth(520).setHeight(Math.min(600, 220 + count * 110)),
    'Email staff who owe paperwork');
}

/** Puts the dates into the email text: at {dates}, or as its own line after the greeting. */
function message_(text, when) {
  if (text.indexOf('{dates}') > -1) return text.split('{dates}').join(when);
  const parts = text.split('\n\n');
  parts.splice(parts.length > 1 ? 1 : 0, 0, 'Date: ' + when);
  return parts.join('\n\n');
}

/** ['a', 'b', 'c'] to 'a, b and c'. */
function words_(items) {
  return items.length < 2 ? items.join('') : items.slice(0, -1).join(', ') + ' and ' + items[items.length - 1];
}

/* ----------------------------------------------------------- office edits */

/** Runs on every edit in the spreadsheet. A simple trigger: no services that need authorization. */
function onEdit(e) {
  const range = e.range, name = range.getSheet().getName();
  const c1 = range.getColumn(), c2 = c1 + range.getNumColumns() - 1, r1 = Math.max(2, range.getRow()), r2 = range.getRow() + range.getNumRows() - 1;
  const hit = function (c) { return c >= c1 && c <= c2; };

  if (name === DIR) {
    if (hit(COL.job) || hit(COL.timeIn) || hit(COL.timeOut) || hit(COL.actual)) {
      const people = employees_();
      Object.keys(people).forEach(function (n) { if (people[n].row >= r1 && people[n].row <= r2) fromDirectory_(people[n], hit); });
      recheck_();
    }
    return;
  }
  if (name !== 'Review' && name !== 'Sign-In Log') return;
  const touched = function (h) { return hit(TABS[name].indexOf(h) + 1); };
  const rows = read_(name).filter(function (r) { return r._row >= r1 && r._row <= r2; });

  if (name === 'Review') {
    if (touched('Review')) rows.forEach(function (r) {
      if (r['Review'] === REVIEW.UNEXPECTED) { if (!r['Paperwork']) set_(name, r._row, 'Paperwork', 'Needed'); }
      else if (r['Paperwork'] === 'Needed') set_(name, r._row, 'Paperwork', '');
    });
  } else if (touched(IN) || touched(OUT) || touched('Actual Hours')) {
    if (touched(IN) || touched(OUT)) rows.forEach(fixLogRow_);
    const people = employees_();
    rows.forEach(function (r) { if (people[r[NAME]] && toDay_(r._v['Date']) === today_()) mirror_(people[r[NAME]]); });
    recheck_();
  }
}

/** The office typed in the yellow columns of Staff_Directory: carry it to today's line in the log. */
function fromDirectory_(p, hit) {
  let rows = todayRows_(p.name);
  if (!rows.length) {
    if (!p.typedIn && !p.typedOut) return;
    addLog_(p, '', '');
    rows = todayRows_(p.name);
  }
  const first = rows[0], last = rows[rows.length - 1];
  if (hit(COL.job)) set_('Sign-In Log', last._row, JOB, p.job);
  if (hit(COL.timeIn)) set_('Sign-In Log', first._row, IN, p.typedIn);
  if (hit(COL.timeOut)) set_('Sign-In Log', last._row, OUT, p.typedOut);
  if (hit(COL.timeIn) || hit(COL.timeOut)) {
    todayRows_(p.name).forEach(fixLogRow_);
    const now = todayRows_(p.name);
    if (now.length === 1 && !now[0][IN] && !now[0][OUT]) tab_('Sign-In Log').deleteRow(now[0]._row); // both were cleared
  } else if (hit(COL.actual) && rows.length === 1) set_('Sign-In Log', last._row, 'Actual Hours', p.typedHours);
  mirror_(p);
}

/** Tidies typed times, refigures hours, and marks the cell pink with a reason if something is off. */
function fixLogRow_(r) {
  const p = employees_(true)[r[NAME]], a = minutes_(r[IN]), b = minutes_(r[OUT]);
  const cell = tab_('Sign-In Log').getRange(r._row, TABS['Sign-In Log'].indexOf('Actual Hours') + 1);
  let bad = '';
  if ((r[IN] && a === null) || (r[OUT] && b === null)) bad = 'Type times like 2:30 PM.';
  else if (b !== null && (a === null || b < a)) bad = 'Sign-out is before sign-in, or sign-in is missing. Check AM and PM.';
  if (a !== null) set_('Sign-In Log', r._row, IN, text_(a));
  if (b !== null) set_('Sign-In Log', r._row, OUT, text_(b));
  if (p && !r[TYPE]) { set_('Sign-In Log', r._row, TYPE, p.type); set_('Sign-In Log', r._row, 'Staff Type', p.staff); set_('Sign-In Log', r._row, 'Employee ID', p.id); }
  cell.setValue(bad || b === null || !p || p.type === 'Certificated' ? '' : hours_(p, r, a, b)).setNote(bad).setBackground(bad ? '#fbd9d3' : '#fff2cc');
}

/* ------------------------------------------------- today on Staff_Directory */

/** Shows a person's day in the yellow columns: first sign-in, last sign-out, total hours. */
function mirror_(p) {
  const rows = todayRows_(p.name), last = rows[rows.length - 1];
  const total = rows.reduce(function (n, r) { return n + Number(r['Actual Hours'] || 0); }, 0);
  const cells = tab_(DIR).getRange(p.row, COL.timeIn, 1, 3);
  cells.setValues([[rows.length ? rows[0][IN] : '', last ? last[OUT] : '', total ? Math.round(total * 100) / 100 : '']]);
  const bad = last ? tab_('Sign-In Log').getRange(last._row, TABS['Sign-In Log'].indexOf('Actual Hours') + 1).getNote() : '';
  tab_(DIR).getRange(p.row, COL.actual).setNote(bad).setBackground(bad ? '#fbd9d3' : '#fff2cc');
}

/** Clears yesterday from the yellow columns. Everything in them is already in the log. */
function newDay_() {
  const props = PropertiesService.getScriptProperties(), today = today_(), dir = tab_(DIR);
  if (props.getProperty('boardDay') === today) return;
  checkDir_();
  dir.getRange(2, COL.timeIn, dir.getMaxRows() - 1, 3).clearContent().clearNote().setBackground('#fff2cc');
  props.setProperty('boardDay', today);
}

/** Today's log rows for one person. Only the most recent rows are read, so this stays fast all year. */
function todayRows_(name) {
  const today = today_();
  return read_('Sign-In Log', 1000).filter(function (r) { return r[NAME] === name && toDay_(r._v['Date']) === today; });
}

function addLog_(p, time, initials) {
  const shift = read_('Casual Schedule').filter(function (r) { return r[NAME] === p.name && toDay_(r._v['Date']) === today_(); })[0] || {};
  const o = { 'Date': date_(today_()), 'Employee ID': p.id, 'Staff Type': p.staff, 'Scheduled Start': shift['Scheduled Start'] || p.start, 'Scheduled End': shift['Scheduled End'] || p.end, 'Initials': initials };
  o[NAME] = p.name; o[TYPE] = p.type; o[JOB] = shift[JOB] || p.job; o[IN] = time;
  append_('Sign-In Log', o);
}

/* ---------------------------------------------------------- daily report */

/** Runs every 10 minutes and does nothing until Daily Report Time. Catches up if Google skipped a day. */
function tick() {
  locked_(newDay_);
  const props = PropertiesService.getScriptProperties(), today = today_();
  const last = props.getProperty('lastReport') || addDays_(today, -1);
  if (last >= today) return;
  const at = minutes_(settings_()['Daily Report Time']), due = at !== null && now_() >= at;
  let day = addDays_(last, 1);
  if (day < addDays_(today, -7)) day = addDays_(today, -7);
  for (; day < today || (day === today && due); day = addDays_(day, 1)) {
    const mine = locked_(function () {
      if ((props.getProperty('lastReport') || '') >= day) return false;
      report_(day, true);
      props.setProperty('lastReport', day);
      return true;
    });
    if (mine) emailReport_(day);
  }
}

/** Adds a day's problems to Review and returns how many. over = the work day has ended. */
function report_(day, over) {
  recheck_();
  const lines = read_('Review').filter(function (r) { return toDay_(r._v['Date']) === day; });
  const info = day_(day), people = employees_();
  let added = 0;
  Object.keys(people).sort().forEach(function (name) {
    const issue = issue_(people[name], info, over);
    if (!issue) return;
    const mine = lines.filter(function (r) { return r[NAME] === name; });
    if (mine.some(function (r) { return kind_(r['Issue']) === kind_(issue); })) return;
    const ahead = mine.filter(function (r) { return !r['Issue']; })[0]; // typed in ahead of time by the office
    if (ahead) { set_('Review', ahead._row, 'Issue', issue); set_('Review', ahead._row, TYPE, people[name].type); set_('Review', ahead._row, 'Staff Type', people[name].staff); return; }
    const o = { 'Date': date_(day), 'Staff Type': people[name].staff, 'Issue': issue };
    o[NAME] = name; o[TYPE] = people[name].type;
    append_('Review', o);
    added++;
  });
  return added;
}

/** Updates lines nobody has reviewed yet when the log has changed since, such as a late sign-out. */
function recheck_() {
  const people = employees_(), days = {}, today = today_();
  read_('Review').forEach(function (r) {
    const day = toDay_(r._v['Date']), p = people[r[NAME]];
    if (!r['Issue'] || r['Review'] || !day || !p) return;
    if (r['Issue'].indexOf(SELF_EARLY) === 0) return; // reported at the kiosk: stays until the office reviews it
    const issue = issue_(p, days[day] = days[day] || day_(day), day < today || r['Issue'] !== NO_IN);
    if (!issue) set_('Review', r._row, 'Review', REVIEW.HERE);
    else if (issue !== r['Issue']) set_('Review', r._row, 'Issue', issue);
  });
}

/** 'Left early (2:00 PM)' and 'Early Sign-Out (2:00 PM)' are the same kind of issue. */
function kind_(issue) {
  const k = String(issue).split(' (')[0];
  return k === SELF_EARLY ? EARLY : k;
}

/** Adds an Early Sign-Out from the kiosk to Review right away, with the reason in Notes. */
function earlyLine_(p, time, reason) {
  const today = today_(), issue = SELF_EARLY + ' (' + time + ')', note = 'Reason: ' + reason;
  const mine = read_('Review').filter(function (r) { return r[NAME] === p.name && toDay_(r._v['Date']) === today; });
  const ahead = mine.filter(function (r) { return !r['Issue']; })[0]; // a planned early leave the office typed in ahead of time
  if (ahead) {
    set_('Review', ahead._row, 'Issue', issue); set_('Review', ahead._row, TYPE, p.type); set_('Review', ahead._row, 'Staff Type', p.staff);
    set_('Review', ahead._row, 'Notes', ahead['Notes'] ? ahead['Notes'] + '; ' + note : note);
    return;
  }
  const o = { 'Date': date_(today), 'Staff Type': p.staff, 'Issue': issue, 'Notes': note };
  o[NAME] = p.name; o[TYPE] = p.type;
  append_('Review', o);
}

/** Everything needed to judge one day. */
function day_(day) {
  const info = { weekday: new Date(day + 'T12:00:00Z').getUTCDay(), today: day === today_(), log: {}, shifts: {} };
  const on = function (r) { return toDay_(r._v['Date']) === day; };
  info.off = read_('Days Off').some(on);
  read_('Casual Schedule').filter(on).forEach(function (r) { info.shifts[r[NAME]] = r; });
  read_('Sign-In Log').filter(on).forEach(function (r) { info.log[r[NAME]] = r; }); // last line of the day wins
  return info;
}

function issue_(p, info, over) {
  const row = info.log[p.name], shift = info.shifts[p.name];
  if (!row) {
    const due = !!shift || (!info.off && p.days.indexOf(info.weekday) > -1);
    const start = minutes_((shift && shift['Scheduled Start']) || p.start) || 0;
    return due && (over || !info.today || now_() >= start) ? NO_IN : '';
  }
  if (!over) return '';
  const out = minutes_(row[OUT]);
  if (out === null) return p.type === 'Certificated' ? '' : NO_OUT;
  return early_(p, row, out) ? EARLY + ' (' + text_(out) + ')' : '';
}

/**
 * Whether a sign-out is early. sched is that day's log row or Casual Schedule line (either has
 * Scheduled End). Certificated staff only sign out when leaving early, so with no End any sign-out counts.
 */
function early_(p, sched, out) {
  const stop = minutes_((sched && sched['Scheduled End']) || p.end);
  return stop === null ? p.type === 'Certificated' : out < stop - Number(settings_()['Early Leave Minutes'] || 0);
}

/** Emails the office manager the same lines that are in Review for that day. */
function emailReport_(day) {
  const to = settings_()['Office Manager Email'], heads = [NAME, 'Staff Type', 'Issue', 'Review', 'Notes'];
  const rows = read_('Review').filter(function (r) { return toDay_(r._v['Date']) === day; });
  const info = day_(day);
  if (!to || (!rows.length && (info.off || info.weekday % 6 === 0))) return;
  const row = function (tag, cells) {
    return '<tr>' + cells.map(function (v) { return '<' + tag + ' style="border:1px solid #cfdadc;padding:6px 10px;text-align:left">' + esc_(v) + '</' + tag + '>'; }).join('') + '</tr>';
  };
  const open = rows.filter(function (r) { return !r['Review']; }).length;
  MailApp.sendEmail({
    to: to,
    subject: 'Sign-in report, ' + nice_(day) + ': ' + (open ? open + ' to review' : 'nothing to review'),
    htmlBody: (rows.length
      ? '<table style="border-collapse:collapse">' + row('th', heads) + rows.map(function (r) { return row('td', heads.map(function (h) { return r[h]; })); }).join('') + '</table>'
      : '<p>Everyone is accounted for.</p>') + '<p><a href="' + SpreadsheetApp.getActiveSpreadsheet().getUrl() + '">Open the spreadsheet</a></p>'
  });
}

/* ------------------------------------------------------------------ kiosk */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Keonepoko Elementary - Staff Sign-In Portal')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Kiosk: shows the name for an 8-digit Employee ID, so staff can confirm it is them. */
function lookupEmployee(empId) {
  try {
    const p = byId_(empId);
    return p ? { found: true, name: greet_(p.name) } : { found: false, message: 'Employee ID not found. Please see the office.' };
  } catch (err) {
    return { found: false, message: 'Lookup error: ' + err.message };
  }
}

/**
 * Kiosk: records Sign In, Sign Out or Early Sign-Out.
 * payload = { employeeId, initials, action, reason }. Returns { success, message, needReason }.
 */
function recordAttendance(payload) {
  const fail = function (message, extra) { const o = { success: false, message: message }; if (extra) o.needReason = true; return o; };
  try {
    payload = payload || {};
    const p = byId_(payload.employeeId);
    const initials = String(payload.initials || '').trim().toUpperCase().slice(0, 5);
    const action = ACTIONS.indexOf(payload.action) > -1 ? payload.action : '';
    const reason = String(payload.reason || '').trim().slice(0, 200);
    if (!p) return fail('Employee ID not found. Please see the office.');
    if (!initials) return fail('Please enter your initials.');
    if (!action) return fail('Please choose Sign In, Sign Out or Early Sign-Out.');
    if (action === 'Early Sign-Out' && !reason) return fail('Please provide a reason for signing out early.');

    return locked_(function () {
      newDay_();
      const row = todayRows_(p.name).pop(), inNow = !!row && !row[OUT];
      const now = now_(), time = text_(now), who = greet_(p.name);

      if (action === 'Sign In') {
        if (inNow) return fail(who + ', you are already signed in (since ' + row[IN] + '). To leave, use Sign Out or Early Sign-Out.');
        addLog_(p, time, initials);
        mirror_(p);
        return { success: true, message: 'Sign In recorded for ' + who + ' at ' + time + '.' };
      }

      if (!inNow) {
        return fail(row ? who + ', you already signed out at ' + row[OUT] + '.' : who + ', you have not signed in today. Please use Sign In first, or see the office.');
      }
      const early = early_(p, row, now);
      if (action === 'Sign Out' && early) {
        return fail('This is before your scheduled end time. Please use Early Sign-Out and choose a reason.', true);
      }
      set_('Sign-In Log', row._row, OUT, time);
      if (p.type !== 'Certificated') set_('Sign-In Log', row._row, 'Actual Hours', hours_(p, row, minutes_(row[IN]), now));
      set_('Sign-In Log', row._row, 'Initials', row['Initials'] ? row['Initials'] + ' / ' + initials : initials);
      if (action === 'Early Sign-Out') {
        set_('Sign-In Log', row._row, 'Notes', (row['Notes'] ? row['Notes'] + '; ' : '') + 'Early: ' + reason);
        earlyLine_(p, time, reason);
      }
      mirror_(p);
      return {
        success: true,
        message: action + ' recorded for ' + who + ' at ' + time + '.' + (early ? ' Please turn in a leave form at the office.' : '')
      };
    });
  } catch (err) {
    return fail(err.message);
  }
}

/** Finds an active person by Employee ID, ignoring formatting and leading zeros. */
function byId_(empId) {
  const key = String(empId || '').replace(/\D/g, '').replace(/^0+/, '');
  if (!key) return null;
  const people = employees_();
  const name = Object.keys(people).filter(function (n) { return people[n].id.replace(/^0+/, '') === key; })[0];
  return name ? people[name] : null;
}

/** 'Santos, Maria' to 'Maria Santos'. Names already written 'First Last' are left alone. */
function greet_(name) {
  const m = /^([^,]+),\s*(.+)$/.exec(name);
  return m ? m[2] + ' ' + m[1] : name;
}

/* ---------------------------------------------------------------- helpers */

function tab_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function column_(name, head) { const sh = tab_(name); return sh.getRange(2, TABS[name].indexOf(head) + 1, sh.getMaxRows() - 1, 1); }
function rule_() { return SpreadsheetApp.newDataValidation(); }
function list_(values) { return rule_().requireValueInList(values, true).setAllowInvalid(false).build(); }
function color_(name, head, value, color) {
  return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(value).setBackground(color).setRanges([column_(name, head)]).build();
}

/** Rows keyed by header, as displayed. ._v holds raw values, ._row the row number. tail = only the last N rows. */
function read_(name, tail) {
  const sh = tab_(name), last = sh.getLastRow(), heads = TABS[name];
  if (last < 2) return [];
  const first = tail ? Math.max(2, last - tail + 1) : 2;
  const range = sh.getRange(first, 1, last - first + 1, heads.length), shown = range.getDisplayValues(), raw = range.getValues();
  return shown.map(function (r, i) {
    const o = { _row: first + i, _v: {} };
    heads.forEach(function (h, c) { o[h] = r[c].trim(); o._v[h] = raw[i][c]; });
    return o;
  });
}

function append_(name, o) { tab_(name).appendRow(TABS[name].map(function (h) { return h in o ? o[h] : ''; })); }
function set_(name, row, head, value) { tab_(name).getRange(row, TABS[name].indexOf(head) + 1).setValue(value); }

/** Everyone on Staff_Directory with a name, unless Active is No. all = include them anyway. */
function employees_(all) {
  checkDir_();
  const sh = tab_(DIR), last = sh.getLastRow(), o = {};
  if (last < 2) return o;
  sh.getRange(2, 1, last - 1, COL.notes).getDisplayValues().forEach(function (r, i) {
    const v = function (c) { return r[c - 1].trim(); };
    if (!v(COL.name) || (!all && /^no$/i.test(v(COL.active)))) return;
    o[v(COL.name)] = {
      row: i + 2, id: v(COL.id).replace(/\D/g, ''), name: v(COL.name), email: v(COL.email), type: v(COL.type), staff: v(COL.staff), days: days_(v(COL.days)),
      start: v(COL.start), end: v(COL.end), hours: Number(v(COL.hours)) || 0, job: v(COL.job), typedIn: v(COL.timeIn), typedOut: v(COL.timeOut), typedHours: v(COL.actual)
    };
  });
  return o;
}

/** Stops with a plain message if Staff_Directory's columns are not where this script expects them. */
function checkDir_() {
  const sh = tab_(DIR);
  if (!sh) throw new Error('This spreadsheet needs the office\'s Staff_Directory tab.');
  const heads = sh.getRange(1, 1, 1, DIR_HEADS.length).getDisplayValues()[0];
  const wrong = DIR_HEADS.map(function (re, i) { return re.test(heads[i]) ? '' : String.fromCharCode(65 + i) + ' is "' + heads[i] + '"'; }).filter(String);
  if (wrong.length) {
    throw new Error('Staff_Directory\'s columns have moved, so nothing was changed. Expected A to O: Employee ID, Full Name, Employment Type, Staff Type, ' +
      'Scheduled Days, Scheduled Start, Scheduled End, Scheduled Hours, T-SEAS JOB#, Actual Sign-In, Actual Sign-Out, Actual Hours, Email, Active, Notes. Found: ' + wrong.join('; ') + '.');
  }
}

/** 'Mon - Fri' or 'Mon, Wed, Fri' to weekday numbers. */
function days_(text) {
  const names = ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'], out = [];
  const find = /(sun|mon|tue|wed|thu|fri|sat)[a-z]*\.?(?:\s*(?:-|\u2013|to)\s*(sun|mon|tue|wed|thu|fri|sat))?/g;
  let m;
  while ((m = find.exec(text.toLowerCase()))) {
    for (let d = names.indexOf(m[1]), end = names.indexOf(m[2] || m[1]); ; d = (d + 1) % 7) { out.push(d); if (d === end) break; }
  }
  return out;
}

function settings_() {
  const o = {};
  read_('Settings').forEach(function (r) { o[r['Setting']] = r['Value']; });
  return o;
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('The system is busy. Please try again.');
  try { const out = fn(); SpreadsheetApp.flush(); return out; } finally { lock.releaseLock(); }
}

function esc_(s) { return String(s).replace(/[&<>"]/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); }

/**
 * Hours worked, less the unpaid break built into the person's schedule.
 * sched is the log row, whose Scheduled Start and End come from Casual Schedule or the directory.
 */
function hours_(p, sched, a, b) {
  const start = minutes_(sched['Scheduled Start'] || p.start), end = minutes_(sched['Scheduled End'] || p.end);
  const after = Number(settings_()['Deduct Break After Hours'] || 0) * 60;
  const pause = start !== null && end !== null && p.hours ? Math.max(0, Math.round(end - start - p.hours * 60)) : 0;
  const worked = b - a;
  return Math.round((after && worked >= after ? worked - pause : worked) / 60 * 100) / 100;
}
function now_() { return minutes_(Utilities.formatDate(new Date(), TZ, 'HH:mm')); }
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function date_(day) { return Utilities.parseDate(day, TZ, 'yyyy-MM-dd'); }
function nice_(day) { return Utilities.formatDate(date_(day), TZ, 'EEE, MMM d'); }
function addDays_(day, n) { return new Date(new Date(day + 'T12:00:00Z').getTime() + n * 86400000).toISOString().slice(0, 10); }
function toDay_(v) { return Object.prototype.toString.call(v) === '[object Date]' ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : ''; }

/** '7:30 AM' or '14:30' to minutes after midnight, or null. */
function minutes_(t) {
  const m = /^(\d{1,2}):(\d{2})(?::\d{2})?\s*([AP]M?)?$/i.exec(String(t || '').trim());
  if (!m) return null;
  const h = m[3] ? Number(m[1]) % 12 + (/p/i.test(m[3]) ? 12 : 0) : Number(m[1]);
  return h < 24 && Number(m[2]) < 60 ? h * 60 + Number(m[2]) : null;
}
/** Minutes after midnight to '7:30 AM'. */
function text_(n) { return (Math.floor(n / 60) % 12 || 12) + ':' + ('0' + n % 60).slice(-2) + (n < 720 ? ' AM' : ' PM'); }
