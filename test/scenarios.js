/**
 * Runs the merged Code.gs against the test scenarios in a simulated spreadsheet.
 * Usage: node test/scenarios.js   (sample people only: never put real staff data here)
 */
const assert = require('assert');
const { load, at } = require('./sim');

// The office's real column order (from its header row), after the job number and Actual columns were removed.
const HEAD = ['Employee ID', 'Full Name (Last, First)', 'Employment Type', 'Staff Type', 'Scheduled Days', 'Scheduled Start', 'Scheduled End',
  'Scheduled Hours', 'Email', 'Active', 'Notes'];
const mail = (name) => (name ? name.split(',')[0].toLowerCase() + '@example.org' : '');
const row = (id, name, type, staff, days, start, end, hours, extra) =>
  [id, name, type, staff, days, start, end, hours, mail(name), (extra && extra.active) || '', ''];
const PEOPLE = [
  HEAD,
  row('10010001', 'Santos, Maria', 'Certificated', 'Teacher', 'Mon - Fri', '7:45 AM', '2:45 PM', '7'),
  row('10020002', 'Chen, David', 'Classified', 'Educational Assistant', 'Mon - Fri', '8:00 AM', '4:30 PM', '8'),
  row(30003, 'Kahale, Lani', 'Classified', 'Custodian', 'Mon - Fri', '6:00 AM', '2:20 PM', '8'), // ID stored as a number: leading zeros lost
  row('10040004', 'Ito, Ken', 'Casual', 'Cafeteria', '', '', '', ''),
  row('10050005', 'Akana, Pua', 'Classified', 'Clerk', 'Mon - Fri', '7:00 AM', '3:30 PM', '8'),
  row('10060006', 'Day, Sam', 'Classified', 'Educational Assistant', 'Mon, Wed, Fri', '8:00 AM', '12:00 PM', '4'),
  row('10070007', 'Gone, Old', 'Classified', 'Clerk', 'Mon - Fri', '8:00 AM', '4:00 PM', '7.5', { active: 'No' }),
  row('', '', 'Casual', '', '', '', '', ''), // unnamed casual row: skipped
  row('10080008', 'Lee, Bo', 'Classified', 'Custodian', 'Mon - Fri', '', '', '8')
];

let passed = 0;
const results = [];
function test(name, fn) {
  try { fn(); passed++; results.push('PASS  ' + name); } catch (e) { results.push('FAIL  ' + name + '\n      ' + e.message); }
}

function fresh() {
  const t = load(PEOPLE);
  at('2027-01-04', '6:00 AM'); // Monday
  t.gs.menuSetup();
  t.env.alerts.length = 0;
  t.env.mail.length = 0;
  return t;
}
const tab = (t, n) => t.ss.getSheetByName(n);
const rowsOf = (t, n) => { const sh = tab(t, n), last = sh.getLastRow(); return last < 2 ? [] : sh.getRange(2, 1, last - 1, sh.getLastColumn()).getDisplayValues(); };
const H = { log: ['Date', 'Employee ID', 'Name', 'Type', 'Staff', 'SchedStart', 'SchedEnd', 'Job', 'In', 'Out', 'Hours', 'Initials', 'Notes'],
  rev: ['Date', 'Name', 'Type', 'Staff', 'Issue', 'Review', 'Paperwork', 'Notes', 'Emailed'] };
const obj = (heads, r) => Object.fromEntries(heads.map((h, i) => [h, r[i]]));
const log = (t, who) => rowsOf(t, 'Sign-In Log').map((r) => obj(H.log, r)).filter((r) => !who || r.Name === who);
const review = (t, who) => rowsOf(t, 'Review').map((r) => obj(H.rev, r)).filter((r) => !who || r.Name === who);
const todayRow = (t, who) => { const r = rowsOf(t, 'Today').find((x) => x[1] === who); return r && { date: r[0], job: r[6], in: r[7], out: r[8], hours: r[9] }; };
const logLine = (t, who, day) => log(t).findIndex((r) => r.Name === who && r.Date.includes(day)) + 2;
const snapshot = (t) => { const sh = tab(t, 'Staff_Directory'); return JSON.stringify([sh.rows, sh.notes, sh.fmt]); };
const punch = (t, id, action, reason) => t.gs.recordAttendance({ employeeId: id, initials: 'XX', action, reason: reason || '' });
const edit = (t, sheet, r, c, v) => { const rg = tab(t, sheet).getRange(r, c); rg.setValue(v); t.gs.onEdit({ range: rg }); };

/* ------------------------------------------------------------- scenarios */

test('8:00 AM to 4:30 PM, scheduled the same as 8 hours = 8.00 hours', () => {
  const t = fresh();
  at('2027-01-04', '8:00 AM'); assert.ok(punch(t, '10020002', 'Sign In').success);
  at('2027-01-04', '4:30 PM'); const r = punch(t, '10020002', 'Sign Out');
  assert.ok(r.success, r.message);
  assert.strictEqual(log(t, 'Chen, David')[0].Hours, '8');
  assert.strictEqual(todayRow(t, 'Chen, David').hours, '8');
});

test('6:00 AM to 2:20 PM, scheduled the same as 8 hours = 8.00 hours (20-minute break)', () => {
  const t = fresh();
  at('2027-01-04', '6:00 AM'); assert.ok(punch(t, '00030003', 'Sign In').success, 'ID with leading zeros matches a number in the directory');
  at('2027-01-04', '2:20 PM'); assert.ok(punch(t, '00030003', 'Sign Out').success);
  assert.strictEqual(log(t, 'Kahale, Lani')[0].Hours, '8');
});

test('Casual with no schedule: 8-10 AM and 11 AM-12:30 PM = 2 log rows, 3.5 hours on Today', () => {
  const t = fresh();
  at('2027-01-04', '8:00 AM'); punch(t, '10040004', 'Sign In');
  at('2027-01-04', '10:00 AM'); assert.ok(punch(t, '10040004', 'Sign Out').success);
  at('2027-01-04', '11:00 AM'); assert.ok(punch(t, '10040004', 'Sign In').success);
  at('2027-01-04', '12:30 PM'); assert.ok(punch(t, '10040004', 'Sign Out').success);
  assert.strictEqual(log(t, 'Ito, Ken').length, 2);
  assert.deepStrictEqual(todayRow(t, 'Ito, Ken'), { date: 'Mon 1/4/2027', job: '', in: '8:00 AM', out: '12:30 PM', hours: '3.5' });
});

test('Teacher leaves at 11:40 AM: Sign Out asks for Early Sign-Out; Early Sign-Out reminds about the leave form; Review says Left early (11:40 AM)', () => {
  const t = fresh();
  at('2027-01-04', '7:40 AM'); punch(t, '10010001', 'Sign In');
  at('2027-01-04', '11:40 AM');
  const a = punch(t, '10010001', 'Sign Out');
  assert.ok(!a.success && a.needReason, 'plain Sign Out is turned away');
  const b = punch(t, '10010001', 'Early Sign-Out', 'Medical / Dental Appointment');
  assert.ok(b.success && /leave form/.test(b.message), b.message);
  assert.strictEqual(log(t, 'Santos, Maria')[0].Notes, 'Early: Medical / Dental Appointment');
  assert.strictEqual(log(t, 'Santos, Maria')[0].Hours, '', 'teachers are not hourly');
  const line = review(t, 'Santos, Maria');
  assert.strictEqual(line.length, 1, 'on Review right away');
  assert.strictEqual(line[0].Issue, 'Early Sign-Out (11:40 AM)');
  assert.strictEqual(line[0].Notes, 'Reason: Medical / Dental Appointment');
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  assert.deepStrictEqual(review(t, 'Santos, Maria'), line, 'the report adds no second line');
});

test('Every Early Sign-Out goes to Review and stays there until reviewed: no end time, after the end time, or after coming back', () => {
  const t = fresh();
  at('2027-01-04', '6:00 AM'); punch(t, '10080008', 'Sign In'); punch(t, '10050005', 'Sign In'); punch(t, '00030003', 'Sign In');
  at('2027-01-04', '10:00 AM');
  assert.ok(punch(t, '10080008', 'Early Sign-Out', 'Personal Illness').success); // Lee has no scheduled end
  assert.ok(punch(t, '10050005', 'Early Sign-Out', 'Family Emergency').success); // Akana leaves, then comes back
  at('2027-01-04', '12:00 PM'); punch(t, '10050005', 'Sign In');
  at('2027-01-04', '2:30 PM'); assert.ok(punch(t, '00030003', 'Early Sign-Out', 'Other: overtime done').success); // after Kahale's 2:20 PM end
  at('2027-01-04', '3:30 PM'); assert.ok(punch(t, '10050005', 'Sign Out').success);
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  at('2027-01-05', '9:00 AM'); t.gs.tick();
  assert.deepStrictEqual(review(t, 'Lee, Bo').map((r) => [r.Issue, r.Review, r.Notes]), [['Early Sign-Out (10:00 AM)', '', 'Reason: Personal Illness']]);
  assert.deepStrictEqual(review(t, 'Akana, Pua').map((r) => [r.Issue, r.Review]), [['Early Sign-Out (10:00 AM)', '']]);
  assert.deepStrictEqual(review(t, 'Kahale, Lani').map((r) => [r.Issue, r.Review]), [['Early Sign-Out (2:30 PM)', '']]);
  const line = rowsOf(t, 'Review').findIndex((r) => r[1] === 'Lee, Bo') + 2;
  edit(t, 'Review', line, 6, 'Unexpected absence');
  assert.strictEqual(review(t, 'Lee, Bo')[0].Paperwork, 'Needed');
});

test('A planned early leave typed in ahead of time is filled in, not duplicated', () => {
  const t = fresh();
  tab(t, 'Review').appendRow([new Date('2027-01-04T00:00:00-10:00'), 'Santos, Maria', '', '', '', 'Scheduled absence', '', 'Dentist 1 PM', '']);
  at('2027-01-04', '7:40 AM'); punch(t, '10010001', 'Sign In');
  at('2027-01-04', '12:30 PM'); punch(t, '10010001', 'Early Sign-Out', 'Medical / Dental Appointment');
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  assert.deepStrictEqual(review(t, 'Santos, Maria').map((r) => [r.Issue, r.Review, r.Notes]),
    [['Early Sign-Out (12:30 PM)', 'Scheduled absence', 'Dentist 1 PM; Reason: Medical / Dental Appointment']]);
});

test('Sign-out 10 minutes before Scheduled End is not flagged', () => {
  const t = fresh();
  at('2027-01-04', '8:00 AM'); punch(t, '10020002', 'Sign In');
  at('2027-01-04', '4:20 PM'); const r = punch(t, '10020002', 'Sign Out');
  assert.ok(r.success && !/leave form/.test(r.message), r.message);
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  assert.strictEqual(review(t, 'Chen, David').length, 0);
});

test('Hourly person never signs out = No sign-out; typing the time closes the line or changes it to Left early', () => {
  const t = fresh();
  at('2027-01-04', '7:00 AM'); punch(t, '10050005', 'Sign In'); punch(t, '10080008', 'Sign In');
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  assert.strictEqual(review(t, 'Akana, Pua')[0].Issue, 'No sign-out');
  assert.strictEqual(review(t, 'Lee, Bo')[0].Issue, 'No sign-out');
  at('2027-01-04', '5:05 PM');
  edit(t, 'Sign-In Log', logLine(t, 'Akana, Pua', '1/4'), 10, '3:30 PM');
  assert.strictEqual(review(t, 'Akana, Pua')[0].Review, 'Was here');
  assert.strictEqual(log(t, 'Akana, Pua')[0].Out, '3:30 PM');
  edit(t, 'Sign-In Log', logLine(t, 'Lee, Bo', '1/4'), 10, '1:00 PM');
  assert.strictEqual(review(t, 'Lee, Bo')[0].Review, 'Was here', 'no scheduled end, so not early');
  // a past day corrected in the log
  at('2027-01-05', '7:00 AM'); punch(t, '10050005', 'Sign In');
  at('2027-01-05', '5:00 PM'); t.gs.tick();
  at('2027-01-06', '9:00 AM');
  const line = log(t).findIndex((r) => r.Name === 'Akana, Pua' && /1\/5/.test(r.Date)) + 2;
  edit(t, 'Sign-In Log', line, 10, '1:00 PM');
  const r5 = review(t, 'Akana, Pua').find((r) => /1\/5/.test(r.Date));
  assert.strictEqual(r5.Issue, 'Left early (1:00 PM)');
  assert.strictEqual(log(t, 'Akana, Pua').find((r) => /1\/5/.test(r.Date)).Hours, '5.5');
});

test('Sign-out typed as "2:00" after a 7:00 AM sign-in = note to check AM and PM, hours blank', () => {
  const t = fresh();
  at('2027-01-04', '7:00 AM'); punch(t, '10050005', 'Sign In');
  at('2027-01-04', '3:40 PM');
  edit(t, 'Sign-In Log', 2, 10, '2:00');
  const sh = tab(t, 'Sign-In Log');
  assert.strictEqual(log(t, 'Akana, Pua')[0].Hours, '');
  assert.ok(/AM and PM/.test(sh.getRange(2, 11).getNote()), sh.getRange(2, 11).getNote());
  assert.strictEqual(todayRow(t, 'Akana, Pua').hours, '');
});

test('Signs in after an early report listed them as missing = that unreviewed line becomes Was here', () => {
  const t = fresh();
  at('2027-01-04', '9:00 AM'); t.gs.menuReport();
  assert.strictEqual(review(t, 'Chen, David')[0].Issue, 'No sign-in');
  assert.strictEqual(review(t, 'Day, Sam')[0].Issue, 'No sign-in');
  assert.strictEqual(review(t, 'Ito, Ken').length, 0, 'casual with no schedule is not expected');
  assert.strictEqual(review(t, 'Gone, Old').length, 0, 'inactive');
  at('2027-01-04', '9:30 AM'); punch(t, '10020002', 'Sign In');
  at('2027-01-04', '4:30 PM'); punch(t, '10020002', 'Sign Out');
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  assert.strictEqual(review(t, 'Chen, David').length, 1);
  assert.strictEqual(review(t, 'Chen, David')[0].Review, 'Was here');
});

test('Planned absence entered the day before = one line, kept as Scheduled absence', () => {
  const t = fresh();
  at('2027-01-04', '3:00 PM');
  tab(t, 'Review').appendRow([new Date('2027-01-05T00:00:00-10:00'), 'Akana, Pua', '', '', '', 'Scheduled absence', '', 'Doctor', '']);
  at('2027-01-05', '5:00 PM'); t.gs.tick();
  const lines = review(t, 'Akana, Pua');
  assert.strictEqual(lines.length, 1);
  assert.strictEqual(lines[0].Issue, 'No sign-in');
  assert.strictEqual(lines[0].Review, 'Scheduled absence');
  assert.strictEqual(lines[0].Paperwork, '');
});

test('Trigger runs several times after 5:00 PM = one report, one email', () => {
  const t = fresh();
  at('2027-01-04', '4:50 PM'); t.gs.tick();
  assert.strictEqual(t.env.mail.length, 0, 'not before Daily Report Time');
  ['5:00 PM', '5:10 PM', '5:20 PM', '9:00 PM'].forEach((x) => { at('2027-01-04', x); t.gs.tick(); });
  assert.strictEqual(t.env.mail.length, 1);
  const n = review(t).length;
  at('2027-01-04', '9:10 PM'); t.gs.tick();
  assert.strictEqual(review(t).length, n);
});

test('Trigger misses Friday, next runs Tuesday after a Monday holiday = Friday reported; nothing for the weekend or holiday', () => {
  const t = fresh();
  tab(t, 'Days Off').appendRow([new Date('2027-01-18T00:00:00-10:00'), 'Holiday']);
  t.env.props.lastReport = '2027-01-14'; // Thursday
  at('2027-01-19', '10:00 AM'); t.gs.tick(); // Tuesday morning
  assert.deepStrictEqual(t.env.mail.map((m) => m.subject.split(':')[0]), ['Sign-in report, Fri, Jan 15']);
  const days = [...new Set(review(t).map((r) => r.Date))];
  assert.deepStrictEqual(days, ['Fri 1/15/2027']);
  assert.strictEqual(t.env.props.lastReport, '2027-01-18');
});

test('New day starts = Today shows the new day with blank times, log unchanged', () => {
  const t = fresh();
  at('2027-01-04', '8:00 AM'); punch(t, '10020002', 'Sign In');
  at('2027-01-04', '4:30 PM'); punch(t, '10020002', 'Sign Out');
  assert.deepStrictEqual(todayRow(t, 'Chen, David'), { date: 'Mon 1/4/2027', job: '', in: '8:00 AM', out: '4:30 PM', hours: '8' });
  const before = JSON.stringify(log(t));
  at('2027-01-05', '12:10 AM'); t.gs.tick();
  assert.deepStrictEqual(todayRow(t, 'Chen, David'), { date: 'Tue 1/5/2027', job: '', in: '', out: '', hours: '' });
  assert.ok(rowsOf(t, 'Today').every((r) => r[0] === 'Tue 1/5/2027'));
  assert.strictEqual(JSON.stringify(log(t)), before);
});

test('Today lists who is expected or signed in, with Casual Schedule times and job number', () => {
  const t = fresh();
  tab(t, 'Casual Schedule').appendRow([new Date('2027-01-05T00:00:00-10:00'), 'Ito, Ken', '10:00 AM', '1:00 PM', 'J-9']);
  at('2027-01-05', '6:00 AM'); t.gs.tick(); // Tuesday
  const names = rowsOf(t, 'Today').map((r) => r[1]);
  assert.deepStrictEqual(names, ['Akana, Pua', 'Chen, David', 'Ito, Ken', 'Kahale, Lani', 'Lee, Bo', 'Santos, Maria'], 'no Sam (MWF), no inactive, no unnamed');
  assert.deepStrictEqual(rowsOf(t, 'Today').find((r) => r[1] === 'Ito, Ken').slice(4, 7), ['10:00 AM', '1:00 PM', 'J-9']);
  at('2027-01-05', '8:00 AM'); punch(t, '10060006', 'Sign In'); // Sam comes in on an off day
  assert.ok(todayRow(t, 'Day, Sam'), 'anyone who signs in is listed');
  assert.strictEqual(tab(t, 'Today').protection.warningOnly, true);
});

test('Someone without office access calls menu functions from the kiosk page = refused', () => {
  const t = fresh();
  const triggers = t.env.triggers.slice();
  t.env.mode = 'web';
  ['menuSetup', 'menuReport', 'menuEmail', 'onOpen'].forEach((f) => assert.throws(() => t.gs[f](), /getUi/, f));
  assert.deepStrictEqual(t.env.triggers, triggers, 'setup did not run');
  assert.strictEqual(review(t).length, 0, 'report did not run');
});

test('Setup runs twice = no duplicate tabs, settings or triggers', () => {
  const t = fresh();
  t.gs.menuSetup();
  const names = t.ss.getSheets().map((s) => s.getName());
  assert.deepStrictEqual(names, ['Staff_Directory', 'Today', 'Sign-In Log', 'Review', 'Casual Schedule', 'Days Off', 'Settings']);
  assert.strictEqual(rowsOf(t, 'Settings').length, 6);
  assert.strictEqual(t.env.triggers.length, 1);
  assert.deepStrictEqual(tab(t, 'Staff_Directory').getRange(1, 1, 1, 11).getDisplayValues()[0], HEAD);
});

/* ---------------------------------------------------- kiosk and merge extras */

test('Kiosk: duplicate sign-in and sign-out without sign-in are refused', () => {
  const t = fresh();
  at('2027-01-04', '8:00 AM');
  assert.ok(!punch(t, '10020002', 'Sign Out').success);
  assert.ok(punch(t, '10020002', 'Sign In').success);
  const again = punch(t, '10020002', 'Sign In');
  assert.ok(!again.success && /already signed in/.test(again.message), again.message);
  assert.strictEqual(log(t, 'Chen, David').length, 1);
  assert.ok(!punch(t, '99999999', 'Sign In').success, 'unknown ID');
  assert.ok(!punch(t, '10070007', 'Sign In').success, 'inactive');
  assert.ok(!t.gs.recordAttendance({ employeeId: '10020002', initials: '', action: 'Sign Out' }).success, 'initials required');
  assert.ok(!punch(t, '10020002', 'Early Sign-Out', '').success, 'reason required');
});

test('Kiosk: lookup shows "First Last" and never the roster', () => {
  const t = fresh();
  assert.deepStrictEqual(JSON.parse(JSON.stringify(t.gs.lookupEmployee('10010001'))), { found: true, name: 'Maria Santos' });
  assert.strictEqual(t.gs.lookupEmployee('12345678').found, false);
  assert.strictEqual(typeof t.gs.kioskStart, 'undefined');
});

test('Kiosk: initials are kept for sign-in and sign-out', () => {
  const t = fresh();
  at('2027-01-04', '8:00 AM'); t.gs.recordAttendance({ employeeId: '10020002', initials: 'dc', action: 'Sign In' });
  at('2027-01-04', '4:30 PM'); t.gs.recordAttendance({ employeeId: '10020002', initials: 'DC', action: 'Sign Out' });
  assert.strictEqual(log(t, 'Chen, David')[0].Initials, 'DC / DC');
});

test('Expected days come from Scheduled Days: Sam (Mon, Wed, Fri) is not missing on Tuesday', () => {
  const t = fresh();
  at('2027-01-05', '5:00 PM'); t.gs.tick();
  assert.strictEqual(review(t, 'Day, Sam').length, 0);
  assert.strictEqual(review(t, 'Chen, David')[0].Issue, 'No sign-in');
});

test('Unexpected absence sets Paperwork to Needed; the email menu BCCs them, and again on a second click', () => {
  const t = fresh();
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  const line = rowsOf(t, 'Review').findIndex((r) => r[1] === 'Chen, David') + 2;
  edit(t, 'Review', line, 6, 'Unexpected absence');
  assert.strictEqual(review(t, 'Chen, David')[0].Paperwork, 'Needed');
  t.gs.menuEmail(); t.gs.menuEmail();
  assert.strictEqual(t.env.dialogs.length, 2);
  t.env.dialogs.forEach((d) => assert.ok(d.html.includes(encodeURIComponent('chen@example.org')), 'Chen in BCC'));
  assert.ok(!t.env.dialogs[0].html.includes('santos'), 'only Needed');
  edit(t, 'Review', line, 6, 'Scheduled absence');
  assert.strictEqual(review(t, 'Chen, David')[0].Paperwork, '');
});

test('Paperwork email includes the absence date: one BCC draft per date, all dates for someone absent twice', () => {
  const t = fresh();
  at('2027-01-04', '5:00 PM'); t.gs.tick(); // Mon: everyone missing
  at('2027-01-05', '8:00 AM'); ['10010001', '10020002', '00030003', '10080008'].forEach((id) => punch(t, id, 'Sign In'));
  at('2027-01-05', '5:00 PM'); t.gs.tick(); // Tue: only Akana missing
  const mark = (who, day) => edit(t, 'Review', rowsOf(t, 'Review').findIndex((r) => r[1] === who && r[0].includes(day)) + 2, 6, 'Unexpected absence');
  mark('Chen, David', '1/4'); mark('Kahale, Lani', '1/4'); mark('Akana, Pua', '1/4'); mark('Akana, Pua', '1/5');
  t.gs.menuEmail();
  const html = t.env.dialogs[0].html;
  const drafts = [...html.matchAll(/href="([^"]+)"/g)].map((m) => {
    const q = new URLSearchParams(m[1].replace(/&#38;/g, '&').split('?')[1]);
    return { bcc: q.get('bcc'), body: q.get('body') };
  });
  assert.strictEqual(drafts.length, 2);
  const one = drafts.find((d) => d.bcc.includes('chen'));
  assert.strictEqual(one.bcc, 'chen@example.org,kahale@example.org');
  assert.ok(one.body.includes('early departure on Mon, Jan 4. Please'), one.body);
  const two = drafts.find((d) => d.bcc.includes('akana'));
  assert.strictEqual(two.bcc, 'akana@example.org');
  assert.ok(two.body.includes('on Mon, Jan 4 and Tue, Jan 5.'), two.body);
  assert.ok(!/\{dates\}/.test(two.body));
});

test('An older Email Message without {dates} still gets the date, on its own line after the greeting', () => {
  const t = fresh();
  const st = tab(t, 'Settings'), line = rowsOf(t, 'Settings').findIndex((r) => r[0] === 'Email Message') + 2;
  st.getRange(line, 2).setValue('Aloha,\n\nPlease turn in your leave form.\n\nMahalo');
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  edit(t, 'Review', rowsOf(t, 'Review').findIndex((r) => r[1] === 'Chen, David') + 2, 6, 'Unexpected absence');
  t.gs.menuEmail();
  const body = new URLSearchParams(t.env.dialogs[0].html.match(/href="([^"]+)"/)[1].replace(/&#38;/g, '&').split('?')[1]).get('body');
  assert.strictEqual(body, 'Aloha,\n\nDate: Mon, Jan 4\n\nPlease turn in your leave form.\n\nMahalo');
});

test('Casual Schedule makes a casual person expected, and their shift times are used', () => {
  const t = fresh();
  tab(t, 'Casual Schedule').appendRow([new Date('2027-01-04T00:00:00-10:00'), 'Ito, Ken', '10:00 AM', '1:00 PM', 'J-9']);
  at('2027-01-04', '10:05 AM'); punch(t, '10040004', 'Sign In');
  assert.strictEqual(log(t, 'Ito, Ken')[0].SchedEnd, '1:00 PM');
  assert.strictEqual(log(t, 'Ito, Ken')[0].Job, 'J-9');
  at('2027-01-04', '12:00 PM');
  assert.ok(punch(t, '10040004', 'Sign Out').needReason, 'an hour before the shift ends');
});

test('Setup refuses a directory that is not the office\'s 15-column one', () => {
  const t = load([['Employee_ID', 'Full_Name', 'Staff_Type', 'Department', 'Email', 'Active', 'Notes'], ['10010001', 'Maria Santos', 'Teacher', 'Grade 3', 'm@x', 'Yes', '']]);
  assert.throws(() => t.gs.menuSetup(), /columns have moved/);
  assert.strictEqual(t.ss.getSheets().length, 1);
});

test('Staff_Directory is never written: kiosk, corrections, reports, emails, setup and new days', () => {
  const t = load(PEOPLE);
  const before = snapshot(t);
  at('2027-01-04', '6:00 AM'); t.gs.menuSetup(); t.gs.menuSetup();
  at('2027-01-04', '8:00 AM'); punch(t, '10020002', 'Sign In'); punch(t, '10050005', 'Sign In'); punch(t, '10010001', 'Sign In');
  at('2027-01-04', '9:00 AM'); t.gs.menuReport();
  at('2027-01-04', '11:00 AM'); punch(t, '10010001', 'Early Sign-Out', 'Personal Leave');
  at('2027-01-04', '4:30 PM'); punch(t, '10020002', 'Sign Out');
  edit(t, 'Sign-In Log', logLine(t, 'Akana, Pua', '1/4'), 10, '2:00');
  at('2027-01-04', '5:00 PM'); t.gs.tick();
  edit(t, 'Review', 2, 6, 'Unexpected absence'); t.gs.menuEmail();
  at('2027-01-05', '12:10 AM'); t.gs.tick();
  assert.strictEqual(snapshot(t), before);
});

test('If a column moves later, the kiosk and the report stop instead of mixing up people', () => {
  const t = fresh();
  const dir = tab(t, 'Staff_Directory');
  dir.getRange(1, 9).setValue('Active'); dir.getRange(1, 10).setValue('Email'); // someone swaps I and J
  at('2027-01-04', '8:00 AM');
  const r = punch(t, '10020002', 'Sign In');
  assert.ok(!r.success && /columns have moved/.test(r.message), r.message);
  assert.strictEqual(log(t).length, 0);
  at('2027-01-04', '5:00 PM');
  assert.throws(() => t.gs.tick(), /columns have moved/);
  assert.strictEqual(review(t).length, 0);
});

test('The old 15-column directory is refused until the four columns are removed', () => {
  const old = PEOPLE.map((r, i) => r.slice(0, 8).concat(i ? ['', '', '', ''] : ['T-SEAS JOB#', 'Actual Sign-Out', 'Actual Sign-In', 'Actual Hours'], r.slice(8)));
  const t = load(old);
  at('2027-01-04', '6:00 AM');
  assert.throws(() => t.gs.menuSetup(), /I is "T-SEAS JOB#"/);
  assert.ok(!t.gs.recordAttendance({ employeeId: '10020002', initials: 'DC', action: 'Sign In' }).success);
});

console.log(results.join('\n'));
console.log('\n' + passed + ' of ' + results.length + ' passed');
process.exitCode = passed === results.length ? 0 : 1;
