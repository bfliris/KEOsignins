# Reconciling Version A and Version B

- **Version A** is this repository: `Code.gs`, `Index.html`, `MissingSignInLogger.gs`.
- **Version B** is the uploaded `Code.gs` plus `RECONCILE.md`. B's `Kiosk.html` was **not** uploaded, so B's kiosk screens are known only from what B's `Code.gs` expects (`kioskStart`, `kioskCheck`, `kioskPunch`).

## Decisions

| Question | Answer |
|---|---|
| Kiosk page | Keep the current Keonepoko kiosk (`Index.html`). It keeps the 8-digit Employee ID on the dial pad, the name shown for confirmation, initials and the early sign-out reason dropdown. It returns to Sign In after each submit. It calls B's server logic. B's name list and 4-digit code are not used, so the roster is never sent to the page. |
| Ordinary sign-out | A third tab, **Sign Out**, for hourly staff at the end of a shift. If someone uses it more than Early Leave Minutes before their scheduled end, the kiosk switches them to Early Sign-Out with their ID and initials kept and asks for a reason. |
| Version A data | Never used live. Nothing to migrate. A's tabs can be deleted. |
| Defaults | Keep 15 early-leave minutes, the 5-hour break threshold and the 5:00 PM report. All three are editable in Settings. |
| Re-emailing | "Email staff who owe paperwork" includes everyone still marked Needed every time, as a reminder, until Paperwork is set to Received. |
| Absence date in the staff email | Requested after launch. Staff are grouped by their absence dates: one BCC draft per date, or per set of dates for someone absent more than once. `{dates}` in the Email Message setting becomes, for example, "Mon, Jan 4 and Tue, Jan 5". A message without `{dates}` (set up before this change) gets a "Date:" line after the greeting. |
| Early Sign-Outs on Review | Requested after launch. Every Early Sign-Out at the kiosk adds a Review line right away: Issue `Early Sign-Out (time)`, Notes `Reason: …`. This happens whatever the schedule says, including no scheduled end, after the end, or when the person comes back later. Automatic updates leave these lines alone until the office reviews them. The 5 PM report treats them as the same issue as `Left early`, so it adds no duplicate. A planned line the office typed in ahead of time is filled in instead of a new line being added. |
| Staff_Directory read-only, new Today tab | Requested after launch. The office removed T-SEAS JOB#, Actual Sign-Out, Actual Sign-In and Actual Hours. The directory is now 11 columns (A–K: Employee ID, Full Name, Employment Type, Staff Type, Scheduled Days, Scheduled Start, Scheduled End, Scheduled Hours, Email, Active, Notes), and the script never writes to it. A **Today** tab shows everyone expected today plus anyone who signed in, with scheduled times, job number (from Casual Schedule or the log), first sign-in, last sign-out and total hours. It is rebuilt from Sign-In Log after each kiosk entry, each edit to the log or Casual Schedule, and every 10 minutes. It is display-only, with a warning if someone edits it. Corrections are made in Sign-In Log. The directory-to-log copying, the nightly reset, and the one case that deleted a log row are gone. |

**Base: Version B** for everything behind the kiosk. It already meets the stated requirements: the office's 15-column directory, no dashboard, a report that runs itself, review dropdowns, one BCC email, early-leave flags, and three employee types. Version A adds the Keonepoko kiosk page and a few ideas, listed below. A cannot be the base because it is built around a 7-column directory and a dashboard, and the user rejected the dashboard.

## Comparison

### Tabs and columns

| Behavior | Version A | Version B | Keep | Why |
|---|---|---|---|---|
| Staff directory | `Staff_Directory`, created by setup with 7 columns: Employee_ID, Full_Name, Staff_Type, Department, Email, Active, Notes. It holds 3 sample people. | Uses the office's existing 15-column `Staff_Directory` (A–O), read by position. Setup only renames the sign-in column and formats J:L. (See the column order correction below.) | B | Requirement: the office manager changes nothing and the 15 columns stay in order. A's layout does not match her file. |
| Who someone is | Employee ID (8 digits) | Full name (column B) | **User's call** | B's known limit: renaming someone disconnects their history. A's ID key avoids that. Switching B to ID is possible but touches every tab. |
| Employment types | One "Staff_Type" list (Teacher, EA, Custodian, …). No employment type. | Column D: Certificated, Classified or Casual, which drives the rules. Column E Staff Type is copied through. | B | Requirement: three employee types. |
| Schedules | None. Everyone is expected every weekday. | Scheduled Days, Start, End and Hours on the directory, plus a `Casual Schedule` tab | B | Casual and part-week staff would be falsely reported missing under A. |
| Attendance log | `Daily_Log` (10 columns): Timestamp, Date, Time, Employee_ID, Full_Name, Staff_Type, Action, Initials, Reason, Notes. One row per punch. | `Sign-In Log` (12 columns), one row per shift: sign-in, sign-out, hours, job number | B | Hours for classified and casual staff need paired in and out times. |
| Initials as signature | Required on every punch and stored | None | **User's call** | Asked together with the kiosk identification question |
| Early sign-out reason | Required dropdown (Medical, Illness, Family Emergency, School Business, Personal Leave, Other + text). Stored in Reason. | Not asked. Leaving early is flagged in Review. | **User's call** | Could go into the log's Notes column if kept |
| Today's view | `Daily_Dashboard`, formulas per staff row | Yellow K:M on the directory: today's first in, last out and hours. Cleared each new day. | B | The user rejected a dashboard. |
| Leave paperwork | `Leave_Forms` tab (Date, ID, Name, Leave_Type, Paperwork_Submitted Yes/No/Pending, Notes) | `Review` tab: Paperwork column Needed/Received, set automatically by the Review dropdown | B | Requirement: she reviews each line with dropdowns. |
| Missing record | `Missing_Sign_In_Log` (Date, ID, Name, Staff_Type, Email, Leave submitted, Alert, Email_Status) | `Review` (Date, Name, Employment Type, Staff Type, Issue, Review, Paperwork, Notes, Emailed) | B | One tab covers no sign-in, no sign-out and left early. |
| Holidays | Hard-coded list in the script (`2026-12-25`, `2027-01-01`) | `Days Off` tab the office edits | B | The office can maintain it without editing code. Seed it with A's two dates. |
| Settings | Constants in code: trigger hour 9, subject, body, skip-if-leave-submitted | `Settings` tab: School Name, Office Manager Email, Daily Report Time, Early Leave Minutes, Deduct Break After Hours, Email Subject, Email Message | B | Editable without code |
| Job numbers | None | T-SEAS JOB# (J), copied to the log, never cleared | B | |

### Menu, triggers and email

| Behavior | Version A | Version B | Keep | Why |
|---|---|---|---|---|
| Menu name | "Sign-In Admin" | "Staff Sign-In" | B | |
| Log missing now | "1. Log Today's Missing Sign-Ins Now" | "Run today's report now" (also emails the report) | B | |
| BCC email | "2. Create BCC Gmail Draft for Today": `GmailApp.createDraft` in the clicker's account, today only, skips Leave = Yes | "Email staff who owe paperwork": Gmail compose link with everyone marked Needed on any day, in groups of 40 | B | Requirement: one email to everyone unaccounted for. B needs no Gmail permission. |
| Individual emails | "3. Send Individual Reminder Emails": sends right away with MailApp | None | Drop A | Requirement: one BCC email. B never sends to staff automatically. |
| Trigger setup | Menu item "Setup Daily Workday Trigger" | `setup()` deletes all triggers and creates one 10-minute `tick` | B | It also removes A's 9 AM trigger. |
| When the report runs | Daily trigger at 9–10 AM. It reports only "not signed in by 9", with no end-of-day check. | After Daily Report Time (5:00 PM). It catches up on skipped days, up to 7 back. | B | Requirement: an end-of-day report. A at 9 AM also misses afternoon shifts. |
| Report email to the office manager | None. Only the tab is written. | Emailed table of that day's Review lines | B | Requirement |
| `onOpen` | Defined in `MissingSignInLogger.gs` | Defined in `Code.gs` | B; delete A's file | Two `onOpen` functions in one project is a conflict, and only one runs. |
| Office edits | None | `onEdit` keeps K:M and the log in sync, fixes typed times and refreshes unreviewed Review lines | B | |

### Kiosk

| Behavior | Version A | Version B | Keep | Why |
|---|---|---|---|---|
| Page file | `Index.html`: Keonepoko branding (maroon and gold, Pueo logo, school footer), demo mode | `Kiosk.html`, **not supplied**. Expects a name list, a 4-digit code, then an IN or OUT button. | **User's call** | Without B's file, the kiosk has to be built on A's page using B's server functions. |
| Identification | Types the 8-digit Employee ID on a dial pad. The name appears for confirmation. Initials required. | Picks their name from a list (`kioskStart` sends every active name), then enters the last 4 digits of the ID. 5 wrong tries locks the name for 5 minutes. | **User's call** | A: stronger check, and no staff roster on the page. B: easier to use. |
| Actions | "Daily Sign-In" tab and "Early Sign-Out" tab. There is no regular sign-out. | The server decides: IN if not signed in, otherwise OUT. Certificated staff only get "I am leaving early". | B's logic | Classified and casual staff must sign out for hours. |
| Duplicate sign-in | Blocked if a Sign In exists today (last 500 log rows) | Lock plus server recheck of the expected action. Reads the last 1000 log rows. | B | |
| After submit | Form clears and returns to Sign In mode (added this week) | Unknown (no Kiosk.html) | Port A's behavior | Shared terminal |
| Leave-form reminder | None | `kioskPunch` returns `early: true`, and the kiosk should remind about the leave form | B | Test scenario |

### Problems found in Version B to fix during the merge

| Problem | Effect | Fix |
|---|---|---|
| `setup()` doesn't end in `_` and doesn't call `getUi()` first | Anyone with the kiosk link can run it from the page. It deletes and recreates triggers, then errors. | Rename it to `setup_()` and run it from a "Set up / repair" menu item that calls `getUi()` first |
| `setup()` ends by calling `onOpen()` | `getUi()` fails when setup is run from the script editor, so first-time setup ends in an error | Same fix: run setup from the menu |
| `tick` can be called from the page | Low risk: it only reports when the report is due | Leave as is and note it |
| `menuEmail` includes every line still marked Needed, including ones already emailed | Each click re-emails people who haven't turned in paperwork | Probably intended as a reminder. Confirm with the user. |
| `hours_` takes the break from the directory schedule, even when `Casual Schedule` gives that day different times | Casual break could be wrong on irregular days | Use the shift's start and end when present |
| `kioskStart` sends every active staff name to the page | Anyone with the link sees the roster | Goes away if the kiosk asks for the full ID instead of a name |

### Known limits in B that A handles better

- **Renames:** A keys on Employee ID, so a rename doesn't break history.
- **Code strength:** A uses the full 8 digits instead of the last 4.

The other known limits in B (`onEdit` without a lock, midday leave-and-return, teachers leaving without the kiosk, Emailed meaning "draft opened", pay-period totals, setup not migrating data) are not handled by A either.

## What the merged version changes in B

- **Kiosk:** B's `kioskStart`, `kioskCheck`, `kioskPunch` and the 4-digit code check are removed. Two functions replace them: `lookupEmployee(id)`, which returns the name as "First Last", and `recordAttendance({employeeId, initials, action, reason})`. Both find people by Employee ID, ignoring leading zeros, because a directory ID stored as a number loses them. The log still keys on name, as in B.
- **Sign-In Log:** gains an **Initials** column (sign-in / sign-out initials). An early sign-out reason goes into Notes as "Early: reason".
- **Setup:** `setup` is now `setup_`, run from the menu item **Staff Sign-In > Set up / repair**, so the kiosk page can't call it. It refuses a `Staff_Directory` whose headers are not in the expected order, such as A's 7-column sample.
- **Settings:** "School Name" is removed because the Keonepoko page has the name built in. The email message says Aloha and Mahalo.
- **Hours:** the break is worked out from that day's scheduled start and end in the log, which come from Casual Schedule when there is a line there.
- **Removed from A:** `MissingSignInLogger.gs`, the dashboard, `Leave_Forms`, `Daily_Log`, `Missing_Sign_In_Log`, the 9 AM trigger and individual emails.

## Correction: the office's real column order

RECONCILE.md described the directory with Email in column C. The office's real header row has Email in **column M**:

| A | B | C | D | E | F | G | H | I | J | K | L | M | N | O |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| Employee ID | Full Name (Last, First) | Employment Type | Staff Type | Scheduled Days | Scheduled Start | Scheduled End | Scheduled Hours | T-SEAS JOB# | Actual Sign-In | Actual Sign-Out | Actual Hours | Email | Active | Notes |

**What went wrong.** The first launch used B's positions. Each sign-in blanked that person's email in M, and the start-of-day reset would have cleared all of M. Every other field was read one column off: employment type, schedules, job number. Setup had also renamed K instead of J.

**What changed:**
- `COL` now matches the real order.
- Setup sets J to "Actual Sign-In" and K to "Actual Sign-Out", formats L as hours, and leaves M alone.
- `checkDir_` checks row 1, A to O, before the script reads or writes the directory. If a column moves, the kiosk, the reset and setup stop with a message instead of overwriting data.

## Testing

`node test/scenarios.js` runs `Code.gs` against a simulated spreadsheet (`test/sim.js`) with sample people only. Results: 29 of 29 pass. That covers all 14 scenarios in RECONCILE.md plus kiosk, email and setup checks. Two tests guard column M: emails survive a sign-in and a new day, and a moved column stops the script. Breaking the code on purpose (break deduction, early-sign-out redirect, duplicate sign-in) makes tests fail, so they do check behavior. The kiosk page was also driven in a browser with a stand-in server: the Sign Out tab, the redirect to Early Sign-Out with ID and initials kept, and the reset to Sign In.

**Not yet confirmed in a real Google account:** authorization, the menu, the 10-minute trigger, `onEdit`, dropdowns, the web app opened from a different school account, the Gmail link, and how Sheets displays typed times in K:L.

## Setup steps

Do this in a **copy** of the office spreadsheet first, not the live one.

1. In the copy, open **Extensions > Apps Script**.
2. Delete the old files and triggers:
   - Delete `MissingSignInLogger.gs` if it is there.
   - Replace `Code.gs` and `Index.html` with the versions in this repository.
   - Under **Triggers** (clock icon), delete any old triggers. Setup also removes them.
3. Save, then reload the spreadsheet. A **Staff Sign-In** menu appears.
4. Choose **Staff Sign-In > Set up / repair**. Approve the permissions, then choose it again if needed.
5. On the **Settings** tab, check Office Manager Email. Add school holidays to **Days Off**.
6. Deploy the kiosk:
   - In Apps Script, choose **Deploy > New deployment > Web app**.
   - Set Execute as: **Me**, and Who has access: your school domain.
   - Open the link on the kiosk device. It should not be signed in as you or the office manager.
7. Delete the old tabs from Version A: `Daily_Log`, `Leave_Forms`, `Daily_Dashboard`, `Missing_Sign_In_Log`, and A's sample `Staff_Directory` if the copy has one. Archive old web app deployments under **Deploy > Manage deployments**.
8. After any change to `Index.html`, choose **Deploy > Manage deployments > edit > New version**. Saving alone does not update the kiosk.
