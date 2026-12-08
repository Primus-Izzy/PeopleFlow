# PeopleFlow test report

Version 1.1.0, tested 2026-12-08. This version is built on the owner's August 2026 build (`/home/user/gsheet/PeopleFlow`, called "the owner's version" below), not on the January original.

## How it was tested

| Layer | Command | What it covers | Result |
|---|---|---|---|
| Static checks | `npm run check` (also part of `npm test`) | Syntax, sidebar to server wiring, menu handlers, HTML file references, Apps Script API usage typechecked against `@types/google-apps-script`, manifest scopes, inline handlers, unescaped `innerHTML` | 0 errors, 0 warnings |
| Runtime smoke tests | `npm test` | The add-on loads, `onOpen` builds the menu in `AuthMode.NONE` and `FULL` with `createAddonMenu()`, `onInstall` works, every menu item runs on a sample spreadsheet, alone and one after another | pass |
| Unit tests | `npm test` (`test/peopleflow.test.mjs`) | 18 tests, listed below | 18/18 pass |
| Browser tests | `npm run test:ui` | `ui.test.mjs`: renders the sidebar and the Settings dialog in headless Chromium with `google.script.run` wired to the real server code, fills fields and clicks every visible button on every tab. `peopleflow-flows.test.mjs`: one scripted session with real data (below) | pass |
| The owner's checkers | `tools/*.js` from `/home/user/gsheet/tools`, run on the final `src/` | See "The owner's checkers" | clean, two findings fixed |

Totals: `npm test` 32 tests, 32 pass, 0 fail; `npm run test:ui` 4 tests, 4 pass, 0 fail.

### Unit tests (`test/peopleflow.test.mjs`)

1. The menu (now with Write Org Chart to Sheet) works in `AuthMode.NONE`; the sidebar renders with the shared styles and no unevaluated scriptlets; Settings opens as a dialog; the manifest asks for `drive.file`, `script.container.ui`, `script.send_mail` and `spreadsheets.currentonly` only (no full Gmail, full Drive or user email) and has the time zone `Etc/UTC`.
2. **Initialize Employee Directory** creates the sheet with the exact headers, a frozen header row, date formats and the Employment Status dropdown, and no unused settings sheet; running it again changes nothing; a row typed without an ID gets one; a user's own sheet with that name is refused and kept.
3. Before setup every sidebar call returns "not set up" with the next step and creates no sheets; the HR report menu shows an alert.
4. `addEmployee` assigns EMP000001, keeps a phone number's leading zero and `+`, parses the start date in the spreadsheet's time zone (Tokyo), normalizes the status, stores a salary as a number and formula-looking notes as text; email is optional; missing names, an invalid or duplicate email (any letter case), a future birth date, an impossible date, a negative salary and an unknown status are rejected and add nothing.
5. The directory list reaches the sidebar (no `Date` objects) without any private field; departments, managers (not terminated employees) and status counts are right; one employee's full record, private fields included, is loaded for editing; unknown IDs give a clear error.
6. `updateEmployee` changes the right row (the header row is untouched), clears emptied fields, keeps fields that were not sent, never adds a row, refuses another employee's email but accepts your own in another letter case, and keeps a status typed in the sheet.
7. `deleteEmployee` removes the chosen employee, including the first one and the last one (not the row above); deleted IDs are not reused; old random 1.0.0 IDs do not affect the numbering.
8. The welcome email is sent with `MailApp` (service, recipient, subject, body from the settings, reply-to the HR email, sender name); it is on by default and the setting and the per-employee option override each other correctly; no address, setting off and a failing `MailApp` (employee still added, reason in the message) are handled; **Send Welcome Email** sends it again; no public function sends to an address the page supplies.
9. Onboarding checklists: created automatically when the setting is on, missing templates are created, the header and every task are copied with due dates counted from the start date in the spreadsheet's time zone; creating it again keeps the existing sheet and its progress; a second employee with the same name gets their own sheet; without a start date the due dates stay empty and the message says why.
10. Offboarding checklists use the last working day and an edited template (negative offsets, text due values, blank rows skipped, empty status becomes Pending); an invalid date, a template without tasks and a missing employee give friendly errors.
11. Templates are created once with the default tasks and day offsets, never overwritten, open from the sidebar, and a user's own sheet with a template name is refused before anything is created.
12. Statistics and the HR Report: departments of current employees (terminated ones excluded), employment status of everyone, tenure buckets including "Not started yet" and "No start date", starts in the next 30 days; the report sheet shows the same numbers, is rebuilt (not appended), a user's own "HR Report" sheet is not cleared, and an empty directory gives a friendly error.
13. Export: the column list flags the sensitive columns; without confirmation nothing is written; excluding every column is refused; declining the confirmation creates no file; confirming names the sensitive columns still included, creates the *PeopleFlow Exports* folder and a private CSV in it, with dates as `yyyy-MM-dd`, quotes escaped and excluded columns absent.
14. Org chart: hierarchy from names, Employee IDs and differently spaced or cased names; counts of direct reports and team size; a manager that is not in the directory, an ambiguous manager and a reporting cycle are reported (and every employee is in exactly one list); the *Org Chart* sheet is written once, names that look like formulas are stored as text, rewriting asks first, declining leaves a user's own sheet untouched, and the menu item reports the outcome.
15. Org chart, headcount and export info need the directory (and create no sheet before setup); an empty directory and a missing Manager column give clear messages.
16. Headcount: status, department and hires per year in the spreadsheet's time zone (Jan 1 in Auckland is the new year, not the old one in UTC), missing start dates counted, exits only when the directory has a leaving-date column.
17. Settings: defaults (both options on), the owner's version's property keys, the placeholder company name ignored, an invalid HR email and an over-long company name rejected, a partial save keeps the other values, and the unused notification email (which held the user's address) is deleted.
18. Data written by the owner's version keeps working: `EMP0000nn` IDs continue, templates with empty due dates give checklists with empty due dates, an existing *PeopleFlow Settings* sheet is left alone.

### Browser flow test (`test-ui/peopleflow-flows.test.mjs`)

Setup from the sidebar; adding an employee whose last name is `<img src=x onerror=...>` (shown as text, no script runs) with the default welcome email and onboarding checklist (the email goes through `MailApp`, the phone keeps its leading zero); **Clear Form** followed by **Add Employee** adds exactly one row and says why no email was sent; selecting an employee and **Edit** loads the private fields; **Update Employee** changes the same row; **Send Welcome Email** on the Onboard tab; headcount, **Build Org Chart** and **Write to Sheet** on the Reports tab; the export shows sensitive columns unticked, naming **Salary** in the confirmation once ticked, and creates one file; **Delete** removes the selected employee only; the Settings dialog loads, saves and the new values are read back. No page errors, console errors or server errors. (This test caught a real bug while merging: an element I had removed was still referenced, so **Edit** never opened the form.)

### The owner's checkers

`/home/user/gsheet/tools` was copied to the scratch folder and run on the final `src/` (`wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`, `stub`, `dead`, `addon`, `blast`, `preview`).

- Findings fixed: `ux` flagged the unlabeled department and status filters (they have `aria-label`s again, as in the owner's version) and 10px status badges (now 11px).
- `idtest` skips the ID generator (`nextEmployeeId_` takes arguments the harness cannot supply); uniqueness and non-reuse are covered by unit tests 4 and 7.
- `crud` reports `addEmployee` as "THREW - Utilities.parseDate is not a function": that is a gap in the owner's checker's mock (`tools/gasmock.js` has no `Utilities.parseDate`); real Apps Script and this repository's mock both have it, and unit test 4 runs `addEmployee` against the typed mock.
- The owner's `scopes` check accepted `gmail.send` for `GmailApp`. That is wrong: `GmailApp` needs the restricted `https://mail.google.com/` (our static checker reports `MANIFEST_SCOPE_MISSING` for it, plus an unused-scope warning for `gmail.send`). The fix is `MailApp` with `script.send_mail`.
- `crud`/`undo`/`finance`/`logic`/`locale`/`preview` find nothing to exercise.

## What the owner's version had already fixed

Of the 25 bugs in the table below, the owner's version had already fixed **2** (#10 IDs, #17 escaping) and partly fixed 3 (#1, #8, #11); **20** were still present. It also added features that were kept (see "Owner features kept").

## Bugs found in the original code

"Owner's version" gives the file:line in `/home/user/gsheet/PeopleFlow` where the problem is or was.

| # | Original | Owner's version | Symptom | Fix in 1.1.0 |
|---|---|---|---|---|
| 1 | `Code.gs:36-41` | Partly: `Settings.html` was written, but `openSettings` (`Code.gs:50-55`) shows it with `showSidebar`, replacing the main sidebar | **Settings** failed ("No HTML file named Settings"). | Settings dialog (modal), also reachable from the sidebar. |
| 2 | `Code.gs:248-266` | Present (`Code.gs:262-280`) | `getAllEmployees` returned rows with `Date` objects, so the Directory, Onboard and Reports tabs crashed once any employee had a date. | Plain objects with dates as `yyyy-MM-dd` in the spreadsheet's time zone. |
| 3 | `Code.gs:185-203` | Present (`Code.gs:199-217`, `Sidebar.html:986-1005`) | `updateEmployee` matched sheet headers against form field names, so no edit was saved but "Employee updated successfully!" was shown. | Fields are mapped to columns explicitly. |
| 4 | `Code.gs:193` | Present (`Code.gs:208`) | Rows were addressed as list index + 1, so an edit to the first employee hit the header row. | Employees are found by Employee ID and their real row. |
| 5 | `Code.gs:205-220` | Present (`Code.gs:219-234`) | `deleteEmployee(rowIndex)` refused the first employee and deleted the employee above the selected one. | Delete by Employee ID. |
| 6 | `Sidebar.html:808-836, 867-870, 927-953` | Present (`Sidebar.html:920-948`, `1030-1066`) | **Update Employee** also added a duplicate, and after **Clear Form** every **Add Employee** added two rows. | One submit handler that adds or updates. |
| 7 | `Code.gs:172-175, 473-497, 509` | Present (`Code.gs:181-184`, `476-501`, `GmailApp.sendEmail` at `:492`) | Adding an employee with an email sent a welcome email automatically through `GmailApp`, which needs the restricted full-Gmail scope; the manifest asked for `gmail.send`, which does not cover it, so the call failed with an authorization error. | Kept the automatic welcome email (the owner's default) but send it with `MailApp` and `script.send_mail`; the result says whether it went out; a per-employee option and a setting switch it off; HR email as reply-to. |
| 8 | `Code.gs:565-592`, `Sidebar.html:1067-1088` | Partly: guarded export (`Code.gs:595-745`, `Sidebar.html:1181-1272`) with column choice, confirmation and `Access.PRIVATE`, but full `drive` scope (`appsscript.json`), dates exported as `Mon Jun 15 2024 00:00:00 GMT...` (`Code.gs:713-717`), the date in the file name from `toISOString()` (UTC), and `event.target` (`Sidebar.html:1243`) | Export wrote every column to the Drive root with full Drive access. | Kept the guarded flow; `drive.file` instead of `drive`; dates as `yyyy-MM-dd` in the spreadsheet's time zone; buttons found by ID; reading before setup says how to set up. |
| 9 | `Code.gs:506-531` | Present (`Code.gs:533-579`) | `Session.getActiveUser().getEmail()` (user-email scope) only filled defaults; the notification email and the auto-create setting were never used. | The auto-create setting works; the notification email and the user-email scope are gone. |
| 10 | `Code.gs:499-504` | Fixed: `generateEmployeeId` (`Code.gs:507-531`) with a counter in document properties | IDs were timestamp digits plus random digits. | Kept the format (EMP000001) and the counter; now under the document lock, and setup gives rows typed without an ID the next free one. |
| 11 | `Code.gs:140-183` | Partly: `sanitizeRowValues_` stores formula-looking text as text on add (`Code.gs:177`, `1396-1417`); still no validation, phone numbers become numbers, a blocking setup alert can appear from the sidebar (`Code.gs:159`) | No validation, text starting with `=` became a formula, phone numbers lost leading zeros. | Validation with clear messages; text and phone numbers stored as text; setup is explicit. |
| 12 | `Code.gs:403-471` | Present (`Code.gs:406-475`, `checklistSheet.clear()` at `:417`, `:452`) | Checklists named after the employee's name only and cleared on every run, due dates always empty. | Checklists named with the Employee ID and never overwritten; due dates from day offsets in the templates; status dropdown; one write per sheet. |
| 13 | `Code.gs:299-401`, `Sidebar.html:1048-1065` | Present (`Code.gs:313-404`, `Sidebar.html:1160-1179`) | **Generate HR Report** showed blocking alerts, reported success on failure, cleared any "HR Report" sheet; tenure counted terminated employees and used 365-day years. | The result is returned to the sidebar; a foreign sheet is not cleared; calendar years for current employees; summary and upcoming starts. |
| 14 | `Code.gs:554-563` | Present (`getOrCreateSheet`, `Code.gs:581-591`, also used by the org chart, headcount and export info) | Reads created an empty Employee Directory when PeopleFlow was not set up. | Reads require setup and say how to run it. |
| 15 | `Code.gs:49, 68` | Present (`Code.gs:57-91`) | Setup treated a one-row sheet as empty and wrote headers over it; created an empty "PeopleFlow Settings" sheet. | Only missing or empty sheets are set up; a foreign sheet is refused; no settings sheet. |
| 16 | `Code.gs:222-246` | Present (`Code.gs:236-260`) | `searchEmployees` was never called. | Removed. |
| 17 | `Sidebar.html:731-748, 776, 966, 1110, 1115` | Fixed: `escapeHtml` applied (`Sidebar.html:784`, `853-856`, `888`, `1078`, `1295-1300`) | Names, job titles, emails and departments inserted into `innerHTML` unescaped. | Kept; every value in the new sidebar is escaped. |
| 18 | `Sidebar.html:1049, 1068` | Present (`Sidebar.html:1161`, `1182`, `1243`, `1418`: `event.target`) | **Generate HR Report**, **Export Data** (and the new export and org chart buttons) used the global `event`. | Buttons are found by ID. |
| 19 | `Sidebar.html:771-779, 960-970, 982-1001, 1013-1032, 1093-1121, 1125-1133` | Present (`Sidebar.html:804-812`, `1068-1083`, `1498-1508`) | Several server calls had no failure handler. | One server-call helper with a failure handler that shows the error. |
| 20 | `Sidebar.html:963-966, 984-987, 1015-1018` | Present (`Sidebar.html:1078`: option value is the list index) | The Onboard tab picked the employee by list position. | The select holds Employee IDs. |
| 21 | `Sidebar.html:838-872` | Present (`Sidebar.html:950-985`, `setTimeout` at `:958`) | The edit form was filled after a timeout, dates never appeared, Performance Rating had no field. | The full record is loaded by ID; every field is filled. |
| 22 | `Code.gs:248-266` | Present (`Code.gs:262-280`) | The whole sheet, salaries included, was sent to the browser to show the list. | The list gets contact and job details; private details are loaded when editing. |
| 23 | `Sidebar.html:1044-1046` | Present (`Sidebar.html:1156-1158`) | **View Templates** only showed a message. | Buttons open the template sheets. |
| 24 | `Sidebar.html:1160-1173` | Present (`Sidebar.html:1534-1547`, removed after 5 s) | Errors disappeared after 5 seconds. | A message area that keeps messages until dismissed. |
| 25 | `Code.gs:534-552` | Present (`Code.gs:561-579`) | `saveSettings` stored any value. | Settings are validated. |

### New bugs found while merging

| # | Where | Symptom | Fix |
|---|---|---|---|
| 26 | Owner's `Code.gs:1137-1179` (`writeOrgChartToSheet`) | Node names and managers were written to the *Org Chart* sheet as typed, so a name or manager starting with `=` became a live formula (formula injection). | Every cell goes through `sanitizeCellValue_` (the owner's helper, now also applied here). |
| 27 | Owner's `Code.gs:1156-1160, 1360-1390` | Writing the org chart from the menu showed the "Org chart written" alert twice, and from the sidebar once as an alert and once as a message; both asked via `confirmDestructiveSetup_`, which counted the header row as a data row. | One result message (the menu wrapper alerts, the sidebar shows the message); the confirmation counts rows and names the sheet. |
| 28 | Owner's `Code.gs:1197-1215` (`recordedYear_`) | The hire year used `getFullYear()` (the script's time zone), so a start date of Jan 1 could count in the previous year, and text dates were parsed as UTC. | The year is taken in the spreadsheet's time zone; ISO text uses its own year. |
| 29 | Owner's `Code.gs:755-780`, `Sidebar.html:1243-1262` | The export ran with full `drive` scope although it only touches the folder and files it creates; `event.target` was used for the button. | `drive.file`; buttons found by ID. |
| 30 | Owner's `Code.gs:593-640`, `Settings.html:12-30` | The notification email setting said "where PeopleFlow notifications are sent" but nothing sent notifications. | Removed (see "Removed from the owner's version"). |
| 31 | Owner's `Code.gs:1396-1417` | `sanitizeCellValue_` was only applied on add; edits (`updateEmployee`) wrote raw text. | Edits store text the same way. |

## Owner features kept

- **Org chart** (`getOrgChart`, `writeOrgChartToSheet`, menu item *Write Org Chart to Sheet*, panel in the Reports tab) with unresolved managers, ambiguous names and cycles reported; the owner's algorithm (`orgChartFromValues_`) is unchanged.
- **Headcount** summary by status, department, hire year and exits when a leaving-date column exists; no estimates.
- **Guarded CSV export** to a *PeopleFlow Exports* folder: column choice with sensitive columns off by default, confirmation naming them, `Access.PRIVATE` with an honest warning if that fails. Only the scope changed (`drive.file`) and dates are written correctly.
- **Automatic welcome email** when an employee with an address is added (on by default), now through `MailApp`.
- `sanitizeCellValue_` formula protection, the EMP000001 ID format with its `PEOPLEFLOW_SEQ_EMP` counter, the `PF_*` setting keys (company name, HR email, send welcome email, auto-create onboarding), the `escapeHtml` helper and `aria-label`s on the filters.

## Removed from the owner's version

- The *Notification email* setting (and `userinfo.email`): nothing sent notifications, and the field only defaulted to the user's own address. Documented in the CHANGELOG.
- The empty *PeopleFlow Settings* sheet that Initialize created.
- `searchEmployees` (never called), `getAllEmployees` (replaced by `getEmployees`, which does not send private fields), `confirmDestructiveSetup_` (setup never erases).
- The `Settings` panel inside the sidebar (replaced by the Settings dialog, which the owner's build also wrote as `Settings.html`).

## Known limitations

- Everyone who can open the spreadsheet can read every column, including salaries, birth dates and addresses. PeopleFlow keeps them out of the sidebar list, but the sheet itself is not protected; use Google Sheets sharing (or a separate spreadsheet) for sensitive details.
- Columns are read and written by position; keep the column order of the Employee Directory. Each sheet is recognized by its first header (*Employee ID*, *Task*).
- Checklist due dates are calculated when the checklist is created; changing the start date later does not move them. Checklists are separate sheets, and their progress is not summarized in the HR report.
- The welcome email text is fixed apart from the company name, HR email, job title, start date and manager; it is sent from the account of whoever is using the spreadsheet and counts against that account's daily mail quota.
- Phone numbers added through the sidebar are stored as text (leading zeros and `+` kept); a phone number typed straight into the sheet loses a leading zero unless you format that column as plain text first.
- Exported CSV files contain whatever columns you choose; once the file is shared, PeopleFlow can no longer protect it. CSV cells that start with `=`, `+`, `-` or `@` are not altered, so a spreadsheet program opening the file may treat them as formulas.
- The org chart matches managers by exact name, Employee ID or email (ignoring case and extra spaces); nicknames are not matched.
- The HR Report sheet is rebuilt each time; edits to it are lost.

## Manual checklist (real Google Sheets)

1. Install the test deployment and open a new spreadsheet: **Extensions > PeopleFlow** shows Open PeopleFlow, Initialize Employee Directory, Setup Onboarding Templates, Generate HR Report, Write Org Chart to Sheet, Settings. The consent screen lists the spreadsheet, the UI, "Send email as you" and "See, edit, create and delete only the specific Google Drive files you use with this app".
2. Open the sidebar before setup: the Set up card appears and no sheet is created. Click **Set up Employee Directory**.
3. Add an employee with your own email address, a phone number starting with 0, a start date and a salary: the row appears once with the exact date and phone number, the welcome email arrives (check the sender name, the reply-to and that the subject has no line break), and an *Onboarding - ...* sheet appears.
4. Click **Clear Form**, add a second employee without an email: exactly one new row, and the message says why no email was sent.
5. In the Directory, select the first employee, **Edit**: the salary and dates are filled in; change the job title, clear the notes, **Update Employee**: the same row changes and no row is added.
6. Onboard tab: **Send Welcome Email** (the browser confirmation dialog must appear inside the sidebar, which runs in a sandboxed frame); create an onboarding checklist with due dates, create it again (it opens the existing sheet), create an offboarding checklist with a last working day.
7. Reports tab: stats and headcount match the sheet; **Generate HR Report** writes the *HR Report* sheet.
8. Fill the Manager column with names, an Employee ID and a name that does not exist, and make two people report to each other: **Build Org Chart** lists them correctly; **Write to Sheet** writes the *Org Chart* sheet; run it again and confirm the replace prompt.
9. **Export CSV**: Salary and the other sensitive columns are unticked; tick Salary, confirm: a *PeopleFlow Exports* folder with a CSV appears in My Drive; open the file's sharing dialog and check it is restricted. Decline the confirmation once and check no file is created.
10. Set the spreadsheet's time zone (File > Settings) far from UTC and add someone starting on January 1: Headcount counts them in the right year and the sheet date shows the 1st (LIVE_TEST_FINDINGS time-zone item).
11. **Settings**: set a company name and HR email, untick the welcome email, save, reopen to check; add an employee with an email: nothing is sent.
12. Run **Initialize Employee Directory** again: "already set up", nothing changes.
13. Delete the last employee, add another: the new Employee ID is not reused.
14. The sidebar fits a 300 px window without horizontal scrolling, including the org chart tree.
