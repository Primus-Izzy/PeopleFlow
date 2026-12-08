# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- **Edit** never saved anything (the server looked for fields named like the sheet headers, the form sent different names) while it reported success, and **Update Employee** also added a duplicate employee.
- After **Clear Form** (or an edit), every **Add Employee** added the employee twice.
- **Delete** removed the employee above the selected one and refused to delete the first employee.
- An edit to the first employee would have been written over the header row.
- As soon as an employee had a start or birth date, the Directory, Onboard and Reports tabs stopped working, because the server sent `Date` objects (which `google.script.run` turns into `null`). All data now reaches the sidebar as text and numbers.
- **Settings** in the menu failed with "No HTML file named Settings"; it now opens a Settings dialog.
- Employee IDs were a timestamp plus random digits; they are now sequential (EMP000001, EMP000002, ...) and never reused.
- Creating a checklist again, or for a second employee with the same name, cleared the existing checklist and its progress. Checklists are now named with the Employee ID and never overwritten.
- **Generate HR Report** and **Setup Templates** from the sidebar reported success even when they failed or found no data; the report could clear any sheet called "HR Report"; tenure counted terminated employees and future start dates as "< 1 year".
- Opening the sidebar before setup created an empty Employee Directory sheet; PeopleFlow now asks you to run setup.
- Phone numbers lost leading zeros and text starting with `=` became a formula. Input is validated (required names, email format and uniqueness, dates, salary).
- Dates from the date pickers are saved as that day in the spreadsheet's time zone; the edit form now shows start and birth dates (they were always empty).
- The onboarding tab picked the employee by list position, so it could create a checklist for the wrong person after the list changed.
- Sheet data shown in the sidebar is HTML-escaped; every server call shows its error; errors no longer disappear after 5 seconds; buttons no longer rely on the global `event`.

### Added

- Settings dialog: company name, HR contact email, and defaults for welcome email drafts and onboarding checklists.
- Due dates in checklists, counted from the start date (onboarding) or the last working day (offboarding), using day offsets in the editable templates; a status dropdown in each checklist.
- Welcome email sent from the Add tab (on by default) or the Onboard tab, with a result that says whether it went out.
- Org chart from the Manager column (Reports tab and Extensions menu), headcount by status, department and hire year, and a guarded CSV export (these three come from the owner's build and were completed and tested).
- Per-employee choice to create an onboarding checklist and send a welcome email when adding an employee; both settings now work.
- Performance Rating field in the form, department and manager suggestions, search across more fields, the onboarding and offboarding templates open from the sidebar.
- HR report sections for the summary, employment status of all employees, tenure buckets and upcoming starts; the Reports tab shows the same figures.
- Date formats and an Employment Status dropdown in the new directory sheet; Employee IDs for rows typed without one; warnings for duplicate IDs.
- Document lock around every change so simultaneous users cannot create duplicate IDs or overwrite each other.
- Unit tests (`test/peopleflow.test.mjs`), README, TESTING.md and marketplace listing data.

### Changed

- **Privacy:** the add-on no longer asks for full Gmail (`gmail.send` was requested, but `GmailApp` really needs the restricted `https://mail.google.com/`), full Drive or your email address. It asks for the current spreadsheet, its own UI, `script.send_mail` (welcome email) and `drive.file` (the export folder it creates).
- The directory list only receives contact and job details; salary, birth date, address, emergency contact, rating and notes are loaded only when an employee is edited.
- **Export Data** asks which columns to include (sensitive ones off by default), confirms, writes dates as `yyyy-MM-dd`, and saves a private CSV in a *PeopleFlow Exports* folder; it no longer needs full Drive access.
- The welcome email is sent with `MailApp` instead of `GmailApp`, with the HR email as reply-to, and the result says whether it was sent.
- Org chart and headcount no longer create an empty Employee Directory when run before setup, take the year of a start date in the spreadsheet's time zone, and write names that look like formulas as text. Writing the org chart no longer shows a second alert from the sidebar.
- Settings moved from a sidebar tab to the Settings dialog (also reachable from the sidebar). The manifest time zone is `Etc/UTC` (it was `Africa/Lagos`).
- Employee IDs use the owner's build's format and counter (`PEOPLEFLOW_SEQ_EMP`); settings keep the owner's build's property keys.
- Email address is optional when adding an employee.

### Removed

- The *Notification email* setting: nothing in PeopleFlow sent notifications, and the setting needed your email address (user-email permission). The stored value is deleted the next time settings are saved.
- The empty, unused *PeopleFlow Settings* sheet is no longer created (an existing one is left alone).
- The unused server function `searchEmployees` (the sidebar searches the loaded list).
- The confirm-then-rebuild behaviour of the owner's helper `confirmDestructiveSetup_` for setup (setup never erases anything); a smaller confirmation remains only for rewriting the *Org Chart* sheet.

## 1.0.0

- Original release.
