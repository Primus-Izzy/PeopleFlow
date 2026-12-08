# PeopleFlow

A simple employee directory for Google Sheets: keep employee records in your spreadsheet, create onboarding and offboarding checklists with due dates, and build basic HR reports.

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) · **Repository:** https://github.com/Primus-Izzy/PeopleFlow · **Website:** https://primus-izzy.github.io/PeopleFlow/

## Features

- **Employee Directory sheet**: one click creates it with the columns Employee ID, First Name, Last Name, Email, Phone, Job Title, Department, Manager, Start Date, Employment Status, Office Location, Emergency Contact Name and Phone, Birth Date, Address, Salary, Performance Rating and Notes. Dates are formatted `yyyy-mm-dd`, phone numbers are kept as text (leading zeros and `+` survive), and Employment Status has a dropdown (Active, Inactive, On Leave, Terminated). Running setup again never overwrites the sheet; it only gives an Employee ID to rows you typed without one.
- **Add, edit and delete employees** in the sidebar. Employee IDs are sequential (EMP000001, EMP000002, ...) and never reused. First and last name are required; email addresses are checked and must be unique. Clearing a field when editing clears it in the sheet.
- **Search and filter**: search by name, email, phone, job title, department, manager, location or ID, and filter by department and status.
- **Private details stay out of the list**: the directory list only receives contact and job details. Salary, birth date, address, emergency contact, performance rating and notes are loaded only when you edit that employee.
- **Onboarding and offboarding checklists**: one click copies the *Onboarding Checklist* or *Offboarding Checklist* template into a new sheet for the employee (for example *Onboarding - Jane Doe (EMP007)*) with a status dropdown. Due dates are counted from the employee's start date, or from the last working day you enter for offboarding. Edit the templates to change the tasks and the day offsets. An existing checklist is never overwritten.
- **Welcome email**: when you add an employee who has an email address (and the setting or the checkbox on the Add tab is on, as it is by default), PeopleFlow sends them a welcome email from your account, with your company name, their job title, start date and manager, and your HR contact (replies go to the HR email). The result message says whether it went out and why not if it did not. **Send Welcome Email** on the Onboard tab sends it again. It is the only email PeopleFlow sends.
- **Reports**: the Reports tab shows headcount by department and employment status, tenure and who starts in the next 30 days. **Generate HR Report** writes the same figures to an *HR Report* sheet (rebuilt each time).
- **Org chart**: built from the Manager column (a manager can be written as a name, an Employee ID or an email address). Managers that are not in the directory, ambiguous names and reporting cycles are listed instead of hidden. **Write to Sheet** (or **Extensions > PeopleFlow > Write Org Chart to Sheet**) writes the hierarchy to an *Org Chart* sheet and asks before it replaces a sheet that already has data.
- **Headcount**: employees on record by employment status and department, and hires per year from the Start Date. Exits per year are shown only if the directory has a leaving-date column (Exit Date, End Date, Termination Date or Last Day); PeopleFlow never estimates them.
- **Guarded CSV export**: you choose the columns first; Salary, Birth Date, Address, Emergency Contact Name and Phone and Performance Rating are unticked by default. A confirmation names every sensitive column still included, then PeopleFlow saves the CSV in a *PeopleFlow Exports* folder in your Drive and sets the file to private (and says so if it could not).
- **Settings**: company name, HR contact email, and whether new employees get a welcome email and an onboarding checklist by default (both on by default).

Dates use the spreadsheet's time zone (File > Settings).

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. For each file in [`src/`](src/), create a file with the same name in the Apps Script editor and paste its contents: `Code.gs` (script file), and `Sidebar.html`, `Settings.html` and `Styles.html` (HTML files; enter the name without `.html`).
4. Open **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, then replace the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. Save, then reload the spreadsheet. The PeopleFlow menu appears under **Extensions**.

**(b) With clasp**

```bash
npm install
npm run deploy -- login     # sign in to Google once
npm run deploy -- setup     # creates the Apps Script project and .clasp.json
npm run deploy -- push      # uploads src/
```

Then, in the Apps Script editor (`npm run deploy -- open`), choose **Deploy > Test deployments > Install** and open a spreadsheet to try it.

## Usage

1. **Extensions > PeopleFlow > Initialize Employee Directory** creates the *Employee Directory* sheet. (The sidebar also offers a **Set up Employee Directory** button.)
2. **Extensions > PeopleFlow > Open PeopleFlow** opens the sidebar. On the **Add** tab, enter at least the first and last name. **Create an onboarding checklist** and **Send a welcome email** follow your Settings; untick them for this person if you do not want them, then click **Add Employee**. The message tells you whether the welcome email was sent.
3. On the **Directory** tab, search or filter, click an employee and choose **Edit** or **Delete**. **Edit** opens the Add tab with all their details; click **Update Employee** to save or **Cancel**.
4. On the **Onboard** tab, choose an employee and click **Create Onboarding Checklist** or **Send Welcome Email**. For someone who is leaving, enter the last working day and click **Create Offboarding Checklist**. **Set Up Templates** creates the two template sheets (this also happens automatically the first time you create a checklist); **Onboarding Template** and **Offboarding Template** open them for editing. You can also use **Extensions > PeopleFlow > Setup Onboarding Templates**.
5. On the **Reports** tab, see the quick stats and headcount, click **Generate HR Report** (or **Extensions > PeopleFlow > Generate HR Report**) for the *HR Report* sheet, **Build Org Chart** and **Write to Sheet** for the reporting hierarchy, or **Export CSV** to choose columns and save a private CSV in your Drive.
6. **Extensions > PeopleFlow > Settings** (or **Settings** at the bottom of the sidebar) sets your company name, the HR contact email used in welcome emails, and the defaults for new employees.

You can also type employees straight into the sheet. Keep the column order and either give each row a unique Employee ID or run **Initialize Employee Directory** again to assign the missing ones.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Create and update the Employee Directory, checklist template, checklist and HR Report sheets in the spreadsheet where you use the add-on, and read them for the sidebar. It cannot open any other file. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the PeopleFlow menu, the sidebar, the Settings dialog and result messages inside Google Sheets. |
| `https://www.googleapis.com/auth/script.send_mail` | Send the welcome email to a new employee from your account (`MailApp`). It cannot read your mail. |
| `https://www.googleapis.com/auth/drive.file` | Create the *PeopleFlow Exports* folder and the CSV files you export in it. It only reaches files PeopleFlow itself created, not the rest of your Drive. |

PeopleFlow does not ask for access to your whole Gmail, your whole Drive or your email address.

## Privacy

PeopleFlow reads and writes only the spreadsheet you use it in. Employee records, including any private details you enter (salary, birth date, address, emergency contacts, performance rating, notes), stay in that spreadsheet in your Google account, and anyone you share the spreadsheet with can see them; share it only with people who should. Settings and the last Employee ID number handed out are stored in the spreadsheet's document properties. The only email it sends is the welcome email to a new employee (first name, job title, start date, manager, company name and HR contact), through Google's mail service from your account. The CSV export copies the columns you choose into a file in a *PeopleFlow Exports* folder in your Drive, private to you; anyone you share that file with can read it. PeopleFlow does not call any external service, and it does not collect, share or sell any data.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # browser tests in headless Chromium: generic click-through and a scripted session (needs: npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` - the add-on: `Code.gs` (server), `Sidebar.html`, `Settings.html`, `Styles.html` (shared CSS), `appsscript.json`
- `test/` - unit tests (`peopleflow.test.mjs`) plus the generic static and smoke tests
- `test-ui/` - generic browser test of the sidebar and dialog, and `peopleflow-flows.test.mjs`, a scripted session with real data
- `tools/` - static checker, Apps Script mock runtime, UI harness and clasp deploy helper

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/PeopleFlow. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT. See [LICENSE](LICENSE).
