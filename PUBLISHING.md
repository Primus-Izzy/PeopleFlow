# Publishing PeopleFlow on the Google Workspace Marketplace

This guide takes PeopleFlow from this repository to a public listing on the
[Google Workspace Marketplace](https://workspace.google.com/marketplace). Steps 1 to 3 are done once
per Google account; the rest once per add-on. Google's reference:
[Publish an add-on](https://developers.google.com/workspace/add-ons/how-tos/publish-add-on-overview),
[Configure the Marketplace SDK](https://developers.google.com/workspace/marketplace/enable-configure-sdk),
[Create a store listing](https://developers.google.com/workspace/marketplace/create-listing).

**OAuth verification needed:** yes, sensitive-scope verification (free; Google asks for a demo video and it typically takes up to about 10 days).
Check the classification Google shows for each scope on the consent screen's Data Access page; it is authoritative.

## 1. Prepare your computer (once)

1. Install [Node.js](https://nodejs.org) 22 or later and [Git](https://git-scm.com).
2. Turn on the Apps Script API for your Google account: <https://script.google.com/home/usersettings>.
3. In this folder: `npm install`, then `npm run deploy -- login` (opens a browser to sign in).

## 2. Website and domain (once for all add-ons)

The listing needs a homepage, privacy policy, terms of service and support URL. They are already
written for PeopleFlow and served by GitHub Pages:

| Page | URL |
|---|---|
| Homepage | https://primus-izzy.github.io/PeopleFlow/ |
| Privacy policy | https://primus-izzy.github.io/PeopleFlow/privacy.html |
| Terms of service | https://primus-izzy.github.io/PeopleFlow/terms.html |
| Support | https://github.com/Primus-Izzy/PeopleFlow/issues |

They are published from the `Primus-Izzy.github.io` repository (Settings > Pages > Deploy from
branch `main`, folder `/`). For the OAuth consent screen, Google must see that you own the domain:
in [Google Search Console](https://search.google.com/search-console) add the URL-prefix property
`https://primus-izzy.github.io/`, choose *HTML file* verification, and put the downloaded file in `publish/site-extra/` of
the GSheet-Addons repository (the website is rebuilt from that repository each time it is published,
so a file committed straight to `Primus-Izzy.github.io` would be removed). Once the website has been
published again with the file, press Verify. One verification covers all add-ons.

## 3. Create the Apps Script project

```bash
npm run deploy -- setup
npm run deploy -- push
```

`setup` creates a standalone Apps Script project called "PeopleFlow" and writes `.clasp.json`
(keep it; it is ignored by git). To try the add-on before publishing: `npm run deploy -- open`, then
in the Apps Script editor **Deploy > Test deployments > Install**, open any spreadsheet and use
**Extensions > PeopleFlow**.

## 4. Google Cloud project

1. In the [Google Cloud console](https://console.cloud.google.com/projectcreate) create a project
   named `peopleflow`. Note its **project number** (Dashboard).
   Publishing needs this *standard* project; the default one Apps Script creates cannot be used.
2. In the Apps Script editor: **Project Settings > Google Cloud Platform (GCP) Project > Change
   project**, paste the project number, and confirm.

## 5. OAuth consent screen (Google Auth Platform)

In the Cloud console open **Google Auth Platform** (formerly *OAuth consent screen*):

- **Branding**: App name `PeopleFlow` (50 characters max, must not contain "Google"); user support
  email; app logo `docs/assets/logo-120.png`; app homepage, privacy policy and terms links from the
  table above; authorized domain `primus-izzy.github.io`; developer contact email.
- **Audience**: User type **External**, then **Publish app** so the status is *In production* (an app
  left in *Testing* or set to *Internal* is a common rejection reason).
- **Data access**: add exactly these scopes (the same list as `src/appsscript.json`):

| Scope | What users see | Justification to paste |
|---|---|---|
| `https://www.googleapis.com/auth/drive.file` | See, edit, create, and delete only the specific Google Drive files the add-on uses | Creates the PeopleFlow Exports folder and the CSV files you export in it. It only reaches files PeopleFlow created, not the rest of your Drive. |
| `https://www.googleapis.com/auth/script.container.ui` | Display and run third-party web content in prompts and sidebars inside Google applications | Shows the PeopleFlow menu, the sidebar, the Settings dialog and result messages inside Google Sheets. |
| `https://www.googleapis.com/auth/script.send_mail` | Send email as you | Sends the welcome email to a new employee from your account. It is the only email PeopleFlow sends, and it cannot read your mail. |
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | View and manage the spreadsheet you use the add-on in | Creates and updates the Employee Directory, checklist template, checklist and HR Report sheets in the spreadsheet where the add-on is used, and reads them for the sidebar. It cannot access any other file. |

- **Verification**: submit the app for verification. Record a short screen video (unlisted YouTube
  link) that shows installing PeopleFlow, the consent screen with the scopes above, and each feature
  that uses them.
  You can configure the Marketplace listing while verification is pending, but cannot publish until
  it is approved.

## 6. Google Workspace Marketplace SDK

1. **APIs & Services > Library**: enable **Google Workspace Marketplace SDK**.
2. Create a version to publish:
   ```bash
   npm run deploy -- release "PeopleFlow 1.1.0"
   ```
   It prints the **Script ID** and **version number**.
3. Marketplace SDK > **App Configuration**:
   - App visibility: **Public**. This choice is permanent.
   - Installation settings: Individual + Admin install.
   - App integration: **Google Workspace add-on > Editor add-on > Sheets add-on**: enter the Script
     ID and the version number.
   - OAuth scopes: the same scopes as in step 5.
   - Developer information: name, website `https://primus-izzy.github.io/PeopleFlow/`, email.
4. Marketplace SDK > **Store Listing**:

| Field | Value |
|---|---|
| App name | PeopleFlow |
| Short description (200 characters max) | Keep a searchable employee directory in your spreadsheet, create onboarding and offboarding checklists with due dates, and build simple HR reports. |
| Detailed description | the `description` text in `marketplace.json` (copy below) |
| Category | HR & legal |
| Application icon 128x128 | `docs/assets/icon-128.png` |
| Application icon 32x32 | `docs/assets/icon-32.png` |
| Card banner 220x140 | `docs/assets/banner-220x140.png` |
| Screenshots (1280x800) | `docs/assets/screenshot-1.png`; add real screenshots from your own spreadsheets too |
| Terms of service URL | https://primus-izzy.github.io/PeopleFlow/terms.html |
| Privacy policy URL | https://primus-izzy.github.io/PeopleFlow/privacy.html |
| Support URL | https://github.com/Primus-Izzy/PeopleFlow/issues |

Detailed description to paste:

```text
PeopleFlow turns a Google Sheets spreadsheet into a simple employee directory for small businesses. One click creates an Employee Directory sheet for contact details, job title, department, manager, start date, employment status and, if you want, private details such as emergency contacts, birth date and salary.

Add, edit, search and filter employees in the sidebar. The directory list only shows contact and job details; private details are loaded only when you edit an employee.

Create an onboarding checklist for a new hire, or an offboarding checklist for someone who is leaving, in one click. Each checklist is copied from a template you can edit, with due dates counted from the start date or the last working day.

When you add an employee with an email address, PeopleFlow sends them a welcome email from your account (you can switch it off in Settings or per employee). It is the only email it sends.

The Reports tab and the HR Report sheet show headcount by department and employment status, tenure and upcoming start dates, and PeopleFlow can draw the reporting hierarchy from the Manager column as an org chart. Exporting the directory as CSV is a guarded step: you choose the columns, sensitive ones are unticked, and the private file is saved in a folder PeopleFlow creates in your Drive. PeopleFlow only works with the spreadsheet you open it in and calls no external service.

Features:
- One-click Employee Directory sheet with date formats and a status dropdown
- Add, edit and delete employees from the sidebar, with validation and duplicate email checks
- Search by name, email, job title or department and filter by department and status
- Private details (salary, birth date, address, emergency contact) loaded only when editing
- Onboarding and offboarding checklists copied from editable templates, with due dates
- Welcome email sent to a new employee from your account, with a clear result (switch off in Settings)
- Quick stats and an HR Report sheet: departments, employment status, tenure and upcoming starts
- Org chart from the Manager column, with unresolved managers and reporting cycles listed, and an Org Chart sheet
- Headcount by status and department, hires per year, and exits only when a leaving date is recorded
- Guarded CSV export: choose the columns, sensitive ones off by default, confirmation, private file in a PeopleFlow Exports folder
- Sequential Employee IDs that are never reused
- Setup never overwrites existing data

How to use:
1. Open a spreadsheet and choose Extensions > PeopleFlow > Initialize Employee Directory.
2. Choose Extensions > PeopleFlow > Open PeopleFlow and add employees on the Add tab.
3. Find, edit or delete employees on the Directory tab.
4. On the Onboard tab, create onboarding or offboarding checklists and send welcome emails.
5. On the Reports tab, see quick stats and headcount, generate the HR Report sheet, build and write the org chart, or export chosen columns as a private CSV.
6. Use Extensions > PeopleFlow > Settings to set your company name, HR contact email and defaults for new employees.

PeopleFlow is free and open source: https://github.com/Primus-Izzy/PeopleFlow
```

5. Press **Publish**. Google reviews the listing (and the OAuth verification if needed) and emails
   you the result.

## 7. Releasing updates

```bash
npm test && npm run test:ui
npm run deploy -- release "What changed"
```

Then change the version number on the Marketplace SDK **App Configuration** page and save. Do not
create a new *deployment* for updates; editor add-ons are published by version number.
