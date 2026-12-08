// Unit tests for PeopleFlow's server code, run against the in-memory Apps Script mock.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const HEADERS = ['Employee ID', 'First Name', 'Last Name', 'Email', 'Phone', 'Job Title', 'Department', 'Manager', 'Start Date',
  'Employment Status', 'Office Location', 'Emergency Contact Name', 'Emergency Contact Phone', 'Birth Date', 'Address', 'Salary',
  'Performance Rating', 'Notes'];
const DIRECTORY = 'Employee Directory';
const PRIVATE_FIELDS = ['salary', 'birthDate', 'address', 'emergencyContactName', 'emergencyContactPhone', 'performanceRating', 'notes'];

function newRuntime(options = {}) {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'HR', sheets: { Sheet1: [['Notes']] } }, ...options });
  assert.equal(rt.loadError, null);
  rt.open('FULL');
  return rt;
}

function setUp(options) {
  const rt = newRuntime(options);
  assert.equal(rt.callFromClient('setupEmployeeDirectory').success, true);
  return rt;
}

/** yyyy-MM-dd for today + days in a time zone. */
function dayKey(timeZone, days = 0) {
  const today = new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date());
  const [y, m, d] = today.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d + days)).toISOString().slice(0, 10);
}

function localDay(date, timeZone) {
  return new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(date);
}

const rows = (rt, name) => rt.values(name).slice(1);
const sheetCall = (rt, sheet, code) => rt.eval(`SpreadsheetApp.getActiveSpreadsheet().getSheetByName(${JSON.stringify(sheet)}).${code}`);
const add = (rt, data) => rt.callFromClient('addEmployee', { createOnboarding: false, sendWelcomeEmail: false, ...data });

function expectError(rt, fn, args, pattern) {
  const result = rt.callFromClient(fn, ...args);
  assert.equal(result.success, false, `${fn}(${JSON.stringify(args)}) should fail`);
  assert.match(result.message, pattern);
}

test('menu works in AuthMode.NONE, the sidebar and Settings dialog render, and only narrow scopes are requested', () => {
  const rt = createAddonRuntime(SRC);
  const items = rt.open('NONE');
  assert.deepEqual(items.map(i => i.caption), ['Open PeopleFlow', 'Initialize Employee Directory', 'Setup Onboarding Templates', 'Generate HR Report', 'Write Org Chart to Sheet', 'Settings']);
  for (const item of items) assert.ok(rt.hasFunction(item.functionName), item.functionName);

  rt.call('openSidebar');
  assert.equal(rt.lastUi().type, 'sidebar');
  assert.match(rt.lastUi().html, /function escapeHtml/);
  assert.match(rt.lastUi().html, /\.employee-item/, 'the shared styles are included');
  assert.doesNotMatch(rt.lastUi().html, /<\?/);
  rt.call('openSettings');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().file, rt.lastUi().title], ['modal', 'Settings', 'PeopleFlow Settings']);

  const manifest = JSON.parse(fs.readFileSync(new URL('../src/appsscript.json', import.meta.url), 'utf8'));
  assert.deepEqual(manifest.oauthScopes, [
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/script.container.ui',
    'https://www.googleapis.com/auth/script.send_mail',
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
  ], 'MailApp and drive.file instead of full Gmail and full Drive; no user-email scope');
  assert.equal(manifest.timeZone, 'Etc/UTC');
});

test('Initialize creates the directory with headers, formats and a status dropdown; running it again changes nothing', () => {
  const rt = newRuntime();
  rt.call('initializeEmployeeDirectory');
  assert.match(rt.state.alerts.at(-1).prompt, /The Employee Directory sheet is ready/);
  assert.deepEqual(rt.sheetNames(), ['Sheet1', DIRECTORY], 'no unused "PeopleFlow Settings" sheet');
  assert.deepEqual(rt.values(DIRECTORY)[0], HEADERS);
  assert.equal(sheetCall(rt, DIRECTORY, 'getFrozenRows()'), 1);
  assert.equal(sheetCall(rt, DIRECTORY, "getRange('I2').getNumberFormat()"), 'yyyy-mm-dd');
  assert.equal(sheetCall(rt, DIRECTORY, "getRange('N9').getNumberFormat()"), 'yyyy-mm-dd');
  assert.deepEqual([...sheetCall(rt, DIRECTORY, "getRange('J5').getDataValidation().getCriteriaValues()")[0]], ['Active', 'Inactive', 'On Leave', 'Terminated']);

  add(rt, { firstName: 'Ada', lastName: 'Lovelace' });
  const before = rt.values(DIRECTORY);
  const again = rt.callFromClient('setupEmployeeDirectory');
  assert.deepEqual([again.created, again.assignedIds], [false, 0]);
  assert.match(again.message, /already set up; your data was not changed/);
  assert.deepEqual(rt.values(DIRECTORY), before);

  rt.setValues(DIRECTORY, [...before, ['', 'Grace', 'Hopper']]);
  assert.equal(rt.callFromClient('getEmployees').missingIds, 1);
  assert.equal(rt.callFromClient('setupEmployeeDirectory').assignedIds, 1, 'a row typed without an ID gets one');
  assert.equal(rows(rt, DIRECTORY)[1][0], 'EMP000002');

  const foreign = newRuntime({ spreadsheet: { sheets: { [DIRECTORY]: [['Name', 'Phone'], ['Bob', '555']] } } });
  expectError(foreign, 'setupEmployeeDirectory', [], /already has a sheet named "Employee Directory" that was not created by PeopleFlow/);
  assert.deepEqual(foreign.values(DIRECTORY), [['Name', 'Phone'], ['Bob', 555]]);
});

test('before setup every sidebar call explains how to set up, and nothing is created', () => {
  const rt = newRuntime();
  for (const [fn, args] of [['getEmployees', []], ['getEmployee', ['EMP000001']], ['addEmployee', [{ firstName: 'A', lastName: 'B' }]],
    ['getDirectoryStats', []], ['createHRReport', []], ['exportEmployeeData', []], ['createOnboardingChecklist', ['EMP000001']]]) {
    const result = rt.callFromClient(fn, ...args);
    assert.equal(result.notSetUp, true, fn);
    assert.match(result.message, /Initialize Employee Directory/);
  }
  assert.deepEqual(rt.sheetNames(), ['Sheet1'], 'reads no longer create empty sheets');
  rt.call('generateHRReport');
  assert.match(rt.state.alerts.at(-1).prompt, /not set up in this spreadsheet yet/);
});

test('addEmployee assigns sequential IDs, stores text, phones and dates safely, and validates input', () => {
  const tz = 'Asia/Tokyo';
  const rt = setUp({ timeZone: tz });
  const added = add(rt, {
    firstName: 'Ada', lastName: 'Lovelace', email: 'ada@example.com', phone: '0123456789', emergencyContactPhone: '+44 20 7946 0000',
    jobTitle: 'Analyst', department: 'R&D', startDate: '2024-04-01', birthDate: '1990-12-10', salary: '55000.50', notes: '=HYPERLINK("x")',
    employmentStatus: 'on leave',
  });
  assert.deepEqual(added, { success: true, employeeId: 'EMP000001', message: 'Ada Lovelace was added as EMP000001.', welcomeEmailSent: false });
  const row = rows(rt, DIRECTORY)[0];
  assert.equal(row[4], '0123456789', 'the leading zero of the phone number is kept');
  assert.equal(row[12], '+44 20 7946 0000');
  assert.equal(row[8].toISOString(), '2024-03-31T15:00:00.000Z', 'the start date is midnight in Tokyo, not UTC');
  assert.equal(row[9], 'On Leave');
  assert.equal(row[15], 55000.5);
  assert.equal(row[17], '=HYPERLINK("x")', 'text that looks like a formula is stored as text');
  assert.equal(rt.formulas(DIRECTORY).length, 0);
  assert.equal(add(rt, { firstName: 'Grace', lastName: 'Hopper' }).employeeId, 'EMP000002', 'email is optional');

  const invalid = [
    [{ lastName: 'X' }, /First name is required/],
    [{ firstName: 'X' }, /Last name is required/],
    [{ firstName: 'X', lastName: 'Y', email: 'not-an-email' }, /not a valid email address/],
    [{ firstName: 'X', lastName: 'Y', email: 'ADA@example.com' }, /ADA@example.com is already used by Ada Lovelace \(EMP000001\)/],
    [{ firstName: 'X', lastName: 'Y', birthDate: dayKey(tz, 2) }, /Birth date cannot be in the future/],
    [{ firstName: 'X', lastName: 'Y', startDate: '2024-02-30' }, /Start date must be a valid date/],
    [{ firstName: 'X', lastName: 'Y', salary: '-1' }, /Salary must be a number of 0 or more/],
    [{ firstName: 'X', lastName: 'Y', employmentStatus: 'Retired' }, /Employment status must be one of/],
  ];
  for (const [input, message] of invalid) expectError(rt, 'addEmployee', [input], message);
  assert.equal(rows(rt, DIRECTORY).length, 2, 'invalid input adds nothing');
});

test('the directory list reaches the sidebar without private fields; one record is loaded in full for editing', () => {
  const tz = 'America/Chicago';
  const rt = setUp({ timeZone: tz });
  add(rt, { firstName: 'Ada', lastName: 'Lovelace', email: 'ada@example.com', department: 'R&D', manager: 'Grace Hopper', startDate: '2020-05-04', birthDate: '1990-12-10', salary: 90000, address: '1 Main St', emergencyContactName: 'Byron', performanceRating: 'Exceeds', notes: 'Private' });
  add(rt, { firstName: 'Grace', lastName: 'Hopper', department: 'Navy', employmentStatus: 'Terminated' });

  const list = rt.callFromClient('getEmployees');
  assert.notEqual(list, null, 'google.script.run would deliver null if a Date were included');
  assert.deepEqual(list.departments, ['Navy', 'R&D']);
  assert.deepEqual(list.managers, ['Ada Lovelace'], 'terminated employees are not offered as managers');
  assert.deepEqual(list.stats, { total: 2, active: 1, onLeave: 0, inactive: 0, terminated: 1 });
  const [ada] = list.employees;
  assert.equal(ada.startDate, '2020-05-04');
  for (const field of PRIVATE_FIELDS) assert.equal(field in ada, false, `${field} is not sent with the list`);

  const full = rt.callFromClient('getEmployee', 'emp000001').employee;
  assert.deepEqual([full.birthDate, full.salary, full.address, full.emergencyContactName, full.performanceRating, full.notes],
    ['1990-12-10', 90000, '1 Main St', 'Byron', 'Exceeds', 'Private']);
  expectError(rt, 'getEmployee', ['EMP000404'], /Employee EMP000404 was not found/);
});

test('updateEmployee changes the right row, clears fields that are emptied and keeps fields that are not sent', () => {
  const rt = setUp();
  add(rt, { firstName: 'Ada', lastName: 'Lovelace', email: 'ada@example.com', phone: '555-0100', notes: 'Remote', salary: 70000, department: 'R&D' });
  add(rt, { firstName: 'Grace', lastName: 'Hopper', email: 'grace@example.com' });

  const result = rt.callFromClient('updateEmployee', 'EMP000001', { jobTitle: 'Lead Analyst', notes: '', salary: '', phone: '' });
  assert.deepEqual(result, { success: true, employeeId: 'EMP000001', message: 'Ada Lovelace (EMP000001) was updated.' });
  assert.deepEqual(rt.values(DIRECTORY)[0], HEADERS, 'the header row is untouched (1.0.0 wrote the first employee over it)');
  const ada = rows(rt, DIRECTORY)[0];
  assert.deepEqual([ada[5], ada[17], ada[15], ada[4]], ['Lead Analyst', '', '', ''], 'changed and cleared fields');
  assert.deepEqual([ada[3], ada[6]], ['ada@example.com', 'R&D'], 'fields not sent are kept');
  assert.equal(rows(rt, DIRECTORY)[1][1], 'Grace', 'the other employee is unchanged');
  assert.equal(rows(rt, DIRECTORY).length, 2, 'an edit never adds a duplicate employee');

  expectError(rt, 'updateEmployee', ['EMP000002', { email: 'ADA@example.com' }], /already used by Ada Lovelace/);
  assert.equal(rt.callFromClient('updateEmployee', 'EMP000001', { email: 'ADA@example.com' }).success, true, 'an employee may keep their own email');
  sheetCall(rt, DIRECTORY, "getRange('J3').setValue('Contractor')");
  assert.equal(rt.callFromClient('updateEmployee', 'EMP000002', { employmentStatus: 'Contractor', jobTitle: 'Admiral' }).success, true, 'a status typed in the sheet survives an edit');
  expectError(rt, 'updateEmployee', ['EMP000404', { notes: 'x' }], /Employee EMP000404 was not found/);
});

test('deleteEmployee removes the chosen employee, and Employee IDs are never reused', () => {
  const rt = setUp();
  for (const name of ['Ada', 'Grace', 'Alan']) add(rt, { firstName: name, lastName: 'Test' });
  const deleted = rt.callFromClient('deleteEmployee', 'EMP000001');
  assert.equal(deleted.success, true, '1.0.0 refused to delete the first employee');
  assert.deepEqual(rows(rt, DIRECTORY).map(row => row[0]), ['EMP000002', 'EMP000003']);
  rt.callFromClient('deleteEmployee', 'EMP000003');
  assert.deepEqual(rows(rt, DIRECTORY).map(row => row[1]), ['Grace'], '1.0.0 deleted the employee above the selected one');
  assert.equal(add(rt, { firstName: 'Katherine', lastName: 'Johnson' }).employeeId, 'EMP000004', 'EMP000003 is not given out again');
  expectError(rt, 'deleteEmployee', ['EMP000003'], /Employee EMP000003 was not found/);

  const legacy = newRuntime({ spreadsheet: { sheets: { [DIRECTORY]: [HEADERS, ['EMP123456789', 'Old', 'Record']] } } });
  assert.equal(add(legacy, { firstName: 'New', lastName: 'Hire' }).employeeId, 'EMP000001', 'old random 1.0.0 IDs do not break numbering');
});

test('welcome emails are sent with MailApp using the settings, and the result says whether they went out', () => {
  const tz = 'America/New_York';
  const rt = setUp({ timeZone: tz });
  rt.callFromClient('saveSettings', { companyName: 'Acme & Co', hrEmail: 'hr@acme.example' });
  const start = dayKey(tz, 14);
  const result = rt.callFromClient('addEmployee', { firstName: 'Ada', lastName: 'Lovelace', email: 'ada+new@example.com', jobTitle: 'Analyst', manager: 'Grace Hopper', startDate: start, createOnboarding: false });
  assert.equal(result.welcomeEmailSent, true, 'the setting is on by default (owner version)');
  assert.match(result.message, /Welcome email sent to ada\+new@example\.com\./);
  assert.equal(rt.state.emails.length, 1);
  const mail = rt.state.emails[0];
  assert.deepEqual([mail.service, mail.to, mail.subject], ['MailApp', 'ada+new@example.com', 'Welcome to Acme & Co, Ada!']);
  assert.match(mail.body, /join us as Analyst, starting [A-Z][a-z]{2} \d{1,2}, \d{4}\./);
  assert.match(mail.body, /Grace Hopper will be in touch/);
  assert.match(mail.body, /contact HR at hr@acme\.example/);
  assert.equal(mail.replyTo, 'hr@acme.example');
  assert.equal(mail.name, 'Acme & Co HR');

  const noAddress = rt.callFromClient('addEmployee', { firstName: 'No', lastName: 'Email', createOnboarding: false });
  assert.deepEqual([noAddress.success, noAddress.welcomeEmailSent], [true, false]);
  assert.match(noAddress.message, /Welcome email not sent \(no email address was entered\)/);
  expectError(rt, 'resendWelcomeEmail', ['EMP000002'], /has no email address/);

  rt.callFromClient('saveSettings', { sendWelcomeEmail: false });
  const off = rt.callFromClient('addEmployee', { firstName: 'Default', lastName: 'Off', email: 'off@example.com', createOnboarding: false });
  assert.equal(off.welcomeEmailSent, false);
  assert.doesNotMatch(off.message, /Welcome email/, 'with the setting off nothing is said or sent');
  assert.equal(rt.state.emails.length, 1);
  assert.equal(rt.callFromClient('addEmployee', { firstName: 'Per', lastName: 'Employee', email: 'per@example.com', sendWelcomeEmail: true, createOnboarding: false }).welcomeEmailSent, true, 'the option on the form overrides the setting');
  assert.equal(rt.callFromClient('resendWelcomeEmail', 'EMP000003').success, true, 'a welcome email can be sent again from the Onboard tab');
  assert.equal(rt.state.emails.at(-1).to, 'off@example.com');
  assert.throws(() => rt.callFromClient('sendWelcomeEmail', 'x@y.com', 'X'), /not a function/, 'no public function sends to an address the page supplies');

  const failing = setUp();
  failing.eval("MailApp.sendEmail = function() { throw new Error('Service invoked too many times'); }");
  const failed = failing.callFromClient('addEmployee', { firstName: 'Ada', lastName: 'L', email: 'ada@example.com', createOnboarding: false });
  assert.equal(failed.success, true, 'the employee is still added');
  assert.equal(failed.welcomeEmailSent, false);
  assert.match(failed.message, /Welcome email not sent \(Service invoked too many times\)/);
  expectError(failing, 'resendWelcomeEmail', ['EMP000001'], /was not sent \(Service invoked too many times\)/);
});

test('onboarding checklists copy the template with due dates from the start date and are never overwritten', () => {
  const tz = 'Europe/Berlin';
  const rt = setUp({ timeZone: tz });
  rt.callFromClient('saveSettings', { autoCreateOnboarding: true });
  const result = rt.callFromClient('addEmployee', { firstName: 'Ada', lastName: 'Lovelace', startDate: '2026-06-15' });
  assert.equal(result.checklistSheet, 'Onboarding - Ada Lovelace (EMP000001)', 'created automatically when the setting is on');
  assert.match(result.message, /10 tasks .* due dates counted from the start date \(Jun 15, 2026\)/);
  assert.ok(rt.sheetNames().includes('Onboarding Checklist') && rt.sheetNames().includes('Offboarding Checklist'), 'missing templates are created');

  const checklist = rt.values(result.checklistSheet);
  assert.deepEqual(checklist[0], ['Task', 'Responsible Party', 'Due Date', 'Status', 'Notes', 'Employee ID', 'Employee Name', 'Completion Date']);
  const due = Object.fromEntries(checklist.slice(1).map(row => [row[0], localDay(row[2], tz)]));
  assert.equal(due['Send welcome email'], '2026-06-08', '7 days before the start date');
  assert.equal(due['Complete tax forms'], '2026-06-16');
  assert.ok(checklist.slice(1).every(row => row[3] === 'Pending' && row[5] === 'EMP000001' && row[6] === 'Ada Lovelace'));

  rt.setValues(result.checklistSheet, [checklist[0], ['Send welcome email', 'HR', checklist[1][2], 'Completed']]);
  const again = rt.callFromClient('createOnboardingChecklist', 'EMP000001');
  assert.equal(again.existed, true);
  assert.equal(rt.values(result.checklistSheet)[1][3], 'Completed', 'progress is kept (1.0.0 cleared the sheet)');

  add(rt, { firstName: 'Ada', lastName: 'Lovelace' });
  const namesake = rt.callFromClient('createOnboardingChecklist', 'EMP000002');
  assert.equal(namesake.sheetName, 'Onboarding - Ada Lovelace (EMP000002)', 'two employees with the same name get separate checklists');
  assert.match(namesake.message, /Due dates are empty because no start date was entered/);
  assert.ok(rows(rt, namesake.sheetName).every(row => row[2] === ''));
});

test('offboarding checklists use the last working day and the edited template; invalid templates are reported', () => {
  const tz = 'Australia/Sydney';
  const rt = setUp({ timeZone: tz });
  add(rt, { firstName: 'Grace', lastName: 'Hopper' });
  rt.callFromClient('setupChecklistTemplates');
  sheetCall(rt, 'Offboarding Checklist', 'clearContents()');
  rt.setValues('Offboarding Checklist', [
    ['Task', 'Responsible Party', 'Days From Last Day', 'Status', 'Notes'],
    ['Hand over projects', 'Manager', -5, '', 'Use the handover doc'],
    ['Return laptop', 'Employee', 'On the last day', 'Pending', ''],
    ['', '', '', '', ''],
  ]);
  const result = rt.callFromClient('createOffboardingChecklist', 'EMP000001', '2026-12-31');
  assert.equal(result.taskCount, 2, 'blank template rows are skipped');
  const [handover, laptop] = rows(rt, result.sheetName);
  assert.equal(localDay(handover[2], tz), '2026-12-26', '5 days before the last working day');
  assert.deepEqual([handover[3], handover[4]], ['Pending', 'Use the handover doc']);
  assert.equal(laptop[2], 'On the last day', 'text due values are copied as they are');

  expectError(rt, 'createOffboardingChecklist', ['EMP000001', '2026-13-01'], /Last working day must be a valid date/);
  sheetCall(rt, 'Onboarding Checklist', 'clearContents()');
  rt.setValues('Onboarding Checklist', [['Task', 'Responsible Party', 'Days From Start', 'Status', 'Notes']]);
  expectError(rt, 'createOnboardingChecklist', ['EMP000001'], /template has no tasks/);
  expectError(rt, 'createOnboardingChecklist', [''], /Choose an employee/);
});

test('templates are created once, never overwritten, and a foreign sheet with a template name is refused', () => {
  const rt = setUp();
  rt.call('setupOnboardingTemplates');
  assert.match(rt.state.alerts.at(-1).prompt, /Created the Onboarding Checklist and Offboarding Checklist templates/);
  assert.deepEqual(rt.values('Onboarding Checklist')[0], ['Task', 'Responsible Party', 'Days From Start', 'Status', 'Notes']);
  assert.deepEqual(rt.values('Onboarding Checklist')[1], ['Send welcome email', 'HR', -7, 'Pending', '']);
  rt.setValues('Onboarding Checklist', [['Task', 'Responsible Party', 'Days From Start', 'Status', 'Notes'], ['Our own task', 'HR', 0, 'Pending', '']]);
  const again = rt.callFromClient('setupChecklistTemplates');
  assert.deepEqual(again.created, []);
  assert.equal(rt.values('Onboarding Checklist')[1][0], 'Our own task');
  assert.match(rt.callFromClient('openChecklistTemplate', 'offboarding').message, /Opened the "Offboarding Checklist" sheet/);
  assert.equal(rt.eval('SpreadsheetApp.getActiveSpreadsheet().getActiveSheet().getName()'), 'Offboarding Checklist');

  const foreign = setUp();
  foreign.setValues('Onboarding Checklist', [['Step', 'Owner']]);
  expectError(foreign, 'setupChecklistTemplates', [], /already has a sheet named "Onboarding Checklist" that was not created by PeopleFlow/);
  assert.equal(foreign.sheetNames().includes('Offboarding Checklist'), false, 'nothing is created when one template sheet is foreign');
});

test('HR report and quick stats count current employees, statuses, tenure and upcoming starts', () => {
  const tz = 'America/Los_Angeles';
  const rt = setUp({ timeZone: tz });
  const yearsAgo = years => `${Number(dayKey(tz).slice(0, 4)) - years}${dayKey(tz).slice(4)}`;
  add(rt, { firstName: 'Ada', lastName: 'A', department: 'R&D', startDate: yearsAgo(6) });
  add(rt, { firstName: 'Bea', lastName: 'B', department: 'R&D', startDate: yearsAgo(2), employmentStatus: 'On Leave' });
  add(rt, { firstName: 'Cy', lastName: 'C', department: 'Sales', startDate: dayKey(tz, 10), jobTitle: 'Rep' });
  add(rt, { firstName: 'Dee', lastName: 'D', department: 'Sales', startDate: yearsAgo(1), employmentStatus: 'Terminated' });
  add(rt, { firstName: 'Eve', lastName: 'E' });

  const stats = rt.callFromClient('getDirectoryStats');
  assert.deepEqual([stats.total, stats.current], [5, 4]);
  assert.deepEqual(stats.departments, [{ name: 'R&D', count: 2 }, { name: '(No department)', count: 1 }, { name: 'Sales', count: 1 }], 'terminated employees are not counted');
  assert.deepEqual(stats.statuses, [{ name: 'Active', count: 3 }, { name: 'On Leave', count: 1 }, { name: 'Terminated', count: 1 }]);
  assert.deepEqual(stats.tenure, [{ name: '1-3 years', count: 1 }, { name: '5+ years', count: 1 }, { name: 'Not started yet', count: 1 }, { name: 'No start date', count: 1 }]);
  assert.deepEqual(stats.startingSoon.map(s => [s.name, s.startDate]), [['Cy C', dayKey(tz, 10)]]);

  rt.call('generateHRReport');
  assert.match(rt.state.toasts.at(-1).message, /HR Report sheet was updated/);
  const report = rt.values('HR Report');
  assert.equal(report[0][0], 'PeopleFlow HR Report');
  const value = label => report.find(row => row[0] === label)?.[1];
  assert.deepEqual([value('Employees in the directory'), value('Current employees (not Terminated)'), value('Terminated'), value('Starting in the next 30 days')], [5, 4, 1, 1]);
  assert.deepEqual(report.find(row => row[0] === 'R&D').slice(0, 3), ['R&D', 2, 50]);
  rt.call('generateHRReport');
  assert.equal(rt.values('HR Report').length, report.length, 'the report is rebuilt, not appended to');

  const other = setUp();
  add(other, { firstName: 'A', lastName: 'B' });
  other.setValues('HR Report', [['Our own notes']]);
  expectError(other, 'createHRReport', [], /already exists and was not created by PeopleFlow/);
  assert.deepEqual(other.values('HR Report'), [['Our own notes']]);
  expectError(setUp(), 'createHRReport', [], /no employees yet/);
});

test('export asks which columns, keeps sensitive ones out by default, confirms, and saves a private CSV in a PeopleFlow Exports folder', () => {
  const tz = 'Pacific/Auckland';
  const rt = setUp({ timeZone: tz });
  expectError(rt, 'exportEmployeeData', [{ confirmed: true }], /no employees to export yet/);
  add(rt, { firstName: 'Ada', lastName: 'Lovelace', email: 'ada@example.com', startDate: '2024-04-01', birthDate: '1990-12-10', salary: 55000.5, notes: 'say "hi", ok' });

  const info = rt.callFromClient('getEmployeeExportInfo');
  assert.deepEqual(info.headers, HEADERS);
  assert.deepEqual(info.sensitiveHeaders, ['Emergency Contact Name', 'Emergency Contact Phone', 'Birth Date', 'Address', 'Salary', 'Performance Rating']);
  assert.equal(info.employeeCount, 1);

  const preview = rt.callFromClient('exportEmployeeData', { excludeColumns: ['Salary'] });
  assert.deepEqual([preview.success, preview.requiresConfirmation], [false, true], 'nothing is written until the user confirms');
  assert.ok(preview.includedSensitive.includes('Birth Date') && !preview.includedSensitive.includes('Salary'));
  assert.equal(rt.state.created.length, 0);

  assert.match(rt.callFromClient('exportEmployeeData', { confirmed: true, excludeColumns: HEADERS }).message, /Every column was excluded/);

  const declined = createAddonRuntime(SRC, { spreadsheet: { name: 'HR', sheets: { Sheet1: [['Notes']] } }, uiResponses: { alert: 'NO' } });
  declined.open('FULL');
  declined.callFromClient('setupEmployeeDirectory');
  add(declined, { firstName: 'Ada', lastName: 'Lovelace' });
  const cancelled = declined.callFromClient('exportEmployeeData', { confirmed: true, excludeColumns: [] });
  assert.deepEqual([cancelled.success, cancelled.cancelled], [false, true]);
  assert.equal(declined.state.created.length, 0, 'declining the confirmation creates no file');
  assert.match(declined.state.alerts.at(-1).prompt, /WILL include these personal fields/);

  const exclude = info.sensitiveHeaders.filter(header => header !== 'Birth Date');
  const result = rt.callFromClient('exportEmployeeData', { confirmed: true, excludeColumns: exclude });
  assert.equal(result.success, true);
  assert.match(rt.state.alerts.at(-1).prompt, /WILL include these personal fields:\n  Birth Date\n/);
  assert.match(result.message, /"PeopleFlow Exports".*private to you/);
  assert.match(result.fileName, /^employee_data_\d{4}-\d{2}-\d{2}\.csv$/);
  assert.deepEqual(rt.state.created.map(item => [item.type, item.name]), [['driveFolder', 'PeopleFlow Exports'], ['driveFile', result.fileName]]);
  const csv = rt.eval(`DriveApp.getFilesByName(${JSON.stringify(result.fileName)}).next().getBlob().getDataAsString()`);
  assert.equal(rt.eval(`DriveApp.getFilesByName(${JSON.stringify(result.fileName)}).next().getSharingAccess().toString()`), 'PRIVATE');
  assert.equal(rt.eval(`DriveApp.getFoldersByName('PeopleFlow Exports').next().getFilesByName(${JSON.stringify(result.fileName)}).hasNext()`), true);
  assert.match(csv, /^"Employee ID","First Name"/);
  assert.match(csv, /"2024-04-01"/, 'dates are written as yyyy-MM-dd, not as a JavaScript date string');
  assert.match(csv, /"1990-12-10"/);
  assert.match(csv, /"say ""hi"", ok"/);
  assert.doesNotMatch(csv, /55000/, 'the excluded Salary column is not in the file');
});

test('org chart: hierarchy from the Manager column, unresolved and ambiguous managers, cycles, and a confirmed, injection-safe sheet', () => {
  const rt = setUp();
  const people = [
    ['Grace', 'Hopper', ''], ['Ada', 'Lovelace', 'Grace Hopper'], ['Alan', 'Turing', 'EMP000002'], ['Linus', 'Torvalds', 'grace  hopper'],
    ['Bob', 'Orphan', 'Nobody Here'], ['Sam', 'Same', ''], ['Sam', 'Same', ''], ['Eve', 'Ambiguous', 'Sam Same'],
    ['Cy', 'Cle', 'Di Cle'], ['Di', 'Cle', 'Cy Cle'], ['=Evil', 'Name', 'Grace Hopper'],
  ];
  for (const [first, last, manager] of people) add(rt, { firstName: first, lastName: last, manager });
  const chart = rt.callFromClient('getOrgChart');
  assert.equal(chart.success, true);
  assert.equal(chart.totalEmployees, 11);
  assert.equal(chart.placedCount + chart.unplacedCount, 11, 'every employee is in exactly one list');
  const grace = chart.tree.find(node => node.name === 'Grace Hopper');
  assert.deepEqual([grace.depth, grace.directReports, grace.totalReports], [0, 3, 4], 'Ada, Linus and =Evil report to Grace, Alan to Ada');
  assert.equal(chart.tree.find(node => node.name === 'Alan Turing').depth, 2, 'a manager can be given as an Employee ID');
  const reasons = chart.unplaced.map(node => node.rootReason);
  assert.ok(reasons.some(reason => /"Nobody Here" was not found in the directory/.test(reason)));
  assert.ok(reasons.some(reason => /"Sam Same" matches 2 employees/.test(reason)));
  assert.equal(chart.cycleCount, 1);
  assert.deepEqual([chart.orphanCount, chart.ambiguousCount, chart.cycleMemberCount], [1, 1, 2]);

  const written = rt.callFromClient('writeOrgChartToSheet');
  assert.equal(written.success, true);
  assert.match(written.message, /Org chart written to the "Org Chart" sheet/);
  const sheetRows = rt.values('Org Chart');
  assert.deepEqual(sheetRows[0], ['Level', 'Employee', 'Job Title', 'Department', 'Reports To', 'Direct Reports', 'Team Size', 'Data Issue']);
  assert.equal(sheetRows.length, 12);
  assert.equal(rt.formulas('Org Chart').length, 0, 'a name that looks like a formula is stored as text');
  assert.ok(sheetRows.some(row => String(row[1]).trim() === '=Evil Name'));

  const confirmations = rt.state.alerts.length;
  rt.callFromClient('writeOrgChartToSheet');
  assert.equal(rt.state.alerts.length, confirmations + 1, 'rewriting a sheet that has data asks first');
  assert.match(rt.state.alerts.at(-1).prompt, /"Org Chart" sheet has 12 rows/);

  const declined = createAddonRuntime(SRC, { spreadsheet: { name: 'HR', sheets: { Sheet1: [['Notes']], 'Org Chart': [['My own notes'], ['keep me']] } }, uiResponses: { alert: 'NO' } });
  declined.open('FULL');
  declined.callFromClient('setupEmployeeDirectory');
  add(declined, { firstName: 'Ada', lastName: 'Lovelace' });
  const cancelled = declined.callFromClient('writeOrgChartToSheet');
  assert.deepEqual([cancelled.success, cancelled.cancelled], [false, true]);
  assert.deepEqual(declined.values('Org Chart'), [['My own notes'], ['keep me']], 'declining leaves the sheet alone');

  rt.call('writeOrgChartToSheetFromMenu');
  assert.match(rt.state.alerts.at(-1).prompt, /Org chart written/, 'the menu item reports the outcome');
});

test('org chart and headcount need the directory, say so for an empty one, and report a missing Manager column', () => {
  const rt = newRuntime();
  for (const fn of ['getOrgChart', 'getHeadcountSummary', 'writeOrgChartToSheet', 'getEmployeeExportInfo']) {
    assert.equal(rt.callFromClient(fn).notSetUp, true, fn);
  }
  assert.deepEqual(rt.sheetNames(), ['Sheet1']);
  rt.callFromClient('setupEmployeeDirectory');
  assert.match(rt.callFromClient('getOrgChart').message, /No employee records yet/);
  assert.match(rt.callFromClient('writeOrgChartToSheet').message, /nothing to write/);
  assert.match(rt.callFromClient('getHeadcountSummary').message, /No employee records yet/);
  const headers = HEADERS.map(header => (header === 'Manager' ? 'Boss' : header));
  const noManager = newRuntime({ spreadsheet: { sheets: { [DIRECTORY]: [headers, ['EMP000001', 'Ada', 'Lovelace']] } } });
  const result = noManager.callFromClient('getOrgChart');
  assert.equal(result.success, false);
  assert.match(result.message, /has no "Manager" column/);
});

test('headcount counts status, department and hires per year in the spreadsheet time zone, and reports exits only when recorded', () => {
  const tz = 'Pacific/Auckland';
  const rt = setUp({ timeZone: tz });
  add(rt, { firstName: 'A', lastName: 'One', department: 'Ops', startDate: '2023-01-01', employmentStatus: 'Active' });
  add(rt, { firstName: 'B', lastName: 'Two', department: 'Ops', startDate: '2023-12-31', employmentStatus: 'Terminated' });
  add(rt, { firstName: 'C', lastName: 'Three', department: '', startDate: '2024-06-01', employmentStatus: 'Active' });
  add(rt, { firstName: 'D', lastName: 'Four', department: 'Sales' });
  const summary = rt.callFromClient('getHeadcountSummary');
  assert.equal(summary.totalEmployees, 4);
  assert.deepEqual(summary.byStatus, [{ label: 'Active', count: 3 }, { label: 'Terminated', count: 1 }]);
  assert.deepEqual(summary.byDepartment, [{ label: 'Not recorded', count: 1 }, { label: 'Ops', count: 2 }, { label: 'Sales', count: 1 }]);
  assert.deepEqual(summary.hiresByYear, [{ label: '2023', count: 2 }, { label: '2024', count: 1 }], 'a start date of Jan 1 in Auckland is 2023, not 2022 in UTC');
  assert.equal(summary.missingStartDates, 1);
  assert.equal(summary.turnoverAvailable, false);
  assert.match(summary.turnoverNote, /no leaving-date column/);

  const withExit = newRuntime({ spreadsheet: { sheets: { [DIRECTORY]: [[...HEADERS, 'Exit Date'], ['EMP000001', 'E', 'X', '', '', '', 'Ops', '', '', 'Terminated', '', '', '', '', '', '', '', '', '2025-03-01'], ['EMP000002', 'F', 'Y', '', '', '', 'Ops', '', '', 'Active', '', '', '', '', '', '', '', '', '']] } } });
  const exits = withExit.callFromClient('getHeadcountSummary');
  assert.equal(exits.turnoverAvailable, true);
  assert.deepEqual(exits.exitsByYear, [{ label: '2025', count: 1 }]);
});

test('settings are validated and saved; the placeholder company name and the unused notification email are cleaned up', () => {
  const rt = setUp();
  assert.deepEqual(rt.callFromClient('getSettings'), { companyName: '', hrEmail: '', sendWelcomeEmail: true, autoCreateOnboarding: true });
  const props = rt.state.properties.document;
  props.set('PF_COMPANY_NAME', 'Your Company');
  props.set('PF_NOTIFICATION_EMAIL', 'owner@example.com');
  props.set('PF_SEND_WELCOME_EMAIL', 'false');
  assert.deepEqual(rt.callFromClient('getSettings'), { companyName: '', hrEmail: '', sendWelcomeEmail: false, autoCreateOnboarding: true },
    'the owner version\'s keys are read; its placeholder company name is not used');

  expectError(rt, 'saveSettings', [{ hrEmail: 'hr at acme' }], /HR email: "hr at acme" is not a valid email address/);
  expectError(rt, 'saveSettings', [{ companyName: 'x'.repeat(101) }], /100 characters or fewer/);
  const saved = rt.callFromClient('saveSettings', { companyName: ' Acme ', hrEmail: 'hr@acme.example', sendWelcomeEmail: true, autoCreateOnboarding: 'false' });
  assert.deepEqual(saved.settings, { companyName: 'Acme', hrEmail: 'hr@acme.example', sendWelcomeEmail: true, autoCreateOnboarding: false });
  assert.equal(props.has('PF_NOTIFICATION_EMAIL'), false, 'the notification email, which held the user\'s address and was never used, is removed');
  assert.equal(props.get('PF_SEND_WELCOME_EMAIL'), 'true');
  rt.callFromClient('saveSettings', { companyName: 'Acme Ltd' });
  assert.deepEqual(rt.callFromClient('getSettings'), { companyName: 'Acme Ltd', hrEmail: 'hr@acme.example', sendWelcomeEmail: true, autoCreateOnboarding: false }, 'a partial save keeps the others');
});

test('data written by the owner build keeps working: EMP000001 IDs, templates with empty due dates, an old Settings sheet', () => {
  const rt = newRuntime({ spreadsheet: { sheets: {
    [DIRECTORY]: [HEADERS, ['EMP000007', 'Old', 'Hand', 'old@example.com', '', 'Clerk', 'Ops', '', new Date('2024-01-15T00:00:00Z'), 'Active', '', '', '', '', '', '', '', '']],
    'Onboarding Checklist': [['Task', 'Responsible Party', 'Due Date', 'Status', 'Notes'], ['Send welcome email', 'HR', '', 'Pending', ''], ['Prepare workspace/equipment', 'IT', '', 'Pending', '']],
    'PeopleFlow Settings': [['unused']],
  } } });
  assert.equal(rt.callFromClient('setupEmployeeDirectory').success, true);
  assert.equal(add(rt, { firstName: 'New', lastName: 'Hire' }).employeeId, 'EMP000008', 'numbering continues after the owner build\'s IDs');
  const result = rt.callFromClient('createOnboardingChecklist', 'EMP000007');
  assert.equal(result.success, true);
  assert.deepEqual(rows(rt, result.sheetName).map(row => [row[0], row[2], row[3], row[5]]),
    [['Send welcome email', '', 'Pending', 'EMP000007'], ['Prepare workspace/equipment', '', 'Pending', 'EMP000007']], 'the empty due dates stay empty');
  assert.deepEqual(rt.values('PeopleFlow Settings'), [['unused']], 'an existing Settings sheet is left alone');
});
