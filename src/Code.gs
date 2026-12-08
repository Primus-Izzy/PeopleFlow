/**
 * PeopleFlow - Employee Management System for Google Sheets
 * A comprehensive HR solution for managing employee information, onboarding, and basic HR operations
 * Author: Isreal Oyarinde
 */

const EMPLOYEE_SHEET_NAME = 'Employee Directory';
const ONBOARDING_SHEET_NAME = 'Onboarding Checklist';
const OFFBOARDING_SHEET_NAME = 'Offboarding Checklist';
const ORG_CHART_SHEET_NAME = 'Org Chart';
const REPORT_SHEET_NAME = 'HR Report';
const REPORT_TITLE = 'PeopleFlow HR Report';
const LEGACY_REPORT_TITLE = 'HR Report Generated:';

const EMPLOYEE_HEADERS = [
  'Employee ID', 'First Name', 'Last Name', 'Email', 'Phone',
  'Job Title', 'Department', 'Manager', 'Start Date', 'Employment Status',
  'Office Location', 'Emergency Contact Name', 'Emergency Contact Phone',
  'Birth Date', 'Address', 'Salary', 'Performance Rating', 'Notes'
];
// Column positions (0-based). PeopleFlow reads and writes the directory by position, so keep the column order.
const EMP = {
  ID: 0, FIRST: 1, LAST: 2, EMAIL: 3, PHONE: 4, TITLE: 5, DEPARTMENT: 6, MANAGER: 7, START: 8, STATUS: 9,
  LOCATION: 10, EMERGENCY_NAME: 11, EMERGENCY_PHONE: 12, BIRTH: 13, ADDRESS: 14, SALARY: 15, RATING: 16, NOTES: 17,
};
const EMPLOYMENT_STATUSES = ['Active', 'Inactive', 'On Leave', 'Terminated'];
// Sidebar field -> column for free-text fields and phone numbers (phone numbers are always stored as text).
const TEXT_FIELDS = {
  jobTitle: EMP.TITLE, department: EMP.DEPARTMENT, manager: EMP.MANAGER, officeLocation: EMP.LOCATION,
  emergencyContactName: EMP.EMERGENCY_NAME, address: EMP.ADDRESS, performanceRating: EMP.RATING, notes: EMP.NOTES,
};
const PHONE_FIELDS = { phone: EMP.PHONE, emergencyContactPhone: EMP.EMERGENCY_PHONE };

const CHECKLIST_STATUSES = ['Pending', 'In Progress', 'Completed', 'Not Needed'];
const CHECKLIST_HEADERS = ['Task', 'Responsible Party', 'Due Date', 'Status', 'Notes', 'Employee ID', 'Employee Name', 'Completion Date'];
// Template rows: task, responsible party, due date as days from the start date (onboarding) or from the
// last working day (offboarding; negative = before), status, notes.
const CHECKLISTS = {
  onboarding: {
    templateSheet: ONBOARDING_SHEET_NAME,
    label: 'Onboarding',
    offsetHeader: 'Days From Start',
    baseLabel: 'start date',
    color: '#34a853',
    tasks: [
      ['Send welcome email', 'HR', -7, 'Pending', ''],
      ['Prepare workspace/equipment', 'IT', -3, 'Pending', ''],
      ['Create email account', 'IT', -3, 'Pending', ''],
      ['Setup building access', 'Security', -1, 'Pending', ''],
      ['Schedule orientation meeting', 'HR', 0, 'Pending', ''],
      ['Assign buddy/mentor', 'Manager', 0, 'Pending', ''],
      ['Add to team communications', 'Manager', 0, 'Pending', ''],
      ['Complete tax forms', 'Employee', 1, 'Pending', ''],
      ['Review employee handbook', 'Employee', 5, 'Pending', ''],
      ['Setup direct deposit', 'Payroll', 5, 'Pending', ''],
    ],
  },
  offboarding: {
    templateSheet: OFFBOARDING_SHEET_NAME,
    label: 'Offboarding',
    offsetHeader: 'Days From Last Day',
    baseLabel: 'last working day',
    color: '#ea4335',
    tasks: [
      ['Conduct exit interview', 'HR', -3, 'Pending', ''],
      ['Send farewell announcement', 'Manager', -1, 'Pending', ''],
      ['Disable system access', 'IT', 0, 'Pending', ''],
      ['Collect company equipment', 'IT', 0, 'Pending', ''],
      ['Revoke building access', 'Security', 0, 'Pending', ''],
      ['Process final paycheck', 'Payroll', 0, 'Pending', ''],
      ['Update organizational chart', 'HR', 1, 'Pending', ''],
      ['Remove from team communications', 'Manager', 1, 'Pending', ''],
      ['Handle benefits termination', 'HR', 7, 'Pending', ''],
      ['Archive employee records', 'HR', 7, 'Pending', ''],
    ],
  },
};

// Document properties, with the keys earlier versions already wrote.
const SETTING_KEYS = {
  companyName: 'PF_COMPANY_NAME',
  hrEmail: 'PF_HR_EMAIL',
  sendWelcomeEmail: 'PF_SEND_WELCOME_EMAIL',
  autoCreateOnboarding: 'PF_AUTO_CREATE_ONBOARDING',
};
// Written by earlier versions; it held the user's own email address and nothing ever used it, so saving settings deletes it.
const LEGACY_SETTING_KEYS = ['PF_NOTIFICATION_EMAIL'];
// Highest employee number ever issued (IDs are never reused, even after rows are deleted).
const LAST_ID_KEY = 'PEOPLEFLOW_SEQ_EMP';

// The reporting column the org chart is derived from, and the columns that may hold a recorded leaving date
// (PeopleFlow does not create these; headcount reporting only uses one if the sheet already has it).
const MANAGER_COLUMN = 'Manager';
const EXIT_DATE_COLUMNS = ['Exit Date', 'End Date', 'Termination Date', 'Last Day'];
// Columns an export leaves out unless the user ticks them.
const SENSITIVE_EMPLOYEE_COLUMNS = ['Salary', 'Birth Date', 'Address', 'Emergency Contact Name', 'Emergency Contact Phone', 'Performance Rating'];
const EXPORT_FOLDER_NAME = 'PeopleFlow Exports';

const USER_ERROR = 'PeopleFlowError';
const NOT_SET_UP = 'PeopleFlowNotSetUp';
const DAY_MS = 24 * 60 * 60 * 1000;
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function onInstall(e) {
  onOpen(e);
}

/**
 * Builds the add-on menu. It only adds menu items, so it also works in AuthMode.NONE
 * (add-on installed but not used in this spreadsheet yet).
 */
function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Open PeopleFlow', 'openSidebar')
    .addSeparator()
    .addItem('Initialize Employee Directory', 'initializeEmployeeDirectory')
    .addItem('Setup Onboarding Templates', 'setupOnboardingTemplates')
    .addItem('Generate HR Report', 'generateHRReport')
    .addItem('Write Org Chart to Sheet', 'writeOrgChartToSheetFromMenu')
    .addSeparator()
    .addItem('Settings', 'openSettings')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createTemplateFromFile('Sidebar').evaluate().setTitle('PeopleFlow');
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createTemplateFromFile('Settings').evaluate().setWidth(460).setHeight(540);
  SpreadsheetApp.getUi().showModalDialog(html, 'PeopleFlow Settings');
}

// ---------------------------------------------------------------------------------------------
// Setup
// ---------------------------------------------------------------------------------------------

/** Menu: Initialize Employee Directory. */
function initializeEmployeeDirectory() {
  const result = setupEmployeeDirectory();
  if (result.success) SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EMPLOYEE_SHEET_NAME).activate();
  const ui = SpreadsheetApp.getUi();
  ui.alert('PeopleFlow', result.message, ui.ButtonSet.OK);
}

/**
 * Creates the Employee Directory sheet when it is missing or empty. An existing directory is never
 * changed, except that rows typed without an Employee ID get the next free ID.
 */
function setupEmployeeDirectory() {
  return runAction_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = spreadsheet.getSheetByName(EMPLOYEE_SHEET_NAME);
    if (sheet && sheet.getLastRow() > 0) {
      if (!hasHeader_(sheet, EMPLOYEE_HEADERS[0])) throw foreignSheetError_(EMPLOYEE_SHEET_NAME, EMPLOYEE_HEADERS[0], 'Initialize Employee Directory');
      const assignedIds = assignMissingIds_(readDirectory_(true));
      return {
        success: true,
        created: false,
        assignedIds: assignedIds,
        message: 'The Employee Directory is already set up; your data was not changed.' +
          (assignedIds ? ` Assigned Employee IDs to ${plural_(assignedIds, 'row')} that had none.` : ''),
      };
    }
    if (!sheet) sheet = spreadsheet.insertSheet(EMPLOYEE_SHEET_NAME);
    formatDirectorySheet_(sheet);
    return {
      success: true,
      created: true,
      assignedIds: 0,
      message: 'The Employee Directory sheet is ready. Add employees in the sidebar (Extensions > PeopleFlow > Open PeopleFlow) or type them into the sheet.',
    };
  }, { lock: true });
}

function formatDirectorySheet_(sheet) {
  const width = EMPLOYEE_HEADERS.length;
  ensureWidth_(sheet, width);
  ensureHeight_(sheet, 2);
  sheet.getRange(1, 1, 1, width).setValues([EMPLOYEE_HEADERS]).setFontWeight('bold').setBackground('#4285f4').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
  const rows = sheet.getMaxRows() - 1;
  [EMP.START, EMP.BIRTH].forEach(column => sheet.getRange(2, column + 1, rows, 1).setNumberFormat('yyyy-mm-dd'));
  sheet.getRange(2, EMP.SALARY + 1, rows, 1).setNumberFormat('#,##0.00');
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(EMPLOYMENT_STATUSES, true).setAllowInvalid(false).build();
  sheet.getRange(2, EMP.STATUS + 1, rows, 1).setDataValidation(rule);
  sheet.autoResizeColumns(1, width);
}

/** Rows typed straight into the directory without an Employee ID get the next free ID. */
function assignMissingIds_(directory) {
  const ids = directory.rows.map(entry => entry.id);
  directory.blankIdRows.forEach(rowNumber => {
    const id = nextEmployeeId_(ids);
    ids.push(id);
    directory.sheet.getRange(rowNumber, EMP.ID + 1).setValue(id);
  });
  return directory.blankIdRows.length;
}

/** Menu: Setup Onboarding Templates. */
function setupOnboardingTemplates() {
  const result = setupChecklistTemplates();
  if (result.success && result.created.length) {
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(result.created[0]).activate();
  }
  const ui = SpreadsheetApp.getUi();
  ui.alert('PeopleFlow', result.message, ui.ButtonSet.OK);
}

/** Creates the onboarding and offboarding template sheets that are missing. Existing templates are not changed. */
function setupChecklistTemplates() {
  return runAction_(() => {
    const created = ensureTemplates_();
    return {
      success: true,
      created: created,
      message: created.length
        ? `Created the ${listText_(created)} template${created.length > 1 ? 's' : ''}. Edit the tasks, responsible parties and day offsets to match your process; ` +
          'every new checklist is copied from them.'
        : 'The onboarding and offboarding templates already exist; they were not changed.',
    };
  }, { lock: true });
}

function ensureTemplates_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const kinds = Object.keys(CHECKLISTS);
  kinds.forEach(kind => {
    const sheet = spreadsheet.getSheetByName(CHECKLISTS[kind].templateSheet);
    if (sheet && sheet.getLastRow() > 0 && !hasHeader_(sheet, 'Task')) {
      throw foreignSheetError_(CHECKLISTS[kind].templateSheet, 'Task', 'Setup Onboarding Templates');
    }
  });
  const created = [];
  kinds.forEach(kind => {
    const spec = CHECKLISTS[kind];
    let sheet = spreadsheet.getSheetByName(spec.templateSheet);
    if (sheet && sheet.getLastRow() > 0) return;
    if (!sheet) sheet = spreadsheet.insertSheet(spec.templateSheet);
    const headers = ['Task', 'Responsible Party', spec.offsetHeader, 'Status', 'Notes'];
    ensureWidth_(sheet, headers.length);
    ensureHeight_(sheet, spec.tasks.length + 1);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground(spec.color).setFontColor('#ffffff');
    sheet.getRange(2, 1, spec.tasks.length, headers.length).setValues(spec.tasks);
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
    created.push(spec.templateSheet);
  });
  return created;
}

// ---------------------------------------------------------------------------------------------
// Directory (plain data only: google.script.run turns Dates into null)
// ---------------------------------------------------------------------------------------------

/** The directory list for the sidebar: contact and job details only (no salary, birth date or address). */
function getEmployees() {
  return runAction_(() => {
    const directory = readDirectory_(true);
    const timeZone = spreadsheetTimeZone_();
    const employees = directory.rows.map(entry => toEmployeeSummary_(entry, timeZone));
    return {
      success: true,
      employees: employees,
      departments: uniqueSorted_(employees.map(employee => employee.department)),
      managers: uniqueSorted_(employees.filter(employee => employee.status !== 'Terminated').map(employee => employee.name)),
      stats: statusCounts_(employees),
      settings: getSettings(),
      missingIds: directory.blankIdRows.length,
      duplicateIds: directory.duplicateIds,
    };
  });
}

/** One employee's full record, for the edit form. */
function getEmployee(employeeId) {
  return runAction_(() => {
    const directory = readDirectory_(true);
    return { success: true, employee: toEmployee_(findEmployeeEntry_(directory, employeeId), spreadsheetTimeZone_()) };
  });
}

/**
 * Adds an employee. Options in employeeData: createOnboarding (create their onboarding checklist) and
 * sendWelcomeEmail (email them a welcome message, when they have an address); both default to the settings.
 * The result says whether the email went out: welcomeEmailSent, and welcomeEmailReason when it did not.
 */
function addEmployee(employeeData) {
  return runAction_(() => {
    const input = employeeData || {};
    const directory = readDirectory_(true);
    const timeZone = spreadsheetTimeZone_();
    const row = employeeRow_(input, null, directory, timeZone, '');
    row[EMP.ID] = nextEmployeeId_(directory.rows.map(entry => entry.id));
    appendRows_(directory.sheet, [row]);

    const employee = toEmployee_({ id: row[EMP.ID], values: row.map(displayValue_) }, timeZone);
    const result = { success: true, employeeId: row[EMP.ID], message: `${employee.name} was added as ${row[EMP.ID]}.` };
    const settings = getSettings();
    if (input.createOnboarding === undefined ? settings.autoCreateOnboarding : toBoolean_(input.createOnboarding)) {
      try {
        const checklist = createChecklist_('onboarding', row[EMP.ID], null);
        result.checklistSheet = checklist.sheetName;
        result.message += ` ${checklist.message}`;
      } catch (error) {
        if (!error || error.name !== USER_ERROR) throw error;
        result.message += ` The onboarding checklist was not created: ${error.message}`;
      }
    }
    result.welcomeEmailSent = false;
    if (input.sendWelcomeEmail === undefined ? settings.sendWelcomeEmail : toBoolean_(input.sendWelcomeEmail)) {
      if (!employee.email) {
        result.welcomeEmailReason = 'no email address was entered';
      } else {
        const sent = sendWelcomeEmail_(employee, settings);
        result.welcomeEmailSent = sent.sent;
        result.welcomeEmailReason = sent.reason;
      }
      result.message += result.welcomeEmailSent
        ? ` Welcome email sent to ${employee.email}.`
        : ` Welcome email not sent (${result.welcomeEmailReason}).`;
    }
    return result;
  }, { lock: true });
}

/** Saves the fields that are sent (empty values clear a field); fields that are not sent keep their value. */
function updateEmployee(employeeId, employeeData) {
  return runAction_(() => {
    const directory = readDirectory_(true);
    const entry = findEmployeeEntry_(directory, employeeId);
    const row = employeeRow_(employeeData || {}, entry.values, directory, spreadsheetTimeZone_(), entry.id);
    writeChangedCells_(directory.sheet, entry.rowNumber, entry.values, row);
    const name = fullName_(displayText_(row[EMP.FIRST]), displayText_(row[EMP.LAST])) || entry.id;
    return { success: true, employeeId: entry.id, message: `${name} (${entry.id}) was updated.` };
  }, { lock: true });
}

function deleteEmployee(employeeId) {
  return runAction_(() => {
    const directory = readDirectory_(true);
    const entry = findEmployeeEntry_(directory, employeeId);
    const name = employeeName_(entry);
    directory.sheet.deleteRow(entry.rowNumber);
    return { success: true, message: `${name} (${entry.id}) was deleted from the Employee Directory. Their checklist sheets, if any, were kept.` };
  }, { lock: true });
}

/** Builds a directory row from sidebar input. currentRow is null for a new employee. */
function employeeRow_(input, currentRow, directory, timeZone, currentId) {
  const isNew = !currentRow;
  const row = isNew ? EMPLOYEE_HEADERS.map(() => '') : currentRow.slice();
  const has = field => input[field] !== undefined && input[field] !== null;
  if (isNew || has('firstName')) row[EMP.FIRST] = asText_(requireText_(input.firstName, 'First name'));
  if (isNew || has('lastName')) row[EMP.LAST] = asText_(requireText_(input.lastName, 'Last name'));
  if (has('email')) {
    const email = optionalEmail_(input.email, 'Email');
    const clash = email && directory.rows.filter(entry => !sameId_(entry.id, currentId) &&
      cellText_(entry.values[EMP.EMAIL]).toLowerCase() === email.toLowerCase())[0];
    if (clash) throw userError_(`${email} is already used by ${employeeName_(clash)} (${clash.id}).`);
    row[EMP.EMAIL] = email;
  }
  Object.keys(TEXT_FIELDS).forEach(field => {
    if (has(field)) row[TEXT_FIELDS[field]] = asText_(input[field]);
  });
  Object.keys(PHONE_FIELDS).forEach(field => {
    if (has(field)) row[PHONE_FIELDS[field]] = asPhone_(input[field]);
  });
  if (has('startDate')) row[EMP.START] = optionalDate_(input.startDate, 'Start date', timeZone);
  if (has('birthDate')) {
    const birth = parseDayInput_(input.birthDate, 'Birth date', timeZone);
    if (birth && birth.day > todayNumber_(timeZone)) throw userError_('Birth date cannot be in the future.');
    row[EMP.BIRTH] = birth ? birth.date : '';
  }
  if (isNew || has('employmentStatus')) {
    row[EMP.STATUS] = choice_(input.employmentStatus, EMPLOYMENT_STATUSES, 'Employment status', 'Active', isNew ? '' : currentRow[EMP.STATUS]);
  }
  if (has('salary')) row[EMP.SALARY] = blank_(input.salary) ? '' : numberInRange_(input.salary, 'Salary', 0, Infinity);
  return row;
}

// ---------------------------------------------------------------------------------------------
// Onboarding and offboarding checklists
// ---------------------------------------------------------------------------------------------

/** Copies the onboarding template into a checklist sheet for the employee; due dates count from their start date. */
function createOnboardingChecklist(employeeId) {
  return runAction_(() => createChecklist_('onboarding', employeeId, null), { lock: true });
}

/** Copies the offboarding template into a checklist sheet; due dates count from the last working day (YYYY-MM-DD, optional). */
function createOffboardingChecklist(employeeId, lastWorkingDay) {
  return runAction_(() => createChecklist_('offboarding', employeeId, lastWorkingDay), { lock: true });
}

/** Opens (activates) the onboarding or offboarding template sheet, creating the templates when missing. */
function openChecklistTemplate(kind) {
  return runAction_(() => {
    const spec = CHECKLISTS[kind];
    if (!spec) throw userError_('Choose the onboarding or the offboarding template.');
    ensureTemplates_();
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(spec.templateSheet).activate();
    return { success: true, message: `Opened the "${spec.templateSheet}" sheet. Edit its tasks; new checklists are copied from it.` };
  }, { lock: true });
}

function createChecklist_(kind, employeeId, baseDateInput) {
  const spec = CHECKLISTS[kind];
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const timeZone = spreadsheetTimeZone_();
  const directory = readDirectory_(true);
  const entry = findEmployeeEntry_(directory, employeeId);
  const employee = toEmployee_(entry, timeZone);
  const base = kind === 'onboarding'
    ? (employee.startDate ? parseDayInput_(employee.startDate, 'Start date', timeZone) : null)
    : parseDayInput_(baseDateInput, 'Last working day', timeZone);

  ensureTemplates_();
  const tasks = readTemplateTasks_(spreadsheet.getSheetByName(spec.templateSheet));
  if (!tasks.length) throw userError_(`The "${spec.templateSheet}" template has no tasks. Add one task per row below its header, then try again.`);

  const sheetName = checklistSheetName_(spec.label, employee.name, entry.id);
  const existing = spreadsheet.getSheetByName(sheetName);
  if (existing) {
    existing.activate();
    return {
      success: true,
      existed: true,
      sheetName: sheetName,
      message: `An ${spec.label.toLowerCase()} checklist for ${employee.name} already exists; opened the "${sheetName}" sheet (it was not changed).`,
    };
  }

  const rows = tasks.map(task => [
    asText_(task.task), asText_(task.responsible), dueDate_(task.due, base, timeZone), task.status || 'Pending',
    asText_(task.notes), entry.id, asText_(employee.name), '',
  ]);
  const sheet = spreadsheet.insertSheet(sheetName);
  ensureWidth_(sheet, CHECKLIST_HEADERS.length);
  ensureHeight_(sheet, rows.length + 1);
  sheet.getRange(1, 1, 1, CHECKLIST_HEADERS.length).setValues([CHECKLIST_HEADERS])
    .setFontWeight('bold').setBackground(spec.color).setFontColor('#ffffff');
  sheet.getRange(2, 1, rows.length, CHECKLIST_HEADERS.length).setValues(rows);
  sheet.getRange(2, 3, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 8, rows.length, 1).setNumberFormat('yyyy-mm-dd');
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(CHECKLIST_STATUSES, true).setAllowInvalid(true).build();
  sheet.getRange(2, 4, rows.length, 1).setDataValidation(rule);
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, CHECKLIST_HEADERS.length);
  sheet.activate();
  return {
    success: true,
    sheetName: sheetName,
    taskCount: rows.length,
    message: `${spec.label} checklist created for ${employee.name}: ${plural_(rows.length, 'task')} in the "${sheetName}" sheet` +
      (base
        ? `, with due dates counted from the ${spec.baseLabel} (${formatDayText_(base.key)}).`
        : `. Due dates are empty because no ${spec.baseLabel} was ${kind === 'onboarding' ? 'entered for this employee' : 'given'}.`),
  };
}

function readTemplateTasks_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return readBlock_(sheet, 2, lastRow - 1, 5)
    .map(values => ({
      task: cellText_(values[0]),
      responsible: cellText_(values[1]),
      due: values[2],
      status: canonical_(cellText_(values[3]), CHECKLIST_STATUSES),
      notes: cellText_(values[4]),
    }))
    .filter(task => task.task);
}

/** A template due value: a number of days from the base date, a fixed date, or text. */
function dueDate_(templateValue, base, timeZone) {
  if (isDate_(templateValue)) return templateValue;
  const days = typeof templateValue === 'number' ? templateValue : numberCell_(templateValue);
  if (days !== null && Math.floor(days) === days) return base ? dateFromDayNumber_(base.day + days, timeZone) : '';
  return asText_(cellText_(templateValue));
}

function checklistSheetName_(label, name, id) {
  const suffix = ` (${id})`;
  const prefix = `${label} - `;
  const cleanName = String(name || '').replace(/[\r\n\t]/g, ' ').trim();
  return prefix + cleanName.slice(0, 100 - prefix.length - suffix.length) + suffix;
}

// ---------------------------------------------------------------------------------------------
// Welcome email: sent with MailApp from the account of the person using the spreadsheet, when an
// employee is added (if the setting is on) or when the user clicks Send Welcome Email.
// ---------------------------------------------------------------------------------------------

/** Sidebar: sends the welcome email to an employee again. */
function resendWelcomeEmail(employeeId) {
  return runAction_(() => {
    const directory = readDirectory_(true);
    const employee = toEmployee_(findEmployeeEntry_(directory, employeeId), spreadsheetTimeZone_());
    if (!employee.email) throw userError_(`${employee.name} has no email address. Add one in the directory first.`);
    const sent = sendWelcomeEmail_(employee, getSettings());
    if (!sent.sent) throw userError_(`The welcome email was not sent (${sent.reason}).`);
    return { success: true, message: `Welcome email sent to ${employee.email}.` };
  });
}

/** Sends the welcome email. Returns { sent, reason }: never reports a send that did not happen. */
function sendWelcomeEmail_(employee, settings) {
  const recipient = String(employee.email || '').trim();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(recipient)) return { sent: false, reason: 'no valid email address' };
  try {
    if (MailApp.getRemainingDailyQuota() < 1) return { sent: false, reason: 'daily email quota exhausted' };
    const message = welcomeEmail_(employee, settings);
    const options = {};
    if (settings.hrEmail) options.replyTo = settings.hrEmail;
    if (settings.companyName) options.name = `${settings.companyName} HR`;
    MailApp.sendEmail(recipient, message.subject, message.body, options);
    return { sent: true, reason: '' };
  } catch (error) {
    console.error(`PeopleFlow could not send the welcome email: ${error && error.message}`);
    return { sent: false, reason: error && error.message ? error.message : String(error) };
  }
}

function welcomeEmail_(employee, settings) {
  const noBreaks = text => String(text || '').replace(/[\r\n]+/g, ' ').trim();
  const team = noBreaks(settings.companyName) || 'the team';
  const firstName = noBreaks(employee.firstName || employee.name);
  const subject = `Welcome to ${team}, ${firstName}!`;
  const role = employee.jobTitle ? ` as ${employee.jobTitle}` : '';
  const upcoming = employee.startDate && dayNumber_(employee.startDate) >= todayNumber_(spreadsheetTimeZone_());
  const start = upcoming ? `, starting ${formatDayText_(employee.startDate)}` : '';
  const body = [
    `Dear ${firstName},`,
    '',
    `Welcome to ${team}! We're excited to have you join us${role}${start}.`,
    '',
    `Your onboarding will begin shortly, and ${employee.manager || 'your manager'} will be in touch with the next steps.`,
    '',
    `If you have any questions, please contact HR${settings.hrEmail ? ` at ${settings.hrEmail}` : ''}.`,
    '',
    'Best regards,',
    settings.companyName ? `${noBreaks(settings.companyName)} HR Team` : 'HR Team',
  ].join('\n');
  return { subject: subject, body: body };
}

// ---------------------------------------------------------------------------------------------
// Reports and export
// ---------------------------------------------------------------------------------------------

/** Headcount by department and status, tenure and upcoming starts, for the sidebar's Reports tab. */
function getDirectoryStats() {
  return runAction_(() => {
    const directory = readDirectory_(true);
    return Object.assign({ success: true }, directoryStats_(directory, spreadsheetTimeZone_()));
  });
}

/** Menu: Generate HR Report. */
function generateHRReport() {
  const result = createHRReport();
  if (result.success) {
    SpreadsheetApp.getActiveSpreadsheet().toast(result.message, 'PeopleFlow', 5);
  } else {
    const ui = SpreadsheetApp.getUi();
    ui.alert('PeopleFlow', result.message, ui.ButtonSet.OK);
  }
}

/** Rebuilds the "HR Report" sheet: summary, departments, employment status, tenure and upcoming starts. */
function createHRReport() {
  return runAction_(() => {
    const directory = readDirectory_(true);
    if (!directory.rows.length) throw userError_('The Employee Directory has no employees yet, so there is nothing to report.');
    const timeZone = spreadsheetTimeZone_();
    const stats = directoryStats_(directory, timeZone);
    const settings = getSettings();
    const sheet = prepareReportSheet_();
    const rows = [];
    const styles = [];
    const add = (cells, style) => {
      const row = cells.slice(0, 4);
      while (row.length < 4) row.push('');
      rows.push(row);
      if (style) styles.push({ row: rows.length, style: style, columns: Math.max(cells.length, 1) });
    };

    add([REPORT_TITLE], 'title');
    add([`${settings.companyName ? settings.companyName + ' · ' : ''}Generated ${Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd HH:mm')} (${timeZone})`], 'note');
    add([]);
    add(['Summary'], 'section');
    add(['Employees in the directory', stats.total]);
    add(['Current employees (not Terminated)', stats.current]);
    EMPLOYMENT_STATUSES.forEach(status => add([status, stats.statusCounts[status] || 0]));
    add(['Departments', stats.departments.length]);
    add(['Average tenure of current employees (years)', stats.averageTenureYears === null ? 'n/a' : stats.averageTenureYears]);
    add(['Starting in the next 30 days', stats.startingSoon.length]);
    add([]);
    add(['Department Breakdown (current employees)'], 'section');
    add(['Department', 'Employees', '% of current'], 'header');
    stats.departments.forEach(item => add([item.name, item.count, stats.current ? Math.round(item.count / stats.current * 1000) / 10 : 0]));
    add([]);
    add(['Employment Status (all employees)'], 'section');
    add(['Status', 'Employees'], 'header');
    stats.statuses.forEach(item => add([item.name, item.count]));
    add([]);
    add(['Tenure (current employees)'], 'section');
    add(['Tenure', 'Employees'], 'header');
    stats.tenure.forEach(item => add([item.name, item.count]));
    add([]);
    add(['Starting in the Next 30 Days'], 'section');
    add(['Employee', 'Job Title', 'Department', 'Start Date'], 'header');
    stats.startingSoon.forEach(item => add([item.name, item.jobTitle, item.department, item.startDate]));
    if (!stats.startingSoon.length) add(['Nobody starts in the next 30 days.'], 'empty');

    ensureHeight_(sheet, rows.length);
    sheet.getRange(1, 1, rows.length, 4).setValues(rows.map(row => row.map(value => (typeof value === 'string' ? asText_(value) : value))));
    styles.forEach(item => {
      if (item.style === 'title') sheet.getRange(item.row, 1).setFontSize(16).setFontWeight('bold');
      else if (item.style === 'note' || item.style === 'empty') sheet.getRange(item.row, 1).setFontColor('#5f6368').setFontStyle('italic');
      else if (item.style === 'section') sheet.getRange(item.row, 1, 1, 4).setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
      else if (item.style === 'header') sheet.getRange(item.row, 1, 1, item.columns).setFontWeight('bold').setBackground('#e8f0fe');
    });
    sheet.setColumnWidth(1, 300);
    sheet.autoResizeColumns(2, 3);
    sheet.activate();
    return { success: true, sheetName: REPORT_SHEET_NAME, message: 'The HR Report sheet was updated.' };
  }, { lock: true });
}

function prepareReportSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(REPORT_SHEET_NAME);
  if (!sheet) return spreadsheet.insertSheet(REPORT_SHEET_NAME);
  const title = sheet.getLastRow() > 0 ? cellText_(sheet.getRange(1, 1).getValue()) : '';
  if (title && title !== REPORT_TITLE && title !== LEGACY_REPORT_TITLE) {
    throw userError_(`A sheet named "${REPORT_SHEET_NAME}" already exists and was not created by PeopleFlow. Rename it, then generate the report again.`);
  }
  sheet.clear();
  return sheet;
}

function directoryStats_(directory, timeZone) {
  const employees = directory.rows.map(entry => toEmployee_(entry, timeZone));
  const today = todayNumber_(timeZone);
  const todayKey = dayKeyFromNumber_(today);
  const current = employees.filter(employee => employee.status !== 'Terminated');

  const departments = countBy_(current, employee => employee.department || '(No department)');
  const statusCounts = {};
  employees.forEach(employee => (statusCounts[employee.status] = (statusCounts[employee.status] || 0) + 1));
  const statuses = EMPLOYMENT_STATUSES.filter(status => statusCounts[status])
    .concat(Object.keys(statusCounts).filter(status => EMPLOYMENT_STATUSES.indexOf(status) < 0).sort())
    .map(status => ({ name: status, count: statusCounts[status] }));

  const buckets = ['< 1 year', '1-3 years', '3-5 years', '5+ years', 'Not started yet', 'No start date'];
  const tenureCounts = {};
  const tenureYears = [];
  current.forEach(employee => {
    let bucket = 'No start date';
    if (employee.startDate && dayNumber_(employee.startDate) > today) {
      bucket = 'Not started yet';
    } else if (employee.startDate) {
      const years = fullYears_(employee.startDate, todayKey);
      tenureYears.push((today - dayNumber_(employee.startDate)) / 365.25);
      bucket = years < 1 ? '< 1 year' : years < 3 ? '1-3 years' : years < 5 ? '3-5 years' : '5+ years';
    }
    tenureCounts[bucket] = (tenureCounts[bucket] || 0) + 1;
  });

  const startingSoon = current
    .filter(employee => employee.startDate && dayNumber_(employee.startDate) > today && dayNumber_(employee.startDate) <= today + 30)
    .sort((a, b) => a.startDate.localeCompare(b.startDate))
    .map(employee => ({ employeeId: employee.employeeId, name: employee.name, jobTitle: employee.jobTitle, department: employee.department, startDate: employee.startDate }));

  return {
    total: employees.length,
    current: current.length,
    statusCounts: statusCounts,
    departments: departments,
    statuses: statuses,
    tenure: buckets.filter(bucket => tenureCounts[bucket]).map(bucket => ({ name: bucket, count: tenureCounts[bucket] })),
    averageTenureYears: tenureYears.length ? Math.round(tenureYears.reduce((sum, years) => sum + years, 0) / tenureYears.length * 10) / 10 : null,
    startingSoon: startingSoon,
  };
}

/**
 * Sidebar: the columns available for export, with the sensitive ones flagged, so the user can choose
 * before anything leaves the sheet.
 */
function getEmployeeExportInfo() {
  return runAction_(() => {
    const directory = readDirectory_(true);
    if (!directory.rows.length) throw userError_('The Employee Directory has no employees to export yet.');
    const lastColumn = directory.sheet.getLastColumn();
    const headers = directory.sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(cellText_);
    return {
      success: true,
      headers: headers,
      sensitiveHeaders: headers.filter(header => SENSITIVE_EMPLOYEE_COLUMNS.indexOf(header) !== -1),
      employeeCount: directory.rows.length,
    };
  });
}

/**
 * Sidebar: exports the chosen columns of the directory to a CSV file in the "PeopleFlow Exports" folder
 * of the user's Drive (a folder PeopleFlow creates; the file is set to private).
 * options: { confirmed: true, excludeColumns: [header names] }. Without confirmed the call only returns
 * what would be exported. A dialog then names every sensitive column that is still included.
 */
function exportEmployeeData(options) {
  return runAction_(() => {
    const settings = options || {};
    const info = getEmployeeExportInfo();
    if (!info.success) return info;
    const excluded = Array.isArray(settings.excludeColumns) ? settings.excludeColumns.map(String) : [];
    const included = [];
    info.headers.forEach((header, index) => {
      if (excluded.indexOf(header) === -1) included.push(index);
    });
    if (!included.length) throw userError_('Every column was excluded, so there is nothing to export.');
    const includedSensitive = included.map(index => info.headers[index]).filter(header => info.sensitiveHeaders.indexOf(header) !== -1);
    if (!toBoolean_(settings.confirmed)) {
      return {
        success: false,
        requiresConfirmation: true,
        headers: info.headers,
        sensitiveHeaders: info.sensitiveHeaders,
        includedSensitive: includedSensitive,
        employeeCount: info.employeeCount,
        message: 'Review which columns will be exported before continuing.',
      };
    }

    const ui = getUiSafe_();
    if (!ui) throw userError_('The export needs your confirmation in the spreadsheet, and no window is available to ask in.');
    const answer = ui.alert(
      'Confirm employee data export',
      `This creates a CSV file in your Google Drive containing ${plural_(info.employeeCount, 'employee record')}.\n\n` +
      (includedSensitive.length
        ? `It WILL include these personal fields:\n  ${includedSensitive.join('\n  ')}\n\n`
        : 'No sensitive personal fields are included.\n\n') +
      'The file is created private to you, but anyone you later share it with gets everything in it.\n\nExport now?',
      ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return { success: false, cancelled: true, message: 'Export cancelled. No file was created.' };

    const directory = readDirectory_(true);
    const timeZone = spreadsheetTimeZone_();
    const data = directory.sheet.getRange(1, 1, directory.sheet.getLastRow(), info.headers.length).getValues();
    const csv = data.map(row => included.map(index => csvCell_(row[index], timeZone)).join(',')).join('\n');
    const fileName = `employee_data_${Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd')}.csv`;
    const file = getExportFolder_().createFile(Utilities.newBlob(csv, 'text/csv', fileName));
    // A file full of personal data must not rely on Drive's defaults.
    let sharingNote = 'The file is private to you.';
    try {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    } catch (error) {
      sharingNote = `WARNING: the file was created but its sharing could not be set to private (${error && error.message}). Check it in Drive before sharing.`;
    }
    return {
      success: true,
      message: `Exported ${plural_(info.employeeCount, 'employee')} to "${EXPORT_FOLDER_NAME}" in your Drive. ${sharingNote}`,
      fileUrl: file.getUrl(),
      fileName: file.getName(),
      excludedColumns: excluded,
      includedSensitive: includedSensitive,
    };
  });
}

/** The "PeopleFlow Exports" folder (created when missing). */
function getExportFolder_() {
  const existing = DriveApp.getFoldersByName(EXPORT_FOLDER_NAME);
  return existing.hasNext() ? existing.next() : DriveApp.createFolder(EXPORT_FOLDER_NAME);
}

/** One CSV field: dates as yyyy-MM-dd in the spreadsheet's time zone, everything quoted. */
function csvCell_(value, timeZone) {
  const text = isDate_(value) ? Utilities.formatDate(value, timeZone, 'yyyy-MM-dd') : (value === null || value === undefined ? '' : String(value));
  return `"${text.replace(/"/g, '""')}"`;
}

// ---------------------------------------------------------------------------------------------
// Org chart and headcount (derived from the Employee Directory)
// ---------------------------------------------------------------------------------------------

/**
 * Normalises a name, ID or email so a free-text Manager entry can be matched
 * against the directory without being case- or spacing-sensitive.
 * @param {*} value - The raw cell value.
 * @return {string} A lookup key, or '' when there is nothing to match on.
 */
function normalizeOrgKey_(value) {
  return String(value == null ? '' : value).trim().replace(/\s+/g, ' ').toLowerCase();
}

/**
 * The shape getOrgChart() always returns, so callers never have to test for
 * missing arrays before rendering.
 * @return {Object} An empty org chart model.
 */
function emptyOrgChart_() {
  return {
    managerColumn: MANAGER_COLUMN,
    totalEmployees: 0,
    tree: [],
    unplaced: [],
    cycles: [],
    rootCount: 0,
    placedCount: 0,
    unplacedCount: 0,
    orphanCount: 0,
    ambiguousCount: 0,
    cycleCount: 0,
    cycleMemberCount: 0
  };
}

/**
 * Turns one batched read of the Employee Directory into a reporting hierarchy.
 *
 * The messy cases are reported rather than hidden:
 *   - an employee whose Manager is not in the directory is listed as unplaced
 *     with the reason, never silently promoted to a root;
 *   - a Manager entry matching more than one employee is flagged as ambiguous
 *     instead of being attached to an arbitrary one;
 *   - reporting cycles are detected iteratively, named in full, and broken at
 *     their entry point so the walk terminates and nobody disappears;
 *   - multiple roots are normal and all of them are returned.
 *
 * Every employee row ends up in exactly one of tree[] or unplaced[], so
 * placedCount + unplacedCount always equals totalEmployees.
 *
 * @param {Array[]} values - The full sheet values, header row first.
 * @return {Object} The org chart model.
 */
function orgChartFromValues_(values) {
  const result = emptyOrgChart_();

  if (!values || values.length <= 1) {
    return result;
  }

  const headers = values[0].map(String);
  const managerIndex = headers.indexOf(MANAGER_COLUMN);

  if (managerIndex === -1) {
    result.managerColumnMissing = true;
    return result;
  }

  const idIndex = headers.indexOf('Employee ID');
  const firstNameIndex = headers.indexOf('First Name');
  const lastNameIndex = headers.indexOf('Last Name');
  const emailIndex = headers.indexOf('Email');
  const titleIndex = headers.indexOf('Job Title');
  const departmentIndex = headers.indexOf('Department');
  const statusIndex = headers.indexOf('Employment Status');

  const cell = function(row, index) {
    if (index === -1) return '';
    return String(row[index] == null ? '' : row[index]).trim();
  };

  const nodes = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const employeeId = cell(row, idIndex);
    const name = (cell(row, firstNameIndex) + ' ' + cell(row, lastNameIndex)).trim();
    const email = cell(row, emailIndex);

    if (!employeeId && !name && !email) {
      continue;
    }

    nodes.push({
      employeeId: employeeId,
      email: email,
      name: name || employeeId || email,
      jobTitle: cell(row, titleIndex),
      department: cell(row, departmentIndex),
      status: cell(row, statusIndex),
      managerName: cell(row, managerIndex),
      parent: -1,
      children: [],
      depth: 0,
      totalReports: 0,
      inCycle: false,
      rootReason: ''
    });
  }

  result.totalEmployees = nodes.length;
  if (nodes.length === 0) {
    return result;
  }

  // Build the lookup once. The '#' prefix keeps sheet values from colliding
  // with inherited Object properties such as "constructor".
  const lookup = {};
  const addKey = function(key, index) {
    if (!key) return;
    const mapKey = '#' + key;
    if (!lookup[mapKey]) lookup[mapKey] = [];
    if (lookup[mapKey].indexOf(index) === -1) lookup[mapKey].push(index);
  };

  nodes.forEach(function(node, index) {
    addKey(normalizeOrgKey_(node.employeeId), index);
    addKey(normalizeOrgKey_(node.name), index);
    addKey(normalizeOrgKey_(node.email), index);
  });

  nodes.forEach(function(node, index) {
    const key = normalizeOrgKey_(node.managerName);
    if (!key) {
      return;
    }

    const matches = lookup['#' + key] || [];
    if (matches.length === 0) {
      node.rootReason = 'Manager "' + node.managerName + '" was not found in the directory';
      result.orphanCount++;
    } else if (matches.length > 1) {
      node.rootReason = 'Manager "' + node.managerName + '" matches ' + matches.length +
        ' employees, so the reporting line is ambiguous';
      result.ambiguousCount++;
    } else {
      node.parent = matches[0];
    }
  });

  // Cycle detection: walk each chain upwards once. 0 = unvisited,
  // 1 = on the chain being walked now, 2 = settled.
  const state = nodes.map(function() { return 0; });
  nodes.forEach(function(node, index) {
    if (state[index] !== 0) return;

    const chain = [];
    let current = index;
    while (current !== -1 && state[current] === 0) {
      state[current] = 1;
      chain.push(current);
      current = nodes[current].parent;
    }

    if (current !== -1 && state[current] === 1) {
      const members = chain.slice(chain.indexOf(current));
      const names = members.map(function(member) { return nodes[member].name; });

      members.forEach(function(member) { nodes[member].inCycle = true; });
      result.cycles.push(names);
      result.cycleMemberCount += members.length;

      // Break the loop at the point the walk re-entered it, so the hierarchy is
      // finite and every member of the cycle stays visible under that entry.
      nodes[current].parent = -1;
      nodes[current].rootReason = 'Reporting cycle: ' + names.join(' -> ') + ' -> ' + names[0];
    }

    chain.forEach(function(member) { state[member] = 2; });
  });

  nodes.forEach(function(node, index) {
    if (node.parent !== -1) {
      nodes[node.parent].children.push(index);
    }
  });

  const byName = function(a, b) {
    return String(nodes[a].name).localeCompare(String(nodes[b].name));
  };
  nodes.forEach(function(node) { node.children.sort(byName); });

  const cleanRoots = [];
  const flaggedRoots = [];
  nodes.forEach(function(node, index) {
    if (node.parent !== -1) return;
    if (node.rootReason) {
      flaggedRoots.push(index);
    } else {
      cleanRoots.push(index);
    }
  });
  cleanRoots.sort(byName);
  flaggedRoots.sort(byName);

  // Pre-order walk with an explicit stack: no recursion, so a long chain cannot
  // blow the stack and a broken cycle cannot loop forever.
  const flatten = function(roots) {
    const order = [];
    const stack = [];
    for (let i = roots.length - 1; i >= 0; i--) {
      stack.push({ index: roots[i], depth: 0 });
    }
    while (stack.length) {
      const item = stack.pop();
      const node = nodes[item.index];
      node.depth = item.depth;
      order.push(item.index);
      for (let i = node.children.length - 1; i >= 0; i--) {
        stack.push({ index: node.children[i], depth: item.depth + 1 });
      }
    }
    return order;
  };

  const treeOrder = flatten(cleanRoots);
  const unplacedOrder = flatten(flaggedRoots);

  // Children always follow their parent in pre-order, so one reverse pass gives
  // every manager the size of the whole team beneath them.
  const subtree = nodes.map(function() { return 0; });
  const accumulate = function(order) {
    for (let i = order.length - 1; i >= 0; i--) {
      const index = order[i];
      const node = nodes[index];
      node.totalReports = subtree[index];
      if (node.parent !== -1) {
        subtree[node.parent] += subtree[index] + 1;
      }
    }
  };
  accumulate(treeOrder);
  accumulate(unplacedOrder);

  const toView = function(index) {
    const node = nodes[index];
    return {
      name: node.name,
      employeeId: node.employeeId,
      jobTitle: node.jobTitle,
      department: node.department,
      status: node.status,
      managerName: node.managerName,
      depth: node.depth,
      directReports: node.children.length,
      totalReports: node.totalReports,
      inCycle: node.inCycle,
      rootReason: node.rootReason
    };
  };

  result.tree = treeOrder.map(toView);
  result.unplaced = unplacedOrder.map(toView);
  result.rootCount = cleanRoots.length;
  result.placedCount = treeOrder.length;
  result.unplacedCount = unplacedOrder.length;
  result.cycleCount = result.cycles.length;

  return result;
}

/**
 * Sidebar: builds the reporting hierarchy from the Manager column of the Employee Directory using a
 * single batched read.
 * @return {Object} { success, tree[], unplaced[], cycles[][], and true counts }
 */
function getOrgChart() {
  return runAction_(() => {
    const directory = readDirectory_(true);
    if (directory.sheet.getLastRow() <= 1) {
      const empty = emptyOrgChart_();
      empty.success = true;
      empty.message = 'No employee records yet. Add employees to the "' + EMPLOYEE_SHEET_NAME +
        '" sheet to see the reporting hierarchy.';
      return empty;
    }
    const model = orgChartFromValues_(directory.sheet.getDataRange().getValues());
    if (model.managerColumnMissing) {
      model.success = false;
      model.message = 'The "' + EMPLOYEE_SHEET_NAME + '" sheet has no "' + MANAGER_COLUMN +
        '" column, so no reporting hierarchy can be derived. Add a "' + MANAGER_COLUMN +
        '" header to the sheet.';
      return model;
    }
    model.success = true;
    if (model.totalEmployees === 0) {
      model.message = 'No employee records yet. Add employees to the "' + EMPLOYEE_SHEET_NAME +
        '" sheet to see the reporting hierarchy.';
    }
    return model;
  });
}

/**
 * Sidebar: writes the reporting hierarchy to the "Org Chart" sheet in one batched write. The sheet is
 * rebuilt from scratch, so when it already holds something the user must confirm first.
 * @return {Object} { success, message } or { success: false, cancelled: true, message }
 */
function writeOrgChartToSheet() {
  return runAction_(() => {
    const model = getOrgChart();
    if (!model.success) return { success: false, notSetUp: model.notSetUp, message: model.message };
    if (model.tree.length === 0 && model.unplaced.length === 0) {
      return { success: false, message: 'There is nothing to write: no employee rows were found in the "' + EMPLOYEE_SHEET_NAME + '" sheet.' };
    }
    const confirmation = confirmReplaceSheet_(ORG_CHART_SHEET_NAME);
    if (!confirmation.proceed) return { success: false, cancelled: true, message: confirmation.message };

    const headers = ['Level', 'Employee', 'Job Title', 'Department', 'Reports To', 'Direct Reports', 'Team Size', 'Data Issue'];
    const rows = [headers];
    const addRow = function(node) {
      rows.push([
        node.depth + 1,
        '    '.repeat(node.depth) + node.name,
        node.jobTitle,
        node.department,
        node.managerName,
        node.directReports,
        node.totalReports,
        node.rootReason || (node.inCycle ? 'Part of a reporting cycle' : ''),
      ].map(sanitizeCellValue_));
    };
    model.tree.forEach(addRow);
    model.unplaced.forEach(addRow);

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = spreadsheet.getSheetByName(ORG_CHART_SHEET_NAME) || spreadsheet.insertSheet(ORG_CHART_SHEET_NAME);
    sheet.clear();
    ensureWidth_(sheet, headers.length);
    ensureHeight_(sheet, rows.length);
    sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1a73e8').setFontColor('white');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);
    return {
      success: true,
      message: 'Org chart written to the "' + ORG_CHART_SHEET_NAME + '" sheet: ' +
        model.placedCount + ' employee(s) placed under ' + model.rootCount + ' root(s), ' +
        model.unplacedCount + ' listed separately because their reporting line could not be resolved.',
    };
  });
}

/**
 * Menu: Write Org Chart to Sheet. writeOrgChartToSheet hands a result object back to google.script.run, so
 * wired straight to a menu item its outcome would go nowhere; this reports it either way.
 */
function writeOrgChartToSheetFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const result = writeOrgChartToSheet();
  if (result && result.cancelled) return; // declining the confirmation is the user's own answer
  ui.alert('Write Org Chart to Sheet', String((result && result.message) || 'Done.'), ui.ButtonSet.OK);
}

/** Asks before a sheet that already holds data is rebuilt. Without a window nothing is erased. */
function confirmReplaceSheet_(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const used = sheet ? sheet.getLastRow() : 0;
  if (used === 0) return { proceed: true, message: '' };
  const ui = getUiSafe_();
  if (!ui) {
    return { proceed: false, message: `Cancelled: the "${sheetName}" sheet already holds data and no window is available to confirm replacing it.` };
  }
  const answer = ui.alert('Existing data will be replaced',
    `The "${sheetName}" sheet has ${plural_(used, 'row')}. Writing the org chart erases it and writes the new chart. This cannot be undone. Continue?`,
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return { proceed: false, message: `Cancelled. The "${sheetName}" sheet was not changed.` };
  return { proceed: true, message: '' };
}

/** The spreadsheet UI, or null when the script runs without one (an execution nobody can answer a dialog in). */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (error) {
    return null;
  }
}

/**
 * Stops text that starts with = + - or @ (leading spaces ignored) from becoming a formula when written to a
 * cell: a leading apostrophe stores it as text. Plain numbers are left alone.
 */
function sanitizeCellValue_(value) {
  if (typeof value !== 'string') return value;
  if (/^[+-]?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(value.trim())) return value;
  if (/^\s*[=+\-@]/.test(value)) return "'" + value;
  return value;
}

/**
 * Reads a calendar year out of a date cell that may hold a real Date or text.
 * @param {*} value - The raw cell value.
 * @return {?number} The year, or null when the cell holds no usable date.
 */
function recordedYear_(value) {
  if (value === null || value === undefined || value === '') return null;
  if (isDate_(value)) return Number(Utilities.formatDate(value, spreadsheetTimeZone_(), 'yyyy'));
  const text = String(value).trim();
  const iso = /^(\d{4})-\d{2}-\d{2}/.exec(text);
  if (iso) return Number(iso[1]);
  const parsed = new Date(text);
  return isNaN(parsed.getTime()) ? null : parsed.getUTCFullYear();
}

/**
 * Turns a count map into a sorted array the sidebar can render directly.
 * @param {Object} counts - label to count.
 * @param {boolean} numericLabels - Sort labels as numbers rather than text.
 * @return {Object[]} [{ label, count }]
 */
function countsToList_(counts, numericLabels) {
  return Object.keys(counts)
    .sort(function(a, b) {
      if (numericLabels) return Number(a) - Number(b);
      return a.localeCompare(b);
    })
    .map(function(label) {
      return { label: label, count: counts[label] };
    });
}

/**
 * Summarises headcount from what the directory actually records: current
 * employment status, department split, and hires per calendar year taken from
 * the Start Date column.
 *
 * Turnover is only reported when the sheet already carries a leaving-date
 * column. When it does not, the summary says so instead of estimating.
 *
 * @return {Object} { success, totalEmployees, byStatus[], byDepartment[],
 *                    hiresByYear[], turnoverAvailable, turnoverNote }
 */
function getHeadcountSummary() {
  return runAction_(() => {
    const sheet = readDirectory_(true).sheet;
    const summary = {
      success: true,
      totalEmployees: 0,
      byStatus: [],
      byDepartment: [],
      hiresByYear: [],
      exitsByYear: [],
      missingStartDates: 0,
      hireDatesAvailable: false,
      turnoverAvailable: false,
      turnoverNote: '',
      message: ''
    };

    if (sheet.getLastRow() <= 1) {
      summary.message = 'No employee records yet. Add employees to the "' + EMPLOYEE_SHEET_NAME +
        '" sheet to see headcount figures.';
      summary.turnoverNote = 'Turnover needs recorded leaving dates, and there are no employee rows yet.';
      return summary;
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(String);
    const statusIndex = headers.indexOf('Employment Status');
    const departmentIndex = headers.indexOf('Department');
    const startDateIndex = headers.indexOf('Start Date');

    let exitDateColumn = '';
    let exitDateIndex = -1;
    for (let i = 0; i < EXIT_DATE_COLUMNS.length; i++) {
      const candidate = headers.indexOf(EXIT_DATE_COLUMNS[i]);
      if (candidate !== -1) {
        exitDateColumn = EXIT_DATE_COLUMNS[i];
        exitDateIndex = candidate;
        break;
      }
    }

    const statusCounts = {};
    const departmentCounts = {};
    const hireYears = {};
    const exitYears = {};

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const hasContent = row.some(function(value) {
        return String(value == null ? '' : value).trim() !== '';
      });
      if (!hasContent) continue;

      summary.totalEmployees++;

      const status = statusIndex === -1 ? '' : String(row[statusIndex] || '').trim();
      statusCounts[status || 'Not recorded'] = (statusCounts[status || 'Not recorded'] || 0) + 1;

      const department = departmentIndex === -1 ? '' : String(row[departmentIndex] || '').trim();
      departmentCounts[department || 'Not recorded'] = (departmentCounts[department || 'Not recorded'] || 0) + 1;

      const hireYear = startDateIndex === -1 ? null : recordedYear_(row[startDateIndex]);
      if (hireYear === null) {
        summary.missingStartDates++;
      } else {
        hireYears[hireYear] = (hireYears[hireYear] || 0) + 1;
      }

      if (exitDateIndex !== -1) {
        const exitYear = recordedYear_(row[exitDateIndex]);
        if (exitYear !== null) {
          exitYears[exitYear] = (exitYears[exitYear] || 0) + 1;
        }
      }
    }

    summary.byStatus = countsToList_(statusCounts, false);
    summary.byDepartment = countsToList_(departmentCounts, false);
    summary.hiresByYear = countsToList_(hireYears, true);
    summary.exitsByYear = countsToList_(exitYears, true);
    summary.hireDatesAvailable = startDateIndex !== -1 && summary.hiresByYear.length > 0;

    if (exitDateIndex === -1) {
      summary.turnoverAvailable = false;
      summary.turnoverNote = 'Turnover is not reported: the "' + EMPLOYEE_SHEET_NAME +
        '" sheet has no leaving-date column (' + EXIT_DATE_COLUMNS.join(', ') +
        '), so there is no recorded date anyone left on. Employment Status shows who is inactive ' +
        'today, but not when that happened, and PeopleFlow will not estimate it.';
    } else {
      summary.turnoverAvailable = true;
      summary.exitDateColumn = exitDateColumn;
      summary.turnoverNote = 'Exit counts are taken from the "' + exitDateColumn +
        '" column and count only rows with a date actually recorded there.';
    }

    if (startDateIndex === -1) {
      summary.message = 'The "' + EMPLOYEE_SHEET_NAME + '" sheet has no "Start Date" column, ' +
        'so hires per year cannot be counted.';
    }

    return summary;
  });
}

// ---------------------------------------------------------------------------------------------
// Settings (document properties: shared by everyone who edits this spreadsheet)
// ---------------------------------------------------------------------------------------------

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const companyName = String(properties.getProperty(SETTING_KEYS.companyName) || '').trim();
  return {
    companyName: companyName === 'Your Company' ? '' : companyName, // earlier versions stored this placeholder by default
    hrEmail: String(properties.getProperty(SETTING_KEYS.hrEmail) || '').trim(),
    sendWelcomeEmail: properties.getProperty(SETTING_KEYS.sendWelcomeEmail) !== 'false',
    autoCreateOnboarding: properties.getProperty(SETTING_KEYS.autoCreateOnboarding) !== 'false',
  };
}

function saveSettings(settings) {
  return runAction_(() => {
    const input = settings || {};
    const values = getSettings();
    if (input.companyName !== undefined && input.companyName !== null) {
      const companyName = String(input.companyName).trim();
      if (companyName.length > 100) throw userError_('Company name must be 100 characters or fewer.');
      values.companyName = companyName;
    }
    if (input.hrEmail !== undefined && input.hrEmail !== null) values.hrEmail = optionalEmail_(input.hrEmail, 'HR email');
    if (input.sendWelcomeEmail !== undefined && input.sendWelcomeEmail !== null) values.sendWelcomeEmail = toBoolean_(input.sendWelcomeEmail);
    if (input.autoCreateOnboarding !== undefined && input.autoCreateOnboarding !== null) values.autoCreateOnboarding = toBoolean_(input.autoCreateOnboarding);
    const properties = PropertiesService.getDocumentProperties();
    properties.setProperties({
      [SETTING_KEYS.companyName]: values.companyName,
      [SETTING_KEYS.hrEmail]: values.hrEmail,
      [SETTING_KEYS.sendWelcomeEmail]: String(values.sendWelcomeEmail),
      [SETTING_KEYS.autoCreateOnboarding]: String(values.autoCreateOnboarding),
    });
    LEGACY_SETTING_KEYS.forEach(key => properties.deleteProperty(key));
    return { success: true, settings: values, message: 'Settings saved.' };
  }, { lock: true });
}

// ---------------------------------------------------------------------------------------------
// Sheet access
// ---------------------------------------------------------------------------------------------

function runAction_(action, options) {
  const lock = options && options.lock ? LockService.getDocumentLock() : null;
  if (lock && !lock.tryLock(20000)) {
    return { success: false, message: 'Another PeopleFlow update is in progress. Please try again in a few seconds.' };
  }
  try {
    return action();
  } catch (error) {
    if (error && error.name === NOT_SET_UP) return { success: false, notSetUp: true, message: error.message };
    if (error && error.name === USER_ERROR) return { success: false, message: error.message };
    throw error;
  } finally {
    if (lock) lock.releaseLock();
  }
}

function userError_(message) {
  const error = new Error(message);
  error.name = USER_ERROR;
  return error;
}

function notSetUpError_() {
  const error = new Error('The Employee Directory is not set up in this spreadsheet yet. Click "Set up Employee Directory" in the sidebar, ' +
    'or choose Extensions > PeopleFlow > Initialize Employee Directory.');
  error.name = NOT_SET_UP;
  return error;
}

function foreignSheetError_(sheetName, firstHeader, menuItem) {
  return userError_(`This spreadsheet already has a sheet named "${sheetName}" that was not created by PeopleFlow ` +
    `(cell A1 should be "${firstHeader}"). Rename that sheet, then run ${menuItem} again.`);
}

/** Data rows of the Employee Directory as { id, rowNumber, values }. */
function readDirectory_(required) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(EMPLOYEE_SHEET_NAME);
  if (!sheet || sheet.getLastRow() === 0) {
    if (required) throw notSetUpError_();
    return null;
  }
  if (!hasHeader_(sheet, EMPLOYEE_HEADERS[0])) throw foreignSheetError_(EMPLOYEE_SHEET_NAME, EMPLOYEE_HEADERS[0], 'Initialize Employee Directory');
  const lastRow = sheet.getLastRow();
  const values = lastRow > 1 ? readBlock_(sheet, 2, lastRow - 1, EMPLOYEE_HEADERS.length) : [];
  const rows = [];
  const blankIdRows = [];
  const duplicateIds = [];
  const seen = {};
  values.forEach((row, index) => {
    const id = cellText_(row[EMP.ID]);
    if (id) {
      if (seen[normalizeId_(id)] && duplicateIds.indexOf(id) < 0) duplicateIds.push(id);
      seen[normalizeId_(id)] = true;
      rows.push({ id: id, rowNumber: index + 2, values: row });
    } else if (row.some(value => cellText_(value) !== '')) {
      blankIdRows.push(index + 2);
    }
  });
  return { sheet: sheet, rows: rows, blankIdRows: blankIdRows, duplicateIds: duplicateIds };
}

function readBlock_(sheet, row, numRows, width) {
  const columns = Math.min(width, sheet.getMaxColumns());
  return sheet.getRange(row, 1, numRows, columns).getValues().map(values => {
    while (values.length < width) values.push('');
    return values;
  });
}

function hasHeader_(sheet, firstHeader) {
  return cellText_(sheet.getRange(1, 1).getValue()).toLowerCase() === firstHeader.toLowerCase();
}

function findEmployeeEntry_(directory, employeeId) {
  if (blank_(employeeId)) throw userError_('Choose an employee.');
  const entry = directory.rows.filter(row => sameId_(row.id, employeeId))[0];
  if (!entry) throw userError_(`Employee ${String(employeeId).trim()} was not found. They may have been deleted; refresh the list and try again.`);
  return entry;
}

function toEmployeeSummary_(entry, timeZone) {
  const v = entry.values;
  const firstName = cellText_(v[EMP.FIRST]);
  const lastName = cellText_(v[EMP.LAST]);
  return {
    employeeId: entry.id,
    firstName: firstName,
    lastName: lastName,
    name: fullName_(firstName, lastName) || entry.id,
    email: cellText_(v[EMP.EMAIL]),
    phone: cellText_(v[EMP.PHONE]),
    jobTitle: cellText_(v[EMP.TITLE]),
    department: cellText_(v[EMP.DEPARTMENT]),
    manager: cellText_(v[EMP.MANAGER]),
    startDate: cellDayKey_(v[EMP.START], timeZone),
    status: canonical_(cellText_(v[EMP.STATUS]), EMPLOYMENT_STATUSES) || 'Active',
    officeLocation: cellText_(v[EMP.LOCATION]),
  };
}

function toEmployee_(entry, timeZone) {
  const v = entry.values;
  return Object.assign(toEmployeeSummary_(entry, timeZone), {
    emergencyContactName: cellText_(v[EMP.EMERGENCY_NAME]),
    emergencyContactPhone: cellText_(v[EMP.EMERGENCY_PHONE]),
    birthDate: cellDayKey_(v[EMP.BIRTH], timeZone),
    address: cellText_(v[EMP.ADDRESS]),
    salary: numberCell_(v[EMP.SALARY]),
    performanceRating: cellText_(v[EMP.RATING]),
    notes: cellText_(v[EMP.NOTES]),
  });
}

function employeeName_(entry) {
  return fullName_(cellText_(entry.values[EMP.FIRST]), cellText_(entry.values[EMP.LAST])) || entry.id;
}

function fullName_(firstName, lastName) {
  return [firstName, lastName].filter(part => part).join(' ');
}

function statusCounts_(employees) {
  const counts = { total: employees.length, active: 0, onLeave: 0, inactive: 0, terminated: 0 };
  employees.forEach(employee => {
    if (employee.status === 'Active') counts.active++;
    else if (employee.status === 'On Leave') counts.onLeave++;
    else if (employee.status === 'Inactive') counts.inactive++;
    else if (employee.status === 'Terminated') counts.terminated++;
  });
  return counts;
}

function countBy_(items, keyOf) {
  const counts = {};
  items.forEach(item => {
    const key = keyOf(item);
    counts[key] = (counts[key] || 0) + 1;
  });
  return Object.keys(counts)
    .map(name => ({ name: name, count: counts[name] }))
    .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));
}

function uniqueSorted_(values) {
  const seen = {};
  values.forEach(value => {
    if (value) seen[value] = true;
  });
  return Object.keys(seen).sort((a, b) => a.localeCompare(b));
}

/** Writes the cells of a row that changed, as one range from the first to the last changed column. */
function writeChangedCells_(sheet, rowNumber, oldRow, newRow) {
  const changed = [];
  newRow.forEach((value, index) => {
    if (!sameCell_(value, oldRow[index])) changed.push(index);
  });
  if (!changed.length) return;
  const first = changed[0];
  const last = changed[changed.length - 1];
  ensureWidth_(sheet, last + 1);
  sheet.getRange(rowNumber, first + 1, 1, last - first + 1).setValues([newRow.slice(first, last + 1)]);
}

function appendRows_(sheet, rows) {
  const firstRow = sheet.getLastRow() + 1;
  ensureWidth_(sheet, rows[0].length);
  ensureHeight_(sheet, firstRow + rows.length - 1);
  sheet.getRange(firstRow, 1, rows.length, rows[0].length).setValues(rows);
}

function ensureWidth_(sheet, width) {
  const columns = sheet.getMaxColumns();
  if (columns < width) sheet.insertColumnsAfter(columns, width - columns);
}

function ensureHeight_(sheet, height) {
  const rows = sheet.getMaxRows();
  if (rows < height) sheet.insertRowsAfter(rows, height - rows);
}

/** Next sequential Employee ID (EMP000001, EMP000002...). Never reuses a number, even after deletions. */
function nextEmployeeId_(existingIds) {
  const taken = {};
  let highest = 0;
  existingIds.forEach(id => {
    const text = normalizeId_(id);
    taken[text] = true;
    const match = /^EMP(\d{1,6})$/.exec(text);
    if (match) highest = Math.max(highest, Number(match[1]));
  });
  const properties = PropertiesService.getDocumentProperties();
  let next = Math.max(highest, Number(properties.getProperty(LAST_ID_KEY)) || 0) + 1;
  while (taken[`EMP${String(next).padStart(6, '0')}`]) next++;
  properties.setProperty(LAST_ID_KEY, String(next));
  return `EMP${String(next).padStart(6, '0')}`;
}

// ---------------------------------------------------------------------------------------------
// Values and dates
// ---------------------------------------------------------------------------------------------

function blank_(value) {
  return value === undefined || value === null || String(value).trim() === '';
}

function requireText_(value, label) {
  if (blank_(value)) throw userError_(`${label} is required.`);
  return String(value).trim();
}

/** Text typed by the user is stored as text, never as a formula. */
function asText_(value) {
  const text = value === null || value === undefined ? '' : String(value).trim();
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

/** Phone numbers are always stored as text (a leading apostrophe, which Sheets does not show), so leading zeros and "+" are kept. */
function asPhone_(value) {
  const text = blank_(value) ? '' : String(value).trim();
  return text ? `'${text}` : '';
}

/** The text a cell shows for a value written with asText_ or asPhone_ (without the leading apostrophe). */
function displayText_(value) {
  const text = cellText_(value);
  return text.charAt(0) === "'" ? text.slice(1) : text;
}

function displayValue_(value) {
  return typeof value === 'string' ? displayText_(value) : value;
}

function optionalEmail_(value, label) {
  const email = blank_(value) ? '' : String(value).trim();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw userError_(`${label}: "${email}" is not a valid email address.`);
  return email;
}

function numberInRange_(value, label, min, max) {
  const number = typeof value === 'number' ? value : Number(String(value).trim());
  if (!isFinite(number) || number < min || number > max) {
    throw userError_(max === Infinity ? `${label} must be a number of ${min} or more.` : `${label} must be a number from ${min} to ${max}.`);
  }
  return number;
}

function optionalDate_(value, label, timeZone) {
  const parsed = parseDayInput_(value, label, timeZone);
  return parsed ? parsed.date : '';
}

/** One of the allowed values (any letter case). An unlisted value already in the sheet may be kept as is. */
function choice_(value, allowed, label, fallback, currentValue) {
  if (blank_(value)) return fallback;
  const text = String(value).trim();
  const match = canonical_(text, allowed);
  if (allowed.indexOf(match) >= 0) return match;
  if (!blank_(currentValue) && text.toLowerCase() === String(currentValue).trim().toLowerCase()) return currentValue;
  throw userError_(`${label} must be one of: ${allowed.join(', ')}.`);
}

function canonical_(text, allowed) {
  const lower = String(text).toLowerCase();
  return allowed.filter(item => item.toLowerCase() === lower)[0] || text;
}

function toBoolean_(value) {
  return value === true || /^(true|on|yes|1)$/i.test(String(value).trim());
}

function cellText_(value) {
  if (value === null || value === undefined) return '';
  if (isDate_(value)) return Utilities.formatDate(value, spreadsheetTimeZone_(), 'yyyy-MM-dd');
  return String(value).trim();
}

function numberCell_(value) {
  if (typeof value === 'number') return isFinite(value) ? value : null;
  if (isDate_(value)) return null;
  const text = cellText_(value).replace(/[\s,]/g, '');
  if (!/^[-+]?(\d+(\.\d*)?|\.\d+)$/.test(text)) return null;
  return Number(text);
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function sameCell_(a, b) {
  if (isDate_(a) || isDate_(b)) return isDate_(a) && isDate_(b) && a.getTime() === b.getTime();
  return a === b;
}

function sameId_(a, b) {
  return normalizeId_(a) === normalizeId_(b);
}

function normalizeId_(id) {
  return id === null || id === undefined ? '' : String(id).trim().toUpperCase();
}

function spreadsheetTimeZone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

/** True for a real calendar date written as YYYY-MM-DD. */
function isDayKey_(text) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(text))) return false;
  return dayKeyFromNumber_(dayNumber_(text)) === text;
}

/** Days since 1970-01-01 for a YYYY-MM-DD key (calendar arithmetic, no time zone involved). */
function dayNumber_(key) {
  const parts = String(key).split('-').map(Number);
  return Math.round(Date.UTC(parts[0], parts[1] - 1, parts[2]) / DAY_MS);
}

function dayKeyFromNumber_(day) {
  return new Date(day * DAY_MS).toISOString().slice(0, 10);
}

function todayNumber_(timeZone) {
  return dayNumber_(Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd'));
}

/** Midnight in the spreadsheet's time zone of a YYYY-MM-DD day. */
function dateFromDayKey_(key, timeZone) {
  return Utilities.parseDate(key, timeZone, 'yyyy-MM-dd');
}

function dateFromDayNumber_(day, timeZone) {
  return dateFromDayKey_(dayKeyFromNumber_(day), timeZone);
}

/** Parses a date picker value (YYYY-MM-DD) as a day in the spreadsheet's time zone; blank gives null. */
function parseDayInput_(value, label, timeZone) {
  if (isDate_(value)) value = Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  if (blank_(value)) return null;
  const text = String(value).trim();
  if (!isDayKey_(text)) throw userError_(`${label} must be a valid date (YYYY-MM-DD).`);
  return { key: text, day: dayNumber_(text), date: dateFromDayKey_(text, timeZone) };
}

function cellDayKey_(value, timeZone) {
  if (isDate_(value)) return Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  const text = cellText_(value);
  return isDayKey_(text) ? text : '';
}

/** Whole years from one YYYY-MM-DD day to another. */
function fullYears_(fromKey, toKey) {
  const from = fromKey.split('-').map(Number);
  const to = toKey.split('-').map(Number);
  let years = to[0] - from[0];
  if (to[1] < from[1] || (to[1] === from[1] && to[2] < from[2])) years--;
  return years;
}

function formatDayText_(key) {
  if (!isDayKey_(key)) return key || '';
  const parts = key.split('-').map(Number);
  return `${MONTHS[parts[1] - 1]} ${parts[2]}, ${parts[0]}`;
}

function plural_(count, word) {
  return `${count} ${word}${count === 1 ? '' : 's'}`;
}

function listText_(items) {
  if (items.length <= 1) return items.join('');
  return `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`;
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
