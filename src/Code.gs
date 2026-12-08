/**
 * PeopleFlow - Employee Management System for Google Sheets
 * A comprehensive HR solution for managing employee information, onboarding, and basic HR operations
 * Author: Isreal Oyarinde
 */

const EMPLOYEE_SHEET_NAME = 'Employee Directory';
const ONBOARDING_SHEET_NAME = 'Onboarding Checklist';
const OFFBOARDING_SHEET_NAME = 'Offboarding Checklist';
const SETTINGS_SHEET_NAME = 'PeopleFlow Settings';
const ORG_CHART_SHEET_NAME = 'Org Chart';

/**
 * The reporting column that already exists in the Employee Directory schema.
 * The org chart is derived from it; no second manager column is introduced.
 */
const MANAGER_COLUMN = 'Manager';

/**
 * Columns that may carry a recorded leaving date. Nothing here is created by
 * PeopleFlow — headcount reporting only uses one if the sheet already has it.
 */
const EXIT_DATE_COLUMNS = ['Exit Date', 'End Date', 'Termination Date', 'Last Day'];

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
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
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('PeopleFlow - HR Management')
    .setWidth(350);
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('PeopleFlow Settings')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function initializeEmployeeDirectory() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  try {
    let employeeSheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    
    if (employeeSheet.getLastRow() <= 1) {
      const headers = [
        'Employee ID', 'First Name', 'Last Name', 'Email', 'Phone',
        'Job Title', 'Department', 'Manager', 'Start Date', 'Employment Status',
        'Office Location', 'Emergency Contact Name', 'Emergency Contact Phone',
        'Birth Date', 'Address', 'Salary', 'Performance Rating', 'Notes'
      ];
      
      employeeSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      employeeSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      employeeSheet.getRange(1, 1, 1, headers.length).setBackground('#4285f4');
      employeeSheet.getRange(1, 1, 1, headers.length).setFontColor('white');
      employeeSheet.setFrozenRows(1);
      
      for (let i = 1; i <= headers.length; i++) {
        employeeSheet.autoResizeColumn(i);
      }
    }
    
    getOrCreateSheet(SETTINGS_SHEET_NAME);
    initializeSettings();
    
    SpreadsheetApp.getUi().alert('Success', 'Employee Directory initialized successfully!', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error initializing employee directory:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to initialize employee directory: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function setupOnboardingTemplates() {
  try {
    const onboardingSheet = getOrCreateSheet(ONBOARDING_SHEET_NAME);
    const offboardingSheet = getOrCreateSheet(OFFBOARDING_SHEET_NAME);
    
    if (onboardingSheet.getLastRow() <= 1) {
      const onboardingHeaders = ['Task', 'Responsible Party', 'Due Date', 'Status', 'Notes'];
      const onboardingTasks = [
        ['Send welcome email', 'HR', '', 'Pending', ''],
        ['Prepare workspace/equipment', 'IT', '', 'Pending', ''],
        ['Create email account', 'IT', '', 'Pending', ''],
        ['Setup building access', 'Security', '', 'Pending', ''],
        ['Schedule orientation meeting', 'HR', '', 'Pending', ''],
        ['Assign buddy/mentor', 'Manager', '', 'Pending', ''],
        ['Complete tax forms', 'Employee', '', 'Pending', ''],
        ['Review employee handbook', 'Employee', '', 'Pending', ''],
        ['Setup direct deposit', 'Payroll', '', 'Pending', ''],
        ['Add to team communications', 'Manager', '', 'Pending', '']
      ];
      
      onboardingSheet.getRange(1, 1, 1, onboardingHeaders.length).setValues([onboardingHeaders]);
      onboardingSheet.getRange(1, 1, 1, onboardingHeaders.length).setFontWeight('bold');
      onboardingSheet.getRange(1, 1, 1, onboardingHeaders.length).setBackground('#34a853');
      onboardingSheet.getRange(1, 1, 1, onboardingHeaders.length).setFontColor('white');
      
      onboardingSheet.getRange(2, 1, onboardingTasks.length, onboardingHeaders.length).setValues(onboardingTasks);
      onboardingSheet.setFrozenRows(1);
    }
    
    if (offboardingSheet.getLastRow() <= 1) {
      const offboardingHeaders = ['Task', 'Responsible Party', 'Due Date', 'Status', 'Notes'];
      const offboardingTasks = [
        ['Disable system access', 'IT', '', 'Pending', ''],
        ['Collect company equipment', 'IT', '', 'Pending', ''],
        ['Revoke building access', 'Security', '', 'Pending', ''],
        ['Conduct exit interview', 'HR', '', 'Pending', ''],
        ['Process final paycheck', 'Payroll', '', 'Pending', ''],
        ['Handle benefits termination', 'HR', '', 'Pending', ''],
        ['Update organizational chart', 'HR', '', 'Pending', ''],
        ['Remove from team communications', 'Manager', '', 'Pending', ''],
        ['Archive employee records', 'HR', '', 'Pending', ''],
        ['Send farewell announcement', 'Manager', '', 'Pending', '']
      ];
      
      offboardingSheet.getRange(1, 1, 1, offboardingHeaders.length).setValues([offboardingHeaders]);
      offboardingSheet.getRange(1, 1, 1, offboardingHeaders.length).setFontWeight('bold');
      offboardingSheet.getRange(1, 1, 1, offboardingHeaders.length).setBackground('#ea4335');
      offboardingSheet.getRange(1, 1, 1, offboardingHeaders.length).setFontColor('white');
      
      offboardingSheet.getRange(2, 1, offboardingTasks.length, offboardingHeaders.length).setValues(offboardingTasks);
      offboardingSheet.setFrozenRows(1);
    }
    
    SpreadsheetApp.getUi().alert('Success', 'Onboarding and offboarding templates created successfully!', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error setting up templates:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to setup templates: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function addEmployee(employeeData) {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    
    if (sheet.getLastRow() <= 0) {
      initializeEmployeeDirectory();
    }
    
    const employeeId = generateEmployeeId(sheet);
    const newRow = [
      employeeId,
      employeeData.firstName || '',
      employeeData.lastName || '',
      employeeData.email || '',
      employeeData.phone || '',
      employeeData.jobTitle || '',
      employeeData.department || '',
      employeeData.manager || '',
      employeeData.startDate || '',
      employeeData.employmentStatus || 'Active',
      employeeData.officeLocation || '',
      employeeData.emergencyContactName || '',
      employeeData.emergencyContactPhone || '',
      employeeData.birthDate || '',
      employeeData.address || '',
      employeeData.salary || '',
      employeeData.performanceRating || '',
      employeeData.notes || ''
    ];
    
    sheet.appendRow(sanitizeRowValues_(newRow));
    
    const settings = getSettings();
    if (settings.sendWelcomeEmail && employeeData.email) {
      sendWelcomeEmail(employeeData.email, employeeData.firstName);
    }
    
    return { success: true, employeeId: employeeId, message: 'Employee added successfully!' };
    
  } catch (error) {
    console.error('Error adding employee:', error);
    return { success: false, message: 'Failed to add employee: ' + error.message };
  }
}

function updateEmployee(rowIndex, employeeData) {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    for (let i = 0; i < headers.length; i++) {
      const header = headers[i];
      if (employeeData.hasOwnProperty(header) && header !== 'Employee ID') {
        sheet.getRange(rowIndex + 1, i + 1).setValue(employeeData[header]);
      }
    }
    
    return { success: true, message: 'Employee updated successfully!' };
    
  } catch (error) {
    console.error('Error updating employee:', error);
    return { success: false, message: 'Failed to update employee: ' + error.message };
  }
}

function deleteEmployee(rowIndex) {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    
    if (rowIndex > 0 && rowIndex < sheet.getLastRow()) {
      sheet.deleteRow(rowIndex + 1);
      return { success: true, message: 'Employee deleted successfully!' };
    } else {
      return { success: false, message: 'Invalid row index.' };
    }
    
  } catch (error) {
    console.error('Error deleting employee:', error);
    return { success: false, message: 'Failed to delete employee: ' + error.message };
  }
}

function searchEmployees(searchTerm) {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, data: [], headers: [] };
    }
    
    const headers = data[0];
    const employees = data.slice(1);
    
    const filteredEmployees = employees.filter(row => {
      return row.some(cell => {
        return cell.toString().toLowerCase().includes(searchTerm.toLowerCase());
      });
    });
    
    return { success: true, data: filteredEmployees, headers: headers };
    
  } catch (error) {
    console.error('Error searching employees:', error);
    return { success: false, message: 'Failed to search employees: ' + error.message };
  }
}

function getAllEmployees() {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, data: [], headers: [] };
    }
    
    const headers = data[0];
    const employees = data.slice(1);
    
    return { success: true, data: employees, headers: headers };
    
  } catch (error) {
    console.error('Error getting employees:', error);
    return { success: false, message: 'Failed to get employees: ' + error.message };
  }
}

function getDepartments() {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return [];
    }
    
    const headers = data[0];
    const deptIndex = headers.indexOf('Department');
    
    if (deptIndex === -1) {
      return [];
    }
    
    const departments = new Set();
    for (let i = 1; i < data.length; i++) {
      if (data[i][deptIndex]) {
        departments.add(data[i][deptIndex]);
      }
    }
    
    return Array.from(departments).sort();
    
  } catch (error) {
    console.error('Error getting departments:', error);
    return [];
  }
}

function generateHRReport() {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      SpreadsheetApp.getUi().alert('No Data', 'No employee data found to generate report.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    const reportSheet = getOrCreateSheet('HR Report');
    reportSheet.clear();
    
    const headers = data[0];
    const employees = data.slice(1);
    
    const deptIndex = headers.indexOf('Department');
    const statusIndex = headers.indexOf('Employment Status');
    const startDateIndex = headers.indexOf('Start Date');
    
    const departmentCount = {};
    const statusCount = {};
    const tenureAnalysis = {};
    
    employees.forEach(employee => {
      if (deptIndex >= 0 && employee[deptIndex]) {
        departmentCount[employee[deptIndex]] = (departmentCount[employee[deptIndex]] || 0) + 1;
      }
      
      if (statusIndex >= 0 && employee[statusIndex]) {
        statusCount[employee[statusIndex]] = (statusCount[employee[statusIndex]] || 0) + 1;
      }
      
      if (startDateIndex >= 0 && employee[startDateIndex]) {
        const startDate = new Date(employee[startDateIndex]);
        const currentDate = new Date();
        const years = Math.floor((currentDate - startDate) / (365 * 24 * 60 * 60 * 1000));
        
        let tenureRange = '< 1 year';
        if (years >= 1 && years < 3) tenureRange = '1-3 years';
        else if (years >= 3 && years < 5) tenureRange = '3-5 years';
        else if (years >= 5) tenureRange = '5+ years';
        
        tenureAnalysis[tenureRange] = (tenureAnalysis[tenureRange] || 0) + 1;
      }
    });
    
    // Build the whole report in memory, then write it in a single setValues call
    // instead of one API round-trip per row.
    const reportRows = [];
    const sectionTitleRows = [];
    const boldRows = [];

    reportRows.push(['HR Report Generated:', new Date()]);
    boldRows.push(reportRows.length);
    reportRows.push(['', '']);

    const addSection = function(title, columnHeaders, counts) {
      sectionTitleRows.push(reportRows.length + 1);
      reportRows.push([title, '']);

      boldRows.push(reportRows.length + 1);
      reportRows.push(columnHeaders);

      Object.keys(counts).forEach(key => {
        reportRows.push([key, counts[key]]);
      });
      reportRows.push(['', '']);
    };

    addSection('DEPARTMENT BREAKDOWN', ['Department', 'Employee Count'], departmentCount);
    addSection('EMPLOYMENT STATUS', ['Status', 'Employee Count'], statusCount);
    addSection('TENURE ANALYSIS', ['Tenure Range', 'Employee Count'], tenureAnalysis);

    reportSheet.getRange(1, 1, reportRows.length, 2).setValues(reportRows);

    boldRows.forEach(rowNumber => {
      reportSheet.getRange(rowNumber, 1, 1, 2).setFontWeight('bold');
    });
    sectionTitleRows.forEach(rowNumber => {
      reportSheet.getRange(rowNumber, 1).setFontWeight('bold').setFontSize(14);
    });

    reportSheet.autoResizeColumns(1, 2);
    
    SpreadsheetApp.getUi().alert('Success', 'HR Report generated successfully! Check the "HR Report" sheet.', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error generating HR report:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to generate HR report: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function createOnboardingChecklist(employeeId, employeeName) {
  try {
    const onboardingSheet = getOrCreateSheet(ONBOARDING_SHEET_NAME);
    const templateData = onboardingSheet.getDataRange().getValues();
    
    if (templateData.length <= 1) {
      setupOnboardingTemplates();
      return createOnboardingChecklist(employeeId, employeeName);
    }
    
    const checklistSheet = getOrCreateSheet(`Onboarding - ${employeeName}`);
    checklistSheet.clear();
    
    const headers = templateData[0].concat(['Employee ID', 'Employee Name', 'Completion Date']);
    checklistSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    checklistSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    checklistSheet.getRange(1, 1, 1, headers.length).setBackground('#34a853');
    checklistSheet.getRange(1, 1, 1, headers.length).setFontColor('white');
    
    for (let i = 1; i < templateData.length; i++) {
      const row = templateData[i].concat([employeeId, employeeName, '']);
      checklistSheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
    }
    
    checklistSheet.setFrozenRows(1);
    checklistSheet.autoResizeColumns(1, headers.length);
    
    return { success: true, message: `Onboarding checklist created for ${employeeName}` };
    
  } catch (error) {
    console.error('Error creating onboarding checklist:', error);
    return { success: false, message: 'Failed to create onboarding checklist: ' + error.message };
  }
}

function createOffboardingChecklist(employeeId, employeeName) {
  try {
    const offboardingSheet = getOrCreateSheet(OFFBOARDING_SHEET_NAME);
    const templateData = offboardingSheet.getDataRange().getValues();
    
    if (templateData.length <= 1) {
      setupOnboardingTemplates();
      return createOffboardingChecklist(employeeId, employeeName);
    }
    
    const checklistSheet = getOrCreateSheet(`Offboarding - ${employeeName}`);
    checklistSheet.clear();
    
    const headers = templateData[0].concat(['Employee ID', 'Employee Name', 'Completion Date']);
    checklistSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    checklistSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    checklistSheet.getRange(1, 1, 1, headers.length).setBackground('#ea4335');
    checklistSheet.getRange(1, 1, 1, headers.length).setFontColor('white');
    
    for (let i = 1; i < templateData.length; i++) {
      const row = templateData[i].concat([employeeId, employeeName, '']);
      checklistSheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
    }
    
    checklistSheet.setFrozenRows(1);
    checklistSheet.autoResizeColumns(1, headers.length);
    
    return { success: true, message: `Offboarding checklist created for ${employeeName}` };
    
  } catch (error) {
    console.error('Error creating offboarding checklist:', error);
    return { success: false, message: 'Failed to create offboarding checklist: ' + error.message };
  }
}

function sendWelcomeEmail(emailAddress, firstName) {
  try {
    const subject = 'Welcome to the Team!';
    const body = `
Dear ${firstName},

Welcome to our team! We're excited to have you join us.

Your onboarding process will begin shortly, and your manager will be in touch with next steps.

If you have any questions, please don't hesitate to reach out to HR.

Best regards,
HR Team
    `;
    
    GmailApp.sendEmail(emailAddress, subject, body);
    
    return { success: true, message: 'Welcome email sent successfully!' };
    
  } catch (error) {
    console.error('Error sending welcome email:', error);
    return { success: false, message: 'Failed to send welcome email: ' + error.message };
  }
}

/**
 * Issues the next employee ID. Takes the highest of the IDs already in the
 * directory and a counter that never decrements, so removing an employee row
 * cannot recycle their ID onto someone else.
 */
function generateEmployeeId(sheet) {
  const prefix = 'EMP';
  let max = 0;

  if (sheet && sheet.getLastRow() > 1) {
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      const id = String(values[i][0] || '');
      if (id.indexOf(prefix) === 0) {
        const n = parseInt(id.substring(prefix.length), 10);
        if (!isNaN(n) && n > max) max = n;
      }
    }
  }

  const props = PropertiesService.getDocumentProperties();
  const key = 'PEOPLEFLOW_SEQ_EMP';
  const issued = parseInt(props.getProperty(key) || '0', 10);
  if (!isNaN(issued) && issued > max) max = issued;

  const next = max + 1;
  props.setProperty(key, String(next));

  return prefix + String(next).padStart(6, '0');
}

function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const defaultSettings = {
    'PF_SEND_WELCOME_EMAIL': 'true',
    'PF_AUTO_CREATE_ONBOARDING': 'true',
    'PF_NOTIFICATION_EMAIL': Session.getActiveUser().getEmail(),
    'PF_COMPANY_NAME': 'Your Company',
    'PF_HR_EMAIL': Session.getActiveUser().getEmail()
  };
  
  Object.entries(defaultSettings).forEach(([key, value]) => {
    if (!properties.getProperty(key)) {
      properties.setProperty(key, value);
    }
  });
}

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  return {
    sendWelcomeEmail: properties.getProperty('PF_SEND_WELCOME_EMAIL') === 'true',
    autoCreateOnboarding: properties.getProperty('PF_AUTO_CREATE_ONBOARDING') === 'true',
    notificationEmail: properties.getProperty('PF_NOTIFICATION_EMAIL') || Session.getActiveUser().getEmail(),
    companyName: properties.getProperty('PF_COMPANY_NAME') || 'Your Company',
    hrEmail: properties.getProperty('PF_HR_EMAIL') || Session.getActiveUser().getEmail()
  };
}

function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    properties.setProperties({
      'PF_SEND_WELCOME_EMAIL': settings.sendWelcomeEmail ? 'true' : 'false',
      'PF_AUTO_CREATE_ONBOARDING': settings.autoCreateOnboarding ? 'true' : 'false',
      'PF_NOTIFICATION_EMAIL': settings.notificationEmail || Session.getActiveUser().getEmail(),
      'PF_COMPANY_NAME': settings.companyName || 'Your Company',
      'PF_HR_EMAIL': settings.hrEmail || Session.getActiveUser().getEmail()
    });
    
    return { success: true, message: 'Settings saved successfully!' };
    
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: 'Failed to save settings: ' + error.message };
  }
}

function getOrCreateSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  
  return sheet;
}

/**
 * Columns that carry personal data an HR export should not leak by default.
 */
const SENSITIVE_EMPLOYEE_COLUMNS = [
  'Salary',
  'Birth Date',
  'Address',
  'Emergency Contact Name',
  'Emergency Contact Phone',
  'Performance Rating'
];

/**
 * Describes the employee columns available for export and flags the sensitive ones,
 * so the sidebar can let the user exclude them before anything leaves the sheet.
 * @return {Object} { success, headers[], sensitiveHeaders[], employeeCount }
 */
function getEmployeeExportInfo() {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();

    if (lastRow <= 1 || lastColumn === 0) {
      return { success: false, message: 'No employee data to export.' };
    }

    const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(String);

    return {
      success: true,
      headers: headers,
      sensitiveHeaders: headers.filter(header => SENSITIVE_EMPLOYEE_COLUMNS.indexOf(header) !== -1),
      employeeCount: lastRow - 1
    };
  } catch (error) {
    console.error('Error reading export info:', error);
    return { success: false, message: 'Failed to read employee columns: ' + error.message };
  }
}

/**
 * Returns (creating if needed) the private Drive folder used for HR exports.
 */
function getPeopleFlowExportFolder() {
  const folderName = 'PeopleFlow Exports';
  const existing = DriveApp.getFoldersByName(folderName);
  return existing.hasNext() ? existing.next() : DriveApp.createFolder(folderName);
}

/**
 * Exports employee data to a CSV file in Drive.
 *
 * This writes personal data (salary, birth date, home address, emergency contacts)
 * out of the sheet and into a standalone file, so it is deliberately explicit:
 *   - the caller must pass confirmed:true,
 *   - any sensitive column still included is named in a confirmation dialog,
 *   - the caller may exclude columns by header name,
 *   - the created file is forced to private (no link sharing, no inherited access).
 *
 * @param {Object} options - { confirmed: boolean, excludeColumns: string[] }
 * @return {Object} Result object
 */
function exportEmployeeData(options) {
  const settings = options || {};

  try {
    const info = getEmployeeExportInfo();
    if (!info.success) {
      return info;
    }

    const excludeColumns = settings.excludeColumns || [];
    const includedIndexes = [];
    info.headers.forEach((header, index) => {
      if (excludeColumns.indexOf(header) === -1) {
        includedIndexes.push(index);
      }
    });

    if (includedIndexes.length === 0) {
      return { success: false, message: 'Every column was excluded, so there is nothing to export.' };
    }

    const includedSensitive = includedIndexes
      .map(index => info.headers[index])
      .filter(header => SENSITIVE_EMPLOYEE_COLUMNS.indexOf(header) !== -1);

    if (!settings.confirmed) {
      return {
        success: false,
        requiresConfirmation: true,
        headers: info.headers,
        sensitiveHeaders: info.sensitiveHeaders,
        includedSensitive: includedSensitive,
        employeeCount: info.employeeCount,
        message: 'Review which columns will be exported before continuing.'
      };
    }

    // Final, explicit approval naming the sensitive fields that will leave the sheet.
    const ui = SpreadsheetApp.getUi();
    const confirmation = ui.alert(
      'Confirm employee data export',
      'This creates a CSV file in your Google Drive containing ' + info.employeeCount + ' employee record(s).\n\n' +
      (includedSensitive.length
        ? 'It WILL include these personal fields:\n  ' + includedSensitive.join('\n  ') + '\n\n'
        : 'No sensitive personal fields are included.\n\n') +
      'The file is created private to you, but anyone you later share it with gets everything in it.\n\nExport now?',
      ui.ButtonSet.YES_NO
    );

    if (confirmation !== ui.Button.YES) {
      return { success: false, cancelled: true, message: 'Export cancelled. No file was created.' };
    }

    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();

    const csvContent = data.map(row =>
      includedIndexes
        .map(index => `"${String(row[index] == null ? '' : row[index]).replace(/"/g, '""')}"`)
        .join(',')
    ).join('\n');

    const fileName = 'employee_data_' + new Date().toISOString().slice(0, 10) + '.csv';
    const blob = Utilities.newBlob(csvContent, 'text/csv', fileName);
    const file = getPeopleFlowExportFolder().createFile(blob);

    // Do not rely on Drive defaults for a file full of personal data.
    let sharingNote = 'The file is private to you.';
    try {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    } catch (sharingError) {
      console.error('Could not force private sharing:', sharingError);
      sharingNote = 'WARNING: the file was created but its sharing could not be set to private (' +
        sharingError.message + '). Check it in Drive before sharing.';
    }

    return {
      success: true,
      message: 'Employee data exported to "PeopleFlow Exports". ' + sharingNote,
      fileUrl: file.getUrl(),
      fileName: file.getName(),
      excludedColumns: excludeColumns,
      includedSensitive: includedSensitive
    };

  } catch (error) {
    console.error('Error exporting employee data:', error);
    return { success: false, message: 'Failed to export employee data: ' + error.message };
  }
}

/**
 * Returns the add-on UI, or null when the script runs without one (a trigger,
 * or an execution the user cannot answer a dialog in).
 */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (e) {
    return null;
  }
}

/**
 * Confirms before an operation overwrites sheets that already hold data. Names
 * every affected sheet and its row count so the user sees exactly what is at
 * risk before answering.
 * @param {Spreadsheet} spreadsheet - The active spreadsheet.
 * @param {string[]} sheetNames - Sheets the caller is about to rewrite.
 * @return {Object} { proceed: boolean, message: string }
 */
function confirmDestructiveSetup_(spreadsheet, sheetNames) {
  const populated = [];

  sheetNames.forEach(function(name) {
    const sheet = spreadsheet.getSheetByName(name);
    if (!sheet) return;
    const rows = sheet.getLastRow();
    if (rows > 0) {
      populated.push('• ' + name + ' — ' + rows + ' row' + (rows === 1 ? '' : 's'));
    }
  });

  if (populated.length === 0) {
    return { proceed: true, message: '' };
  }

  const ui = getUiSafe_();
  if (!ui) {
    return {
      proceed: false,
      message: 'Cancelled: existing data was found and there is no UI available ' +
        'to confirm replacing it. Run this from the PeopleFlow menu.'
    };
  }

  const response = ui.alert('Existing data will be replaced',
    'This rebuilds the following sheet from scratch. Everything currently in it ' +
    'is permanently erased and replaced:\n\n' +
    populated.join('\n') +
    '\n\nThis cannot be undone. Continue?',
    ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Cancelled. No data was changed.' };
  }

  return { proceed: true, message: '' };
}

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
 * Builds the reporting hierarchy from the Manager column of the Employee
 * Directory using a single batched read.
 * @return {Object} { success, tree[], unplaced[], cycles[][], and true counts }
 */
function getOrgChart() {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);

    if (sheet.getLastRow() <= 1) {
      const empty = emptyOrgChart_();
      empty.success = true;
      empty.message = 'No employee records yet. Add employees to the "' + EMPLOYEE_SHEET_NAME +
        '" sheet to see the reporting hierarchy.';
      return empty;
    }

    const model = orgChartFromValues_(sheet.getDataRange().getValues());

    if (model.managerColumnMissing) {
      model.success = false;
      model.message = 'The "' + EMPLOYEE_SHEET_NAME + '" sheet has no "' + MANAGER_COLUMN +
        '" column, so no reporting hierarchy can be derived. Add a "' + MANAGER_COLUMN +
        '" header to the sheet, or run "Initialize Employee Directory" on a fresh sheet.';
      return model;
    }

    model.success = true;
    if (model.totalEmployees === 0) {
      model.message = 'No employee records yet. Add employees to the "' + EMPLOYEE_SHEET_NAME +
        '" sheet to see the reporting hierarchy.';
    }
    return model;

  } catch (error) {
    console.error('Error building org chart:', error);
    const failed = emptyOrgChart_();
    failed.success = false;
    failed.message = 'Failed to build the org chart: ' + error.message;
    return failed;
  }
}

/**
 * Writes the reporting hierarchy to the "Org Chart" sheet in one batched write.
 * The sheet is rebuilt from scratch, so anything already in it is named and
 * confirmed before a single cell is touched.
 * @return {Object} Result object
 */
function writeOrgChartToSheet() {
  try {
    const model = getOrgChart();

    if (!model.success) {
      return { success: false, message: model.message };
    }

    if (model.tree.length === 0 && model.unplaced.length === 0) {
      return {
        success: false,
        message: 'There is nothing to write: no employee rows were found in the "' +
          EMPLOYEE_SHEET_NAME + '" sheet.'
      };
    }

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const confirmation = confirmDestructiveSetup_(spreadsheet, [ORG_CHART_SHEET_NAME]);
    if (!confirmation.proceed) {
      return {
        success: false,
        cancelled: true,
        message: confirmation.message || 'Cancelled. The "' + ORG_CHART_SHEET_NAME + '" sheet was not changed.'
      };
    }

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
        node.rootReason || (node.inCycle ? 'Part of a reporting cycle' : '')
      ]);
    };

    model.tree.forEach(addRow);
    model.unplaced.forEach(addRow);

    const sheet = getOrCreateSheet(ORG_CHART_SHEET_NAME);
    sheet.clear();
    sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.getRange(1, 1, 1, headers.length).setBackground('#1a73e8');
    sheet.getRange(1, 1, 1, headers.length).setFontColor('white');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);

    const message = 'Org chart written to the "' + ORG_CHART_SHEET_NAME + '" sheet: ' +
      model.placedCount + ' employee(s) placed under ' + model.rootCount + ' root(s), ' +
      model.unplacedCount + ' listed separately because their reporting line could not be resolved.';

    const ui = getUiSafe_();
    if (ui) {
      ui.alert('Org chart written', message, ui.ButtonSet.OK);
    }

    return { success: true, message: message };

  } catch (error) {
    console.error('Error writing org chart:', error);
    return { success: false, message: 'Failed to write the org chart: ' + error.message };
  }
}

/**
 * Reads a calendar year out of a date cell that may hold a real Date or text.
 * @param {*} value - The raw cell value.
 * @return {?number} The year, or null when the cell holds no usable date.
 */
function recordedYear_(value) {
  if (value == null || value === '') {
    return null;
  }

  if (Object.prototype.toString.call(value) === '[object Date]') {
    const year = value.getFullYear();
    return isNaN(year) ? null : year;
  }

  const parsed = new Date(String(value).trim());
  const parsedYear = parsed.getFullYear();
  return isNaN(parsedYear) ? null : parsedYear;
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
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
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

  } catch (error) {
    console.error('Error summarising headcount:', error);
    return { success: false, message: 'Failed to summarise headcount: ' + error.message };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Menu wrapper for writeOrgChartToSheet.
 *
 * writeOrgChartToSheet is a sidebar API function: it hands a result object back to
 * google.script.run. Wired straight to a menu item that object went nowhere,
 * so clicking "Write Org Chart to Sheet" did nothing the user could see, including
 * when it failed. This reports the outcome either way.
 */
function writeOrgChartToSheetFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var result;

  try {
    result = writeOrgChartToSheet();
  } catch (error) {
    ui.alert('Write Org Chart to Sheet', 'That did not finish: ' + (error && error.message ? error.message : error), ui.ButtonSet.OK);
    return;
  }

  // A declined confirmation is the user's own answer, not something to report back at them.
  if (result && result.cancelled) return;

  if (result && result.success === false) {
    ui.alert('Write Org Chart to Sheet', String(result.error || result.message || 'That did not complete.'), ui.ButtonSet.OK);
    return;
  }

  var note = result && (result.message || result.summary);
  ui.alert('Write Org Chart to Sheet', String(note || 'Done.'), ui.ButtonSet.OK);
}

/**
 * Neutralises spreadsheet formula injection on the way into a cell.
 *
 * A cell whose value starts with = + - or @ is a formula, not text. Anything
 * that reached this add-on from outside — something typed into a form, pasted
 * from a spreadsheet, imported from a file — would otherwise be written as a
 * LIVE formula: =IMPORTXML(...) can post a neighbouring cell to another site,
 * and =HYPERLINK(...) puts a link in the sheet that its owner never wrote.
 *
 * A leading apostrophe tells Sheets to store the value as literal text. The
 * apostrophe is a formatting marker, not part of the value, so what the user
 * typed is what they read back.
 */
function sanitizeCellValue_(value) {
  if (typeof value !== 'string') {
    return value;
  }
  // A plain number, signed or not, cannot be a formula. Left alone so "-2"
  // stays a number rather than becoming text.
  if (/^[+-]?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(value.trim())) {
    return value;
  }
  // The formula parser ignores leading whitespace, so look past it.
  if (/^\s*[=+\-@]/.test(value)) {
    return "'" + value;
  }
  return value;
}

/**
 * sanitizeCellValue_ across one row.
 */
function sanitizeRowValues_(row) {
  return (row || []).map(sanitizeCellValue_);
}
