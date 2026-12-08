/**
 * PeopleFlow - Employee Management System for Google Sheets
 * A comprehensive HR solution for managing employee information, onboarding, and basic HR operations
 * Author: Isreal Oyarinde
 */

const EMPLOYEE_SHEET_NAME = 'Employee Directory';
const ONBOARDING_SHEET_NAME = 'Onboarding Checklist';
const OFFBOARDING_SHEET_NAME = 'Offboarding Checklist';
const SETTINGS_SHEET_NAME = 'PeopleFlow Settings';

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
    
    const employeeId = generateEmployeeId();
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
    
    sheet.appendRow(newRow);
    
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
    
    let row = 1;
    
    reportSheet.getRange(row, 1, 1, 2).setValues([['HR Report Generated:', new Date()]]);
    reportSheet.getRange(row, 1, 1, 2).setFontWeight('bold');
    row += 2;
    
    reportSheet.getRange(row, 1).setValue('DEPARTMENT BREAKDOWN');
    reportSheet.getRange(row, 1).setFontWeight('bold').setFontSize(14);
    row += 1;
    
    reportSheet.getRange(row, 1, 1, 2).setValues([['Department', 'Employee Count']]);
    reportSheet.getRange(row, 1, 1, 2).setFontWeight('bold');
    row += 1;
    
    Object.entries(departmentCount).forEach(([dept, count]) => {
      reportSheet.getRange(row, 1, 1, 2).setValues([[dept, count]]);
      row += 1;
    });
    row += 1;
    
    reportSheet.getRange(row, 1).setValue('EMPLOYMENT STATUS');
    reportSheet.getRange(row, 1).setFontWeight('bold').setFontSize(14);
    row += 1;
    
    reportSheet.getRange(row, 1, 1, 2).setValues([['Status', 'Employee Count']]);
    reportSheet.getRange(row, 1, 1, 2).setFontWeight('bold');
    row += 1;
    
    Object.entries(statusCount).forEach(([status, count]) => {
      reportSheet.getRange(row, 1, 1, 2).setValues([[status, count]]);
      row += 1;
    });
    row += 1;
    
    reportSheet.getRange(row, 1).setValue('TENURE ANALYSIS');
    reportSheet.getRange(row, 1).setFontWeight('bold').setFontSize(14);
    row += 1;
    
    reportSheet.getRange(row, 1, 1, 2).setValues([['Tenure Range', 'Employee Count']]);
    reportSheet.getRange(row, 1, 1, 2).setFontWeight('bold');
    row += 1;
    
    Object.entries(tenureAnalysis).forEach(([range, count]) => {
      reportSheet.getRange(row, 1, 1, 2).setValues([[range, count]]);
      row += 1;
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

function generateEmployeeId() {
  const prefix = 'EMP';
  const timestamp = Date.now();
  const random = Math.floor(Math.random() * 1000);
  return `${prefix}${timestamp.toString().slice(-6)}${random.toString().padStart(3, '0')}`;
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

function exportEmployeeData() {
  try {
    const sheet = getOrCreateSheet(EMPLOYEE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: false, message: 'No employee data to export.' };
    }
    
    const csvContent = data.map(row => 
      row.map(cell => `"${cell.toString().replace(/"/g, '""')}"`).join(',')
    ).join('\n');
    
    const blob = Utilities.newBlob(csvContent, 'text/csv', 'employee_data.csv');
    const file = DriveApp.createFile(blob);
    
    return { 
      success: true, 
      message: 'Employee data exported successfully!',
      fileUrl: file.getUrl(),
      fileName: file.getName()
    };
    
  } catch (error) {
    console.error('Error exporting employee data:', error);
    return { success: false, message: 'Failed to export employee data: ' + error.message };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}