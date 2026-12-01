/**
 * Allo Innoware - AI Operations Manager
 * Code.gs: Configuration, Sheet Setup, Triggers, Web App Entry Points, and Helper Utilities.
 */

// Sheet tab names used across the entire project
const SHEET_NAMES = {
  TASK_MASTER: 'Task Master',
  PENDING_TASKS: 'Employee Pending Tasks',
  COMPLETION_HISTORY: 'Completion History',
  MANAGER_DASHBOARD: 'Manager Dashboard',
  ESCALATION_LOG: 'Escalation Log',
  SETTINGS: 'Settings',
  EMAIL_LOG: 'Email Log'
};

// Default configuration values (can be overridden in the "Settings" sheet)
const DEFAULT_CONFIG = {
  managerName: 'Operations Manager',
  managerEmail: 'manager.ops@example.com',
  leadershipName: 'Founder / Leadership',
  leadershipEmail: 'leadership@example.com',
  workingDaysMode: 'MON-FRI', // 'MON-FRI' or 'MON-SAT'
  managerAlertGraceMinutes: 0, // Minutes after Due Time before sending same-day alert
  leadershipEscalationWorkingDays: 1, // Working days after alert before leadership escalation
  leadershipEscalationTime: '10:00', // Time on escalation working day to trigger escalation
  webAppUrl: '', // Optional deployed Web App URL for clickable email acknowledgement links
  sendRealEmails: true, // Set to FALSE in Settings to test without sending real emails
  demoDateOverride: '' // Optional YYYY-MM-DD HH:mm for testing without waiting
};

// 0-based column index maps for clean, bug-free row access
const TASK_COL = {
  TASK_ID: 0,
  TASK_NAME: 1,
  ASSIGNED_EMPLOYEE: 2,
  EMPLOYEE_EMAIL: 3,
  FREQUENCY: 4,
  DESCRIPTION: 5,
  COMPLETION_TYPE: 6,
  DUE_DATE: 7,
  DUE_TIME: 8,
  TASK_STATUS: 9,
  LAST_COMPLETED_DATE: 10,
  NEXT_DUE_DATE: 11,
  ACTIVE_STATUS: 12,
  CURRENT_CYCLE: 13,
  CYCLE_ID: 14
};

const PENDING_COL = {
  TASK_ID: 0,
  CYCLE_ID: 1,
  ASSIGNED_EMPLOYEE: 2,
  TASK_NAME: 3,
  FREQUENCY: 4,
  COMPLETION_TYPE: 5,
  DUE_DATE: 6,
  DUE_TIME: 7,
  CURRENT_STATUS: 8,
  REQUIRED_ACTION: 9,
  TICKET_ID: 10,
  DAILY_UPDATE: 11,
  SUBMIT_CHECKBOX: 12,
  FEEDBACK: 13
};

const HISTORY_COL = {
  COMPLETION_ID: 0,
  TASK_ID: 1,
  TASK_NAME: 2,
  ASSIGNED_EMPLOYEE: 3,
  COMPLETED_BY: 4,
  COMPLETION_DATETIME: 5,
  TICKET_ID: 6,
  COMPLETION_PROOF: 7,
  CYCLE_NUMBER: 8,
  PREVIOUS_DUE_DATE: 9,
  NEXT_DUE_DATE: 10,
  COMPLETION_STATUS: 11,
  CYCLE_ID: 12
};

const ESCALATION_COL = {
  TASK_ID: 0,
  TASK_NAME: 1,
  EMPLOYEE: 2,
  ORIGINAL_DUE_DATE: 3,
  MANAGER_ALERT_DATE: 4,
  ACK_STATUS: 5,
  ACK_DATE: 6,
  LEADERSHIP_ESCALATION_DATE: 7,
  ESCALATION_STATUS: 8,
  LAST_NOTIFICATION_SENT: 9,
  NOTIFICATION_COUNT: 10,
  CYCLE_ID: 11,
  ACK_CHECKBOX: 12,
  MANAGER_NOTES: 13
};

/**
 * Adds a custom "Allo Operations" menu to the Google Sheet toolbar when opened.
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Allo Operations')
    .addItem('1. Setup / Initialize Sheets', 'setupSpreadsheet')
    .addItem('2. Install Automation Triggers', 'setupTriggers')
    .addSeparator()
    .addItem('Sync Employee Pending Tasks', 'syncEmployeePendingSheet')
    .addItem('Process Checked Completions', 'processCheckedCompletionsFromSheet')
    .addItem('Run Automation Cycle Now', 'runFullAutomationCycle')
    .addSeparator()
    .addItem('Reset Demo Data (Safe)', 'resetDemoData')
    .addItem('Simulate Overdue Task (Demo)', 'setupDemoOverdueScenario')
    .addItem('Run All 8 Assignment Tests', 'runAllTestsMenu')
    .addToUi();
}

/**
 * Web App GET entry point.
 * Also supports one-click manager acknowledgement links: ?action=ack&cycleId=TASK-002-C1
 */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  let initialPage = params.page || 'employee';
  let initialNotice = '';

  if (params.action === 'ack' && params.cycleId) {
    const ackResult = acknowledgeManagerAlert(
      params.cycleId,
      params.note || 'Acknowledged via email link'
    );
    initialPage = 'escalation';
    initialNotice = ackResult.message;
  }

  const template = HtmlService.createTemplateFromFile('Dashboard');
  template.initialPage = initialPage;
  template.initialNotice = initialNotice;

  return template
    .evaluate()
    .setTitle('Allo Innoware - AI Operations Manager')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Helper to include Styles.html and JavaScript.html inside Dashboard.html.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Returns the active spreadsheet safely.
 */
function getActiveSpreadsheetSafe() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Gets or creates a sheet tab by name.
 */
function getOrCreateSheet(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  return sheet;
}

/**
 * Reads configuration values from the "Settings" sheet, falling back to DEFAULT_CONFIG.
 */
function getConfig() {
  const config = Object.assign({}, DEFAULT_CONFIG);
  const ss = getActiveSpreadsheetSafe();
  if (!ss) return config;

  const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!settingsSheet || settingsSheet.getLastRow() < 2) {
    return config;
  }

  const rows = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
  const keyMap = {};
  rows.forEach(function (row) {
    const key = String(row[0] || '').trim();
    if (key) {
      keyMap[key] = row[1];
    }
  });

  if (keyMap['Manager Name']) config.managerName = String(keyMap['Manager Name']).trim();
  if (keyMap['Manager Email']) config.managerEmail = String(keyMap['Manager Email']).trim();
  if (keyMap['Leadership Name']) config.leadershipName = String(keyMap['Leadership Name']).trim();
  if (keyMap['Leadership Email']) config.leadershipEmail = String(keyMap['Leadership Email']).trim();
  if (keyMap['Working Days Mode']) config.workingDaysMode = String(keyMap['Working Days Mode']).trim().toUpperCase();
  if (keyMap['Manager Alert Grace Minutes'] !== '' && keyMap['Manager Alert Grace Minutes'] !== undefined) {
    const mins = Number(keyMap['Manager Alert Grace Minutes']);
    if (!isNaN(mins) && mins >= 0) config.managerAlertGraceMinutes = mins;
  }
  if (keyMap['Leadership Escalation Working Days'] !== '' && keyMap['Leadership Escalation Working Days'] !== undefined) {
    const days = Number(keyMap['Leadership Escalation Working Days']);
    if (!isNaN(days) && days >= 0) config.leadershipEscalationWorkingDays = days;
  }
  if (keyMap['Leadership Escalation Time']) {
    const t = parseTimeCell(keyMap['Leadership Escalation Time']);
    config.leadershipEscalationTime = pad2(t.hours) + ':' + pad2(t.minutes);
  }
  if (keyMap['Web App URL']) config.webAppUrl = String(keyMap['Web App URL']).trim();
  if (keyMap['Send Real Emails'] !== '' && keyMap['Send Real Emails'] !== undefined) {
    const raw = String(keyMap['Send Real Emails']).trim().toUpperCase();
    config.sendRealEmails = (raw === 'TRUE' || raw === 'YES' || raw === '1');
  }
  if (keyMap['Demo Date Override']) {
    config.demoDateOverride = String(keyMap['Demo Date Override']).trim();
  }

  return config;
}

/**
 * Initializes all sheets, headers, validations, formatting, formulas, and sample tasks.
 * Safe to run multiple times: will NOT delete existing Task Master rows or Completion History.
 */
function setupSpreadsheet() {
  const ss = getActiveSpreadsheetSafe();

  setupSettingsSheet(ss);
  setupTaskMasterSheet(ss);
  setupEmployeePendingSheet(ss);
  setupCompletionHistorySheet(ss);
  setupEscalationLogSheet(ss);
  setupManagerDashboardSheet(ss);
  setupEmailLogSheet(ss);

  // Sync employee pending view from Task Master
  syncEmployeePendingSheet();

  // Remove default "Sheet1" if it is completely empty and other sheets exist
  const defaultSheet = ss.getSheetByName('Sheet1');
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  return { success: true, message: 'Allo Operations Spreadsheet initialized successfully.' };
}

/**
 * Builds the Settings sheet with configurable email and SLA fields.
 */
function setupSettingsSheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.SETTINGS);
  if (sheet.getLastRow() === 0) {
    const headers = ['Setting Key', 'Value', 'Description'];
    const rows = [
      ['Manager Name', DEFAULT_CONFIG.managerName, 'Display name of the Operations Manager'],
      ['Manager Email', DEFAULT_CONFIG.managerEmail, 'Email address for same-day overdue task alerts'],
      ['Leadership Name', DEFAULT_CONFIG.leadershipName, 'Display name for leadership escalation emails'],
      ['Leadership Email', DEFAULT_CONFIG.leadershipEmail, 'Email address for next-working-day escalations'],
      ['Working Days Mode', DEFAULT_CONFIG.workingDaysMode, 'MON-FRI (skips Sat/Sun) or MON-SAT (skips Sun only)'],
      ['Manager Alert Grace Minutes', DEFAULT_CONFIG.managerAlertGraceMinutes, 'Minutes after Due Time before manager alert is sent (0 = immediate)'],
      ['Leadership Escalation Working Days', DEFAULT_CONFIG.leadershipEscalationWorkingDays, 'Working days after manager alert before leadership escalation'],
      ['Leadership Escalation Time', DEFAULT_CONFIG.leadershipEscalationTime, '24-hour time (HH:MM) on the escalation day'],
      ['Web App URL', DEFAULT_CONFIG.webAppUrl, 'Optional deployed Web App URL for one-click acknowledgement links'],
      ['Send Real Emails', 'TRUE', 'TRUE to send emails via Gmail; FALSE to log only (dry run)'],
      ['Demo Date Override', '', 'Optional simulated date (YYYY-MM-DD HH:MM) for manual testing']
    ];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(2, 1, rows.length, 3).setValues(rows);
    styleHeaderRow(sheet, headers.length);
    sheet.setFrozenRows(1);

    // Dropdown for Working Days Mode and Send Real Emails
    const modeRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['MON-FRI', 'MON-SAT'], true)
      .build();
    sheet.getRange('B6').setDataValidation(modeRule);

    const emailBoolRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['TRUE', 'FALSE'], true)
      .build();
    sheet.getRange('B11').setDataValidation(emailBoolRule);

    sheet.setColumnWidth(1, 240);
    sheet.setColumnWidth(2, 260);
    sheet.setColumnWidth(3, 420);
  }
}

/**
 * Builds the Task Master sheet and seeds the 4 required dummy tasks if empty.
 */
function setupTaskMasterSheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.TASK_MASTER);
  const headers = [
    'Task ID',
    'Task Name',
    'Assigned Employee',
    'Employee Email',
    'Frequency',
    'Task Description',
    'Completion Type',
    'Due Date',
    'Due Time',
    'Task Status',
    'Last Completed Date',
    'Next Due Date',
    'Active/Inactive Status',
    'Current Cycle',
    'Cycle ID'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet, headers.length);
    sheet.setFrozenRows(1);

    const dummyRows = buildDefaultDummyTasks(getNow());
    sheet.getRange(2, 1, dummyRows.length, headers.length).setValues(dummyRows);
  }

  // Apply dropdown validations for easy manual editing
  const freqRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Daily', '7 Days', '15 Days', '30 Days'], true)
    .build();
  sheet.getRange('E2:E500').setDataValidation(freqRule);

  const compTypeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Daily Update', 'Ticket ID'], true)
    .build();
  sheet.getRange('G2:G500').setDataValidation(compTypeRule);

  const activeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Active', 'Inactive'], true)
    .build();
  sheet.getRange('M2:M500').setDataValidation(activeRule);

  applyStatusConditionalFormatting(sheet, 'J2:J500');
  autoSizeColumnsSafe(sheet, headers.length, 130);
  sheet.setColumnWidth(6, 280);
}

/**
 * Generates the 4 dummy tasks required by the assignment.
 */
function buildDefaultDummyTasks(referenceNow) {
  const config = getConfig();
  const today = dateOnly(referenceNow || new Date());
  const todayStr = formatDateYMD(today);

  const nextDaily = formatDateYMD(calculateNextDueDate(today, 'Daily', today, config.workingDaysMode));
  const next7 = formatDateYMD(calculateNextDueDate(today, '7 Days', today, config.workingDaysMode));
  const next15 = formatDateYMD(calculateNextDueDate(today, '15 Days', today, config.workingDaysMode));
  const next30 = formatDateYMD(calculateNextDueDate(today, '30 Days', today, config.workingDaysMode));

  return [
    [
      'TASK-001',
      'Daily Operations Update',
      'Employee A',
      'employee.a@example.com',
      'Daily',
      'Share daily operational status update in the team WhatsApp group.',
      'Daily Update',
      todayStr,
      '18:00',
      'Pending',
      '',
      nextDaily,
      'Active',
      1,
      'TASK-001-C1'
    ],
    [
      'TASK-002',
      'Portal Task A',
      'Employee B',
      'employee.b@example.com',
      '7 Days',
      'Complete weekly recurring portal workflow and log the generated Ticket ID.',
      'Ticket ID',
      todayStr,
      '17:00',
      'Pending',
      '',
      next7,
      'Active',
      1,
      'TASK-002-C1'
    ],
    [
      'TASK-003',
      'Portal Task B',
      'Employee C',
      'employee.c@example.com',
      '15 Days',
      'Complete bi-weekly portal reconciliation task and enter the Ticket ID.',
      'Ticket ID',
      todayStr,
      '17:00',
      'Pending',
      '',
      next15,
      'Active',
      1,
      'TASK-003-C1'
    ],
    [
      'TASK-004',
      'Portal Task C',
      'Employee D',
      'employee.d@example.com',
      '30 Days',
      'Complete monthly portal compliance audit and record the Ticket ID.',
      'Ticket ID',
      todayStr,
      '17:00',
      'Pending',
      '',
      next30,
      'Active',
      1,
      'TASK-004-C1'
    ]
  ];
}

/**
 * Builds the Employee Pending Tasks sheet (single-point completion interface).
 */
function setupEmployeePendingSheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.PENDING_TASKS);
  const headers = [
    'Task ID',
    'Cycle ID',
    'Assigned Employee',
    'Task Name',
    'Frequency',
    'Completion Type',
    'Due Date',
    'Due Time',
    'Current Status',
    'Required Action',
    'Ticket ID (For Portal Tasks)',
    'Daily Update / Completion Note',
    'Submit Completion',
    'Submission Feedback'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet, headers.length);
    sheet.setFrozenRows(1);
  }

  applyStatusConditionalFormatting(sheet, 'I2:I500');
  autoSizeColumnsSafe(sheet, headers.length, 130);
  sheet.setColumnWidth(10, 240);
  sheet.setColumnWidth(11, 170);
  sheet.setColumnWidth(12, 260);
  sheet.setColumnWidth(14, 260);
}

/**
 * Builds the Completion History sheet.
 */
function setupCompletionHistorySheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.COMPLETION_HISTORY);
  const headers = [
    'Completion ID',
    'Task ID',
    'Task Name',
    'Assigned Employee',
    'Completed By',
    'Completion Date and Time',
    'Ticket ID',
    'Completion Proof / Update',
    'Cycle Number',
    'Previous Due Date',
    'Next Due Date',
    'Completion Status',
    'Cycle ID'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet, headers.length);
    sheet.setFrozenRows(1);
  }

  autoSizeColumnsSafe(sheet, headers.length, 135);
  sheet.setColumnWidth(8, 260);
}

/**
 * Builds the Escalation Log sheet.
 */
function setupEscalationLogSheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.ESCALATION_LOG);
  const headers = [
    'Task ID',
    'Task Name',
    'Employee',
    'Original Due Date',
    'Manager Alert Date',
    'Manager Acknowledgement Status',
    'Manager Acknowledgement Date',
    'Leadership Escalation Date',
    'Escalation Status',
    'Last Notification Sent',
    'Notification Count',
    'Cycle ID',
    'Acknowledge Alert',
    'Manager Notes'
  ];

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet, headers.length);
    sheet.setFrozenRows(1);
  }

  const ackRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Pending Acknowledgement', 'Acknowledged'], true)
    .build();
  sheet.getRange('F2:F500').setDataValidation(ackRule);

  autoSizeColumnsSafe(sheet, headers.length, 145);
  sheet.setColumnWidth(9, 230);
  sheet.setColumnWidth(14, 220);
}

/**
 * Builds the Manager Dashboard sheet using live Google Sheets formulas.
 */
function setupManagerDashboardSheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.MANAGER_DASHBOARD);
  sheet.clear();

  // Title banner
  sheet.getRange('A1:F1').merge()
    .setValue('Allo Innoware - Manager Operations Dashboard')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 36);

  // Section 1: Summary Metrics (using COUNTIF / COUNTIFS formulas)
  sheet.getRange('A3:B3').merge().setValue('Operational Summary').setFontWeight('bold').setBackground('#e2e8f0');
  const kpiRows = [
    ['Total Active Tasks', '=COUNTIF(\'Task Master\'!M2:M500, "Active")'],
    ['Pending Tasks (Current Cycle)', '=COUNTIFS(\'Task Master\'!M2:M500, "Active", \'Task Master\'!J2:J500, "Pending")'],
    ['Completed Tasks (Current Cycle)', '=COUNTIFS(\'Task Master\'!M2:M500, "Active", \'Task Master\'!J2:J500, "Completed")'],
    ['Overdue Tasks', '=COUNTIFS(\'Task Master\'!M2:M500, "Active", \'Task Master\'!J2:J500, "Overdue")'],
    ['Tasks Awaiting Manager Acknowledgement', '=COUNTIFS(\'Escalation Log\'!F2:F500, "Pending Acknowledgement", \'Escalation Log\'!I2:I500, "<>Task Completed After Alert")'],
    ['Tasks Escalated to Leadership', '=COUNTIF(\'Escalation Log\'!I2:I500, "Escalated to Leadership")'],
    ['Total Historical Completions', '=COUNTA(\'Completion History\'!A2:A500)']
  ];
  sheet.getRange(4, 1, kpiRows.length, 2).setValues(kpiRows);
  sheet.getRange(4, 1, kpiRows.length, 1).setFontWeight('bold').setBackground('#f8fafc');
  sheet.getRange(4, 2, kpiRows.length, 1).setHorizontalAlignment('center').setFontWeight('bold');
  sheet.getRange(4, 1, kpiRows.length, 2).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // Section 2: Employee-Wise Pending Breakdown
  sheet.getRange('D3:H3').merge().setValue('Employee-Wise Task Summary').setFontWeight('bold').setBackground('#e2e8f0');
  const empHeaders = ['Employee', 'Pending', 'Overdue', 'Completed', 'Action Needed'];
  sheet.getRange(4, 4, 1, empHeaders.length).setValues([empHeaders]).setFontWeight('bold').setBackground('#f1f5f9');

  // Dynamic unique employees list from Task Master
  sheet.getRange('D5').setFormula('=IFERROR(UNIQUE(FILTER(\'Task Master\'!C2:C500, \'Task Master\'!C2:C500<>"", \'Task Master\'!M2:M500="Active")), "")');

  // Formulas for rows 5..14 (supports up to 10 employees out of the box)
  const empFormulaRows = [];
  for (let r = 5; r <= 14; r++) {
    empFormulaRows.push([
      '=IF(D' + r + '="", "", COUNTIFS(\'Task Master\'!$C$2:$C$500, D' + r + ', \'Task Master\'!$M$2:$M$500, "Active", \'Task Master\'!$J$2:$J$500, "Pending"))',
      '=IF(D' + r + '="", "", COUNTIFS(\'Task Master\'!$C$2:$C$500, D' + r + ', \'Task Master\'!$M$2:$M$500, "Active", \'Task Master\'!$J$2:$J$500, "Overdue"))',
      '=IF(D' + r + '="", "", COUNTIFS(\'Task Master\'!$C$2:$C$500, D' + r + ', \'Task Master\'!$M$2:$M$500, "Active", \'Task Master\'!$J$2:$J$500, "Completed"))',
      '=IF(D' + r + '="", "", E' + r + '+F' + r + ')'
    ]);
  }
  sheet.getRange(5, 5, empFormulaRows.length, 4).setValues(empFormulaRows);
  sheet.getRange(4, 4, 11, 5).setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

  // Section 3: Live Pending & Overdue Tasks Table
  sheet.getRange('A16:G16').merge()
    .setValue('Currently Pending & Overdue Tasks (Live View)')
    .setFontWeight('bold')
    .setBackground('#e2e8f0');
  const liveHeaders = ['Task ID', 'Task Name', 'Assigned Employee', 'Frequency', 'Due Date', 'Due Time', 'Status'];
  sheet.getRange(17, 1, 1, liveHeaders.length).setValues([liveHeaders]).setFontWeight('bold').setBackground('#f1f5f9');
  sheet.getRange('A18').setFormula(
    '=IFERROR(FILTER({\'Task Master\'!A2:C500, \'Task Master\'!E2:E500, \'Task Master\'!H2:J500}, \'Task Master\'!M2:M500="Active", (\'Task Master\'!J2:J500="Pending")+(\'Task Master\'!J2:J500="Overdue")), "All active tasks are currently completed.")'
  );

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 180);
  sheet.setColumnWidth(3, 150);
  sheet.setColumnWidth(4, 140);
  sheet.setColumnWidth(5, 110);
  sheet.setColumnWidth(6, 110);
  sheet.setColumnWidth(7, 120);
  sheet.setColumnWidth(8, 120);
}

/**
 * Builds the Email Log sheet so all sent emails and failures are recorded cleanly.
 */
function setupEmailLogSheet(ss) {
  const sheet = getOrCreateSheet(ss, SHEET_NAMES.EMAIL_LOG);
  const headers = ['Timestamp', 'Email Type', 'Reference / Cycle ID', 'Recipient', 'Subject', 'Status / Error'];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow(sheet, headers.length);
    sheet.setFrozenRows(1);
  }
  autoSizeColumnsSafe(sheet, headers.length, 150);
  sheet.setColumnWidth(5, 320);
  sheet.setColumnWidth(6, 260);
}

/**
 * Safely resets ONLY the 4 demo tasks (TASK-001 to TASK-004) and their escalation entries.
 * Does NOT erase historical completions for other tasks.
 */
function resetDemoData() {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = getOrCreateSheet(ss, SHEET_NAMES.TASK_MASTER);
  const demoIds = ['TASK-001', 'TASK-002', 'TASK-003', 'TASK-004'];

  // Preserve any custom tasks the user created outside TASK-001..TASK-004
  const preservedTasks = [];
  if (taskSheet.getLastRow() > 1) {
    const existing = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();
    existing.forEach(function (row) {
      const id = String(row[TASK_COL.TASK_ID] || '').trim();
      if (id && demoIds.indexOf(id) === -1 && id.indexOf('TEST-') !== 0) {
        preservedTasks.push(row);
      }
    });
    taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).clearContent();
  }

  const freshDemo = buildDefaultDummyTasks(getNow());
  const allRows = freshDemo.concat(preservedTasks);
  if (allRows.length > 0) {
    taskSheet.getRange(2, 1, allRows.length, 15).setValues(allRows);
  }

  // Remove escalation rows only for demo task IDs so real escalations remain intact
  const escSheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);
  if (escSheet && escSheet.getLastRow() > 1) {
    const escRows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).getValues();
    const keptEsc = escRows.filter(function (row) {
      const id = String(row[ESCALATION_COL.TASK_ID] || '').trim();
      return id && demoIds.indexOf(id) === -1 && id.indexOf('TEST-') !== 0;
    });
    escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).clearContent();
    if (keptEsc.length > 0) {
      escSheet.getRange(2, 1, keptEsc.length, 14).setValues(keptEsc);
    }
  }

  syncEmployeePendingSheet();
  return { success: true, message: 'Demo tasks (TASK-001 to TASK-004) reset safely without deleting custom task history.' };
}

/**
 * Helper menu action: sets TASK-002 due date to yesterday so you can watch alerts/escalations live.
 */
function setupDemoOverdueScenario() {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  if (!taskSheet || taskSheet.getLastRow() < 2) return;

  const yesterday = addCalendarDays(dateOnly(getNow()), -1);
  const rows = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][TASK_COL.TASK_ID]).trim() === 'TASK-002') {
      taskSheet.getRange(i + 2, TASK_COL.DUE_DATE + 1).setValue(formatDateYMD(yesterday));
      taskSheet.getRange(i + 2, TASK_COL.TASK_STATUS + 1).setValue('Pending');
      taskSheet.getRange(i + 2, TASK_COL.NEXT_DUE_DATE + 1).setValue(formatDateYMD(addCalendarDays(yesterday, 7)));
      break;
    }
  }
  runFullAutomationCycle();
}

/**
 * Installs time-driven and onEdit triggers without creating duplicates.
 */
function setupTriggers() {
  const ss = getActiveSpreadsheetSafe();
  const existingTriggers = ScriptApp.getProjectTriggers();

  let hasAutomationTrigger = false;
  let hasEditTrigger = false;

  existingTriggers.forEach(function (trigger) {
    const handler = trigger.getHandlerFunction();
    if (handler === 'runFullAutomationCycle') {
      if (hasAutomationTrigger) {
        ScriptApp.deleteTrigger(trigger); // clean up duplicate if any
      } else {
        hasAutomationTrigger = true;
      }
    } else if (handler === 'handleSheetEdit') {
      if (hasEditTrigger) {
        ScriptApp.deleteTrigger(trigger);
      } else {
        hasEditTrigger = true;
      }
    }
  });

  if (!hasAutomationTrigger) {
    ScriptApp.newTrigger('runFullAutomationCycle')
      .timeBased()
      .everyMinutes(15)
      .create();
  }

  if (!hasEditTrigger) {
    ScriptApp.newTrigger('handleSheetEdit')
      .forSpreadsheet(ss)
      .onEdit()
      .create();
  }

  return {
    success: true,
    message: 'Triggers verified/installed (15-minute automation check + instant sheet edit handler).'
  };
}

/**
 * Main scheduled automation runner. Safe to run repeatedly (idempotent).
 * Accepts an optional referenceNow Date for deterministic testing.
 */
function runFullAutomationCycle(referenceNow) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('Skipped automation cycle: could not acquire script lock.');
    return { success: false, message: 'Lock busy' };
  }

  try {
    const now = getNow(referenceNow);
    processRecurringTasks(now);
    updatePendingStatuses(now);
    syncEmployeePendingSheet();
    checkAndSendManagerAlerts(now);
    checkAndSendLeadershipEscalations(now);

    return {
      success: true,
      timestamp: formatDateTime(now),
      message: 'Automation cycle completed.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Installable onEdit trigger handler for single-point completion and manager acknowledgement in Sheets.
 */
function handleSheetEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  // Ignore header row
  if (row < 2) return;

  // 1. Employee Pending Tasks -> Submit Completion checkbox (Col M = 13)
  if (sheetName === SHEET_NAMES.PENDING_TASKS && col === PENDING_COL.SUBMIT_CHECKBOX + 1) {
    const checked = e.range.getValue() === true;
    if (!checked) return;

    const rowValues = sheet.getRange(row, 1, 1, 14).getValues()[0];
    const taskId = String(rowValues[PENDING_COL.TASK_ID] || '').trim();
    const ticketId = String(rowValues[PENDING_COL.TICKET_ID] || '').trim();
    const updateNote = String(rowValues[PENDING_COL.DAILY_UPDATE] || '').trim();
    const activeEmail = getActiveUserEmailSafe();
    const assignedName = String(rowValues[PENDING_COL.ASSIGNED_EMPLOYEE] || '').trim();
    const completedBy = activeEmail ? (assignedName + ' (' + activeEmail + ')') : assignedName;

    const result = completeTask({
      taskId: taskId,
      ticketId: ticketId,
      updateNote: updateNote,
      completedBy: completedBy
    });

    if (!result.success) {
      // Uncheck and show exact validation message right in the feedback cell
      sheet.getRange(row, PENDING_COL.SUBMIT_CHECKBOX + 1).setValue(false);
      sheet.getRange(row, PENDING_COL.FEEDBACK + 1).setValue('Error: ' + result.message);
    }
    return;
  }

  // 2. Escalation Log -> Acknowledge Alert checkbox (Col M = 13)
  if (sheetName === SHEET_NAMES.ESCALATION_LOG && col === ESCALATION_COL.ACK_CHECKBOX + 1) {
    const checked = e.range.getValue() === true;
    if (!checked) return;

    const rowValues = sheet.getRange(row, 1, 1, 14).getValues()[0];
    const cycleId = String(rowValues[ESCALATION_COL.CYCLE_ID] || '').trim();
    const notes = String(rowValues[ESCALATION_COL.MANAGER_NOTES] || '').trim();
    acknowledgeManagerAlert(cycleId, notes || 'Acknowledged in Escalation Log');
  }
}

/**
 * Menu fallback: processes any checked rows in Employee Pending Tasks even if edit trigger wasn't installed.
 */
function processCheckedCompletionsFromSheet() {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.PENDING_TASKS);
  if (!sheet || sheet.getLastRow() < 2) return { processed: 0, errors: [] };

  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
  let processed = 0;
  const errors = [];

  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (row[PENDING_COL.SUBMIT_CHECKBOX] === true) {
      const taskId = String(row[PENDING_COL.TASK_ID] || '').trim();
      const ticketId = String(row[PENDING_COL.TICKET_ID] || '').trim();
      const updateNote = String(row[PENDING_COL.DAILY_UPDATE] || '').trim();
      const assignedName = String(row[PENDING_COL.ASSIGNED_EMPLOYEE] || '').trim();
      const activeEmail = getActiveUserEmailSafe();
      const completedBy = activeEmail ? (assignedName + ' (' + activeEmail + ')') : assignedName;

      const res = completeTask({
        taskId: taskId,
        ticketId: ticketId,
        updateNote: updateNote,
        completedBy: completedBy
      });

      if (res.success) {
        processed++;
      } else {
        sheet.getRange(i + 2, PENDING_COL.SUBMIT_CHECKBOX + 1).setValue(false);
        sheet.getRange(i + 2, PENDING_COL.FEEDBACK + 1).setValue('Error: ' + res.message);
        errors.push(taskId + ': ' + res.message);
      }
    }
  }

  return { processed: processed, errors: errors };
}

// ============================================================================
// DATE, WORKING DAY, AND FORMATTING HELPERS
// ============================================================================

/**
 * Returns current Date, or simulated Date if passed or configured in Settings.
 */
function getNow(simulatedDate) {
  if (simulatedDate instanceof Date && !isNaN(simulatedDate.getTime())) {
    return new Date(simulatedDate.getTime());
  }
  if (typeof simulatedDate === 'string' && simulatedDate.trim()) {
    const parsed = parseDateTimeSafe(simulatedDate);
    if (parsed) return parsed;
  }

  // Avoid infinite recursion by reading Settings directly only when needed
  const ss = getActiveSpreadsheetSafe();
  if (ss) {
    const settingsSheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
    if (settingsSheet && settingsSheet.getLastRow() >= 2) {
      const rows = settingsSheet.getRange(2, 1, settingsSheet.getLastRow() - 1, 2).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0]).trim() === 'Demo Date Override' && rows[i][1]) {
          const overrideDate = parseDateTimeSafe(rows[i][1]);
          if (overrideDate) return overrideDate;
        }
      }
    }
  }
  return new Date();
}

/**
 * Strips the time component and returns local midnight Date.
 */
function dateOnly(d) {
  const parsed = (d instanceof Date) ? d : parseDateCell(d);
  if (!parsed) return null;
  return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

/**
 * Parses a date cell (Date object or YYYY-MM-DD string) safely in local time.
 */
function parseDateCell(val) {
  if (val === null || val === undefined || val === '') return null;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    return new Date(val.getFullYear(), val.getMonth(), val.getDate());
  }
  const str = String(val).trim();
  const match = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) {
    return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
  }
  const fallback = new Date(str);
  if (isNaN(fallback.getTime())) return null;
  return new Date(fallback.getFullYear(), fallback.getMonth(), fallback.getDate());
}

/**
 * Parses a time cell (Date object from Sheets time formatting or "17:00" / "5:00 PM").
 */
function parseTimeCell(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    return { hours: val.getHours(), minutes: val.getMinutes() };
  }
  const str = String(val || '').trim();
  if (!str) return { hours: 18, minutes: 0 };

  const ampmMatch = str.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
  if (ampmMatch) {
    let h = Number(ampmMatch[1]);
    const m = Number(ampmMatch[2]);
    const period = ampmMatch[3].toUpperCase();
    if (period === 'PM' && h < 12) h += 12;
    if (period === 'AM' && h === 12) h = 0;
    return { hours: h, minutes: m };
  }

  const match24 = str.match(/^(\d{1,2}):(\d{2})/);
  if (match24) {
    return { hours: Number(match24[1]), minutes: Number(match24[2]) };
  }

  return { hours: 18, minutes: 0 };
}

/**
 * Combines a date value and time value into a single Date object.
 */
function parseDateAndTime(dateVal, timeVal) {
  const d = parseDateCell(dateVal);
  if (!d) return null;
  const t = parseTimeCell(timeVal);
  return new Date(d.getFullYear(), d.getMonth(), d.getDate(), t.hours, t.minutes, 0);
}

/**
 * Parses a full timestamp string or Date object.
 */
function parseDateTimeSafe(val) {
  if (!val) return null;
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? null : new Date(val.getTime());
  }
  const str = String(val).trim();
  const match = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (match) {
    return new Date(
      Number(match[1]),
      Number(match[2]) - 1,
      Number(match[3]),
      Number(match[4] || 0),
      Number(match[5] || 0),
      Number(match[6] || 0)
    );
  }
  const d = new Date(str);
  return isNaN(d.getTime()) ? null : d;
}

/**
 * Adds N calendar days to a Date without mutating the original Date.
 */
function addCalendarDays(date, days) {
  const d = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  d.setDate(d.getDate() + days);
  return d;
}

/**
 * Returns true if the given Date is a working day according to workingDaysMode.
 * MON-FRI: Monday (1) through Friday (5)
 * MON-SAT: Monday (1) through Saturday (6)
 */
function isWorkingDay(date, workingDaysMode) {
  const day = date.getDay(); // 0 = Sunday, 6 = Saturday
  if (day === 0) return false;
  if (workingDaysMode !== 'MON-SAT' && day === 6) return false;
  return true;
}

/**
 * Advances forward by `workingDaysCount` working days.
 * If workingDaysCount is 0, returns dateOnly(startDate).
 */
function getNextWorkingDay(startDate, workingDaysMode, workingDaysCount) {
  const count = (workingDaysCount === undefined || workingDaysCount === null) ? 1 : Number(workingDaysCount);
  let cursor = dateOnly(startDate);
  if (count <= 0) return cursor;

  let moved = 0;
  while (moved < count) {
    cursor = addCalendarDays(cursor, 1);
    if (isWorkingDay(cursor, workingDaysMode)) {
      moved++;
    }
  }
  return cursor;
}

/**
 * Calculates the next due date for a recurring task.
 * - Daily: next working day after max(currentDueDate, completionDate).
 * - 7 Days / 15 Days / 30 Days: calendar-day cadence (+7, +15, +30) from currentDueDate,
 *   advancing by cycle steps if needed so the next due date is strictly after completionDate.
 */
function calculateNextDueDate(currentDueDate, frequency, completionDate, workingDaysMode) {
  const due = dateOnly(currentDueDate) || dateOnly(completionDate) || dateOnly(new Date());
  const completed = dateOnly(completionDate) || due;
  const freq = String(frequency || '').trim();

  if (freq === 'Daily') {
    const base = (completed.getTime() > due.getTime()) ? completed : due;
    return getNextWorkingDay(base, workingDaysMode, 1);
  }

  let intervalDays = 7;
  if (freq === '7 Days') intervalDays = 7;
  else if (freq === '15 Days') intervalDays = 15;
  else if (freq === '30 Days') intervalDays = 30;
  else {
    const numMatch = freq.match(/(\d+)/);
    if (numMatch) intervalDays = Number(numMatch[1]);
  }

  let candidate = addCalendarDays(due, intervalDays);
  while (candidate.getTime() <= completed.getTime()) {
    candidate = addCalendarDays(candidate, intervalDays);
  }
  return candidate;
}

function pad2(n) {
  return (n < 10 ? '0' : '') + n;
}

function formatDateYMD(val) {
  if (!val) return '';
  const d = (val instanceof Date) ? val : parseDateCell(val);
  if (!d || isNaN(d.getTime())) return String(val);
  return d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate());
}

function formatDateTime(val) {
  if (!val) return '';
  const d = (val instanceof Date) ? val : parseDateTimeSafe(val);
  if (!d || isNaN(d.getTime())) return String(val);
  return (
    d.getFullYear() + '-' + pad2(d.getMonth() + 1) + '-' + pad2(d.getDate()) +
    ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes()) + ':' + pad2(d.getSeconds())
  );
}

function formatTimeHM(val) {
  const t = parseTimeCell(val);
  return pad2(t.hours) + ':' + pad2(t.minutes);
}

function getActiveUserEmailSafe() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (err) {
    return '';
  }
}

function styleHeaderRow(sheet, colCount) {
  sheet.getRange(1, 1, 1, colCount)
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);
}

function autoSizeColumnsSafe(sheet, colCount, defaultWidth) {
  for (let c = 1; c <= colCount; c++) {
    sheet.setColumnWidth(c, defaultWidth);
  }
}

function applyStatusConditionalFormatting(sheet, rangeA1) {
  const range = sheet.getRange(rangeA1);
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Overdue')
      .setBackground('#fee2e2')
      .setFontColor('#991b1b')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Pending')
      .setBackground('#fef3c7')
      .setFontColor('#92400e')
      .setRanges([range])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Completed')
      .setBackground('#dcfce7')
      .setFontColor('#166534')
      .setRanges([range])
      .build()
  ];
  sheet.setConditionalFormatRules(rules);
}
