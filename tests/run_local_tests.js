/**
 * Local Node.js test harness for Allo Innoware - AI Operations Manager.
 *
 * Mocks Google Apps Script globals (SpreadsheetApp, MailApp, LockService, ScriptApp,
 * Session, HtmlService, Logger) in memory and executes the actual .gs source files
 * in a shared V8 VM context just like Google Apps Script.
 *
 * Run with: node tests/run_local_tests.js
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

// ============================================================================
// IN-MEMORY GOOGLE APPS SCRIPT MOCKS
// ============================================================================

function parseA1(a1, maxRows, maxCols) {
  const clean = String(a1).replace(/\$/g, '').trim();
  const parts = clean.split(':');
  function decodeCell(cellStr) {
    const m = cellStr.match(/^([A-Z]+)(\d*)$/i);
    if (!m) throw new Error('Invalid A1 notation: ' + a1);
    const colLetters = m[1].toUpperCase();
    let col = 0;
    for (let i = 0; i < colLetters.length; i++) {
      col = col * 26 + (colLetters.charCodeAt(i) - 64);
    }
    const row = m[2] ? Number(m[2]) : null;
    return { row, col };
  }
  const start = decodeCell(parts[0]);
  const end = parts[1] ? decodeCell(parts[1]) : start;
  return {
    row: start.row || 1,
    col: start.col,
    numRows: (end.row ? end.row - (start.row || 1) + 1 : Math.max(1, maxRows - (start.row || 1) + 1)),
    numCols: end.col - start.col + 1
  };
}

class MockRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet;
    this.row = row; // 1-based
    this.col = col; // 1-based
    this.numRows = numRows;
    this.numCols = numCols;
  }
  getSheet() { return this.sheet; }
  getRow() { return this.row; }
  getColumn() { return this.col; }
  getValue() { return this.sheet._getCell(this.row, this.col); }
  setValue(v) { this.sheet._setCell(this.row, this.col, v); return this; }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const rowArr = [];
      for (let c = 0; c < this.numCols; c++) {
        rowArr.push(this.sheet._getCell(this.row + r, this.col + c));
      }
      out.push(rowArr);
    }
    return out;
  }
  setValues(matrix) {
    for (let r = 0; r < matrix.length; r++) {
      for (let c = 0; c < matrix[r].length; c++) {
        this.sheet._setCell(this.row + r, this.col + c, matrix[r][c]);
      }
    }
    return this;
  }
  setFormula(f) { return this.setValue(f); }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      for (let c = 0; c < this.numCols; c++) {
        this.sheet._setCell(this.row + r, this.col + c, '');
      }
    }
    return this;
  }
  clearDataValidations() { return this; }
  setDataValidation() { return this; }
  merge() { return this; }
  setBackground() { return this; }
  setFontColor() { return this; }
  setFontSize() { return this; }
  setFontWeight() { return this; }
  setHorizontalAlignment() { return this; }
  setVerticalAlignment() { return this; }
  setBorder() { return this; }
}

class MockSheet {
  constructor(name) {
    this.name = name;
    this.grid = []; // 0-based rows of arrays
    this.conditionalRules = [];
    this.frozenRows = 0;
    this.colWidths = {};
    this.rowHeights = {};
  }
  getName() { return this.name; }
  _ensureRow(r1) {
    while (this.grid.length < r1) this.grid.push([]);
  }
  _getCell(r1, c1) {
    if (r1 - 1 >= this.grid.length) return '';
    const row = this.grid[r1 - 1];
    if (!row || c1 - 1 >= row.length) return '';
    const v = row[c1 - 1];
    return (v === undefined || v === null) ? '' : v;
  }
  _setCell(r1, c1, val) {
    this._ensureRow(r1);
    const row = this.grid[r1 - 1];
    while (row.length < c1) row.push('');
    row[c1 - 1] = val;
  }
  getLastRow() {
    for (let r = this.grid.length - 1; r >= 0; r--) {
      const row = this.grid[r];
      if (row && row.some((v) => v !== '' && v !== null && v !== undefined)) {
        return r + 1;
      }
    }
    return 0;
  }
  getRange(a1OrRow, col, numRows, numCols) {
    if (typeof a1OrRow === 'string') {
      const parsed = parseA1(a1OrRow, Math.max(1, this.getLastRow()), 20);
      return new MockRange(this, parsed.row, parsed.col, parsed.numRows, parsed.numCols);
    }
    return new MockRange(this, a1OrRow, col, numRows || 1, numCols || 1);
  }
  appendRow(arr) {
    const nextRow = this.getLastRow() + 1;
    this.getRange(nextRow, 1, 1, arr.length).setValues([arr]);
    return this;
  }
  clear() {
    this.grid = [];
    return this;
  }
  setFrozenRows(n) { this.frozenRows = n; }
  setColumnWidth(c, w) { this.colWidths[c] = w; }
  setRowHeight(r, h) { this.rowHeights[r] = h; }
  setConditionalFormatRules(rules) { this.conditionalRules = rules; }
}

class MockSpreadsheet {
  constructor() {
    this.sheets = [new MockSheet('Sheet1')];
  }
  getSheetByName(name) {
    return this.sheets.find((s) => s.name === name) || null;
  }
  insertSheet(name) {
    const s = new MockSheet(name);
    this.sheets.push(s);
    return s;
  }
  deleteSheet(sheet) {
    this.sheets = this.sheets.filter((s) => s !== sheet);
  }
  getSheets() { return this.sheets.slice(); }
}

function createGasContext() {
  const spreadsheet = new MockSpreadsheet();
  const sentEmails = [];
  const triggers = [];
  const logs = [];
  let failNextEmail = false;

  const builderStub = () => ({
    requireValueInList() { return this; },
    requireCheckbox() { return this; },
    whenTextEqualTo() { return this; },
    setBackground() { return this; },
    setFontColor() { return this; },
    setRanges() { return this; },
    build() { return {}; }
  });

  const context = {
    console,
    Date,
    Math,
    Number,
    String,
    Boolean,
    Array,
    Object,
    RegExp,
    Error,
    encodeURIComponent,
    decodeURIComponent,
    isNaN,
    SpreadsheetApp: {
      BorderStyle: { SOLID: 'SOLID' },
      getActiveSpreadsheet: () => spreadsheet,
      newDataValidation: builderStub,
      newConditionalFormatRule: builderStub,
      getUi: () => ({
        ButtonSet: { OK: 'OK' },
        createMenu: () => {
          const menu = {
            addItem() { return menu; },
            addSeparator() { return menu; },
            addToUi() {}
          };
          return menu;
        },
        alert() {}
      })
    },
    MailApp: {
      sendEmail: (recipient, subject, body) => {
        if (failNextEmail) {
          failNextEmail = false;
          throw new Error('Simulated SMTP/Quota error');
        }
        sentEmails.push({ recipient, subject, body });
      }
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => true,
        releaseLock: () => {}
      })
    },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => {
        const idx = triggers.indexOf(t);
        if (idx !== -1) triggers.splice(idx, 1);
      },
      newTrigger: (handlerName) => {
        const tObj = {
          handler: handlerName,
          getHandlerFunction: () => handlerName,
          timeBased() { return this; },
          everyMinutes() { return this; },
          forSpreadsheet() { return this; },
          onEdit() { return this; },
          create() { triggers.push(tObj); return tObj; }
        };
        return tObj;
      }
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => 'operator@example.com' })
    },
    HtmlService: {
      XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' },
      createTemplateFromFile: (name) => ({
        initialPage: '',
        initialNotice: '',
        evaluate() {
          const self = this;
          return {
            _title: '',
            _page: self.initialPage,
            _notice: self.initialNotice,
            setTitle(t) { this._title = t; return this; },
            setXFrameOptionsMode() { return this; },
            getContent() { return '<html>' + name + '</html>'; }
          };
        }
      }),
      createHtmlOutputFromFile: (name) => ({
        getContent: () => '/* ' + name + ' */'
      })
    },
    Logger: {
      log: (msg) => logs.push(String(msg))
    },
    __testHooks: {
      spreadsheet,
      sentEmails,
      triggers,
      logs,
      setFailNextEmail: (v) => { failNextEmail = v; }
    }
  };

  vm.createContext(context);

  const gasDir = path.join(__dirname, '..', 'gas');
  ['Code.gs', 'TaskManager.gs', 'Notification.gs', 'Tests.gs'].forEach((file) => {
    const src = fs.readFileSync(path.join(gasDir, file), 'utf8');
    vm.runInContext(src, context, { filename: file });
  });

  return context;
}

// ============================================================================
// RUN ALL TESTS
// ============================================================================

function main() {
  const ctx = createGasContext();

  console.log('1. Running setupSpreadsheet()...');
  const setupRes = ctx.setupSpreadsheet();
  assert.strictEqual(setupRes.success, true);

  // Verify Sheet1 was removed and all 7 operational tabs exist
  const sheetNames = ctx.__testHooks.spreadsheet.getSheets().map((s) => s.getName());
  [
    'Task Master',
    'Employee Pending Tasks',
    'Completion History',
    'Manager Dashboard',
    'Escalation Log',
    'Settings',
    'Email Log'
  ].forEach((expected) => {
    assert(sheetNames.includes(expected), 'Missing sheet: ' + expected);
  });
  assert(!sheetNames.includes('Sheet1'), 'Default empty Sheet1 should be removed');

  console.log('2. Running 8 Assignment Tests (Tests.gs)...');
  const report = ctx.runAllTests();
  console.log(report.summaryText);
  assert.strictEqual(report.allPassed, true, 'All 8 assignment tests must pass');

  console.log('3. Running additional validation, trigger, email-failure & UI data checks...');

  // A. Trigger idempotency: running setupTriggers() 3 times creates exactly 2 triggers (time + onEdit)
  ctx.setupTriggers();
  ctx.setupTriggers();
  ctx.setupTriggers();
  assert.strictEqual(ctx.__testHooks.triggers.length, 2, 'setupTriggers must not create duplicate triggers');

  // B. Validation checks: invalid task ID, inactive task, missing employee email handled gracefully
  const invalidRes = ctx.completeTask({ taskId: 'TASK-999', ticketId: 'X' });
  assert.strictEqual(invalidRes.success, false);

  // Mark TASK-004 Inactive and verify it does NOT generate cycles or alerts
  const taskSheet = ctx.__testHooks.spreadsheet.getSheetByName('Task Master');
  taskSheet.getRange(5, 13).setValue('Inactive'); // row 5 = TASK-004, col 13 = Active/Inactive
  ctx.updatePendingStatuses('2026-12-10 18:00:00');
  assert.strictEqual(taskSheet.getRange(5, 10).getValue(), 'Inactive');

  // C. Real email sending + email failure logging
  ctx.resetDemoData();
  ctx.__testHooks.setFailNextEmail(true);
  ctx.sendEmailSafe('bad-email', 'Test Fail', 'Body', 'Manager Alert', 'REF-1'); // invalid format
  ctx.sendEmailSafe('valid@example.com', 'Test MailApp Error', 'Body', 'Manager Alert', 'REF-2'); // simulated MailApp exception
  const emailLog = ctx.__testHooks.spreadsheet.getSheetByName('Email Log');
  const emailLogRows = emailLog.getRange(2, 1, emailLog.getLastRow() - 1, 6).getValues();
  assert(emailLogRows.some((r) => String(r[5]).includes('FAILED: Invalid or missing recipient')));
  assert(emailLogRows.some((r) => String(r[5]).includes('FAILED: Simulated SMTP/Quota error')));

  // D. Web App doGet + getAppData check
  const appData = ctx.getAppData();
  assert.strictEqual(appData.summary.totalActive, 4);
  assert.strictEqual(appData.employees.length, 4);

  // E. Simulate TASK-002 overdue, trigger real-mode dry/sent alert, and acknowledge via doGet URL param
  ctx.setupDemoOverdueScenario();
  const escSheet = ctx.__testHooks.spreadsheet.getSheetByName('Escalation Log');
  assert(escSheet.getLastRow() >= 2, 'setupDemoOverdueScenario should alert TASK-002');
  const doGetOut = ctx.doGet({ parameter: { action: 'ack', cycleId: 'TASK-002-C1' } });
  assert(doGetOut._notice.includes('Manager acknowledgement recorded'), 'doGet ack link should acknowledge alert');

  // F. Simulate handleSheetEdit checkbox triggers for both Employee Pending Tasks & Escalation Log
  ctx.resetDemoData();
  const pendingSheet = ctx.__testHooks.spreadsheet.getSheetByName('Employee Pending Tasks');
  // Find TASK-002 row in Employee Pending Tasks
  const pRows = pendingSheet.getRange(2, 1, pendingSheet.getLastRow() - 1, 14).getValues();
  const task2Idx = pRows.findIndex((r) => r[0] === 'TASK-002');
  assert(task2Idx !== -1, 'TASK-002 should be in Employee Pending Tasks');
  const pRowNum = task2Idx + 2;

  // Missing Ticket ID -> checkbox unchecks and feedback explains error
  pendingSheet.getRange(pRowNum, 11).setValue('');
  pendingSheet.getRange(pRowNum, 13).setValue(true);
  ctx.handleSheetEdit({ range: pendingSheet.getRange(pRowNum, 13) });
  assert.strictEqual(pendingSheet.getRange(pRowNum, 13).getValue(), false);
  assert(String(pendingSheet.getRange(pRowNum, 14).getValue()).includes('Ticket ID is mandatory'));

  // Valid Ticket ID -> checkbox completes task
  pendingSheet.getRange(pRowNum, 11).setValue('TKT-EDIT-101');
  pendingSheet.getRange(pRowNum, 13).setValue(true);
  ctx.handleSheetEdit({ range: pendingSheet.getRange(pRowNum, 13) });
  assert.strictEqual(pendingSheet.getRange(pRowNum, 9).getValue(), 'Completed');

  // G. resetDemoData preserves unrelated custom history
  const histSheet = ctx.__testHooks.spreadsheet.getSheetByName('Completion History');
  const beforeHistCount = histSheet.getLastRow();
  ctx.resetDemoData();
  assert.strictEqual(histSheet.getLastRow(), beforeHistCount, 'resetDemoData must not erase Completion History');

  console.log('\nALL LOCAL TESTS AND VALIDATIONS PASSED SUCCESSFULLY!');
}

main();
