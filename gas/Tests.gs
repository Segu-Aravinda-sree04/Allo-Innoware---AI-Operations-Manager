/**
 * Allo Innoware - AI Operations Manager
 * Tests.gs: Automated test suite demonstrating all 8 assignment requirements.
 *
 * Uses isolated "TEST-*" Task IDs and simulated timestamps so tests can run safely
 * without waiting 7/15/30 days and without erasing actual production task history.
 */

/**
 * Menu wrapper so users can run all 8 tests from the "Allo Operations" menu.
 */
function runAllTestsMenu() {
  const report = runAllTests();
  const ui = SpreadsheetApp.getUi();
  ui.alert(
    'Allo Operations - Test Results',
    report.summaryText,
    ui.ButtonSet.OK
  );
}

/**
 * Executes all 8 assignment test cases and returns a structured pass/fail report.
 */
function runAllTests() {
  const ss = getActiveSpreadsheetSafe();
  if (!ss.getSheetByName(SHEET_NAMES.TASK_MASTER)) {
    setupSpreadsheet();
  }

  // Temporarily set "Send Real Emails" to FALSE in Settings during automated tests
  // so test runs record emails in Email Log without bouncing example.com emails.
  const prevSendEmails = setSettingValueTemp('Send Real Emails', 'FALSE');
  cleanupTestRows();

  const results = [];
  const tests = [
    { name: 'Test 1 - Recurring Cycle (7/15/30 Days)', fn: test1_RecurringCycle },
    { name: 'Test 2 - Single-Point Completion', fn: test2_SinglePointCompletion },
    { name: 'Test 3 - Daily Task Without Ticket ID', fn: test3_DailyTask },
    { name: 'Test 4 - Same-Day Manager Alert', fn: test4_SameDayManagerAlert },
    { name: 'Test 5 - Manager Acknowledgement', fn: test5_ManagerAcknowledgement },
    { name: 'Test 6 - Leadership Escalation', fn: test6_LeadershipEscalation },
    { name: 'Test 7 - Escalation Timing & SLA Sequence', fn: test7_EscalationTiming },
    { name: 'Test 8 - No Duplicate Alerts, Cycles, or Completions', fn: test8_NoDuplicates }
  ];

  try {
    tests.forEach(function (t) {
      try {
        const detail = t.fn();
        results.push({ name: t.name, passed: true, detail: detail });
      } catch (err) {
        results.push({
          name: t.name,
          passed: false,
          detail: err && err.message ? err.message : String(err)
        });
      }
    });
  } finally {
    cleanupTestRows();
    syncEmployeePendingSheet();
    setSettingValueTemp('Send Real Emails', prevSendEmails);
  }

  const passedCount = results.filter(function (r) { return r.passed; }).length;
  const lines = results.map(function (r) {
    return (r.passed ? '[PASS] ' : '[FAIL] ') + r.name + ' -> ' + r.detail;
  });
  const summaryText = passedCount + '/' + results.length + ' tests passed.\n\n' + lines.join('\n');

  Logger.log(summaryText);
  return {
    passedCount: passedCount,
    totalCount: results.length,
    allPassed: passedCount === results.length,
    results: results,
    summaryText: summaryText
  };
}

// ============================================================================
// INDIVIDUAL TEST CASES (TESTS 1 - 8)
// ============================================================================

function test1_RecurringCycle() {
  insertTestTask({
    taskId: 'TEST-7D-01',
    taskName: 'Test Portal 7-Day Task',
    employee: 'Test Employee B',
    email: 'test.b@example.com',
    frequency: '7 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-01',
    dueTime: '17:00'
  });

  // Complete Cycle 1 on 2026-12-01
  const res = completeTask({
    taskId: 'TEST-7D-01',
    ticketId: 'TKT-7001',
    completedBy: 'Test Employee B'
  }, '2026-12-01 15:00:00');

  assertTrue(res.success, 'Cycle 1 completion failed: ' + res.message);
  assertEqual(res.nextDueDate, '2026-12-08', 'Next due date should be +7 calendar days');

  let taskRow = findTaskRow('TEST-7D-01');
  assertEqual(taskRow[TASK_COL.TASK_STATUS], 'Completed', 'Cycle 1 status should be Completed');
  assertEqual(Number(taskRow[TASK_COL.CURRENT_CYCLE]), 1, 'Cycle number stays 1 until due date arrives');

  // Simulate advancing to 2026-12-08 and running recurring check
  processRecurringTasks('2026-12-08 09:00:00');
  taskRow = findTaskRow('TEST-7D-01');
  assertEqual(Number(taskRow[TASK_COL.CURRENT_CYCLE]), 2, 'Current cycle should advance to 2');
  assertEqual(taskRow[TASK_COL.CYCLE_ID], 'TEST-7D-01-C2', 'Cycle ID should advance to TEST-7D-01-C2');
  assertEqual(formatDateYMD(taskRow[TASK_COL.DUE_DATE]), '2026-12-08', 'New Due Date should be 2026-12-08');
  assertEqual(formatDateYMD(taskRow[TASK_COL.NEXT_DUE_DATE]), '2026-12-15', 'Upcoming Next Due Date should be 2026-12-15');
  assertEqual(taskRow[TASK_COL.TASK_STATUS], 'Pending', 'Cycle 2 should open as Pending');

  // Also verify 15-day and 30-day calendar math
  const next15 = formatDateYMD(calculateNextDueDate('2026-12-01', '15 Days', '2026-12-01', 'MON-FRI'));
  const next30 = formatDateYMD(calculateNextDueDate('2026-12-01', '30 Days', '2026-12-01', 'MON-FRI'));
  assertEqual(next15, '2026-12-16', '15-day cadence should add 15 calendar days');
  assertEqual(next30, '2026-12-31', '30-day cadence should add 30 calendar days');

  return 'Cycle 1 closed, Cycle 2 opened automatically on 2026-12-08 (plus 15d/30d verified).';
}

function test2_SinglePointCompletion() {
  insertTestTask({
    taskId: 'TEST-SPC-01',
    taskName: 'Test Single Point Portal Task',
    employee: 'Test Employee B',
    email: 'test.b@example.com',
    frequency: '15 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-01',
    dueTime: '17:00'
  });

  syncEmployeePendingSheet();

  const ss = getActiveSpreadsheetSafe();
  const pendingSheet = ss.getSheetByName(SHEET_NAMES.PENDING_TASKS);
  const pRows = pendingSheet.getRange(2, 1, pendingSheet.getLastRow() - 1, 14).getValues();

  let pRowIndex = -1;
  for (let i = 0; i < pRows.length; i++) {
    if (String(pRows[i][PENDING_COL.TASK_ID]).trim() === 'TEST-SPC-01') {
      pRowIndex = i + 2;
      break;
    }
  }
  assertTrue(pRowIndex !== -1, 'TEST-SPC-01 should appear in Employee Pending Tasks');

  // Employee enters Ticket ID and checks Submit in the single pending sheet
  pendingSheet.getRange(pRowIndex, PENDING_COL.TICKET_ID + 1).setValue('TKT-SPC-99');
  pendingSheet.getRange(pRowIndex, PENDING_COL.SUBMIT_CHECKBOX + 1).setValue(true);

  const sheetResult = processCheckedCompletionsFromSheet();
  assertEqual(sheetResult.processed, 1, 'Checked row should be processed');

  const histRow = findHistoryByCycleId('TEST-SPC-01-C1');
  assertTrue(histRow !== null, 'Completion History should automatically record TEST-SPC-01-C1');
  assertEqual(histRow[HISTORY_COL.TICKET_ID], 'TKT-SPC-99', 'Ticket ID should match employee single-point input');

  const taskRow = findTaskRow('TEST-SPC-01');
  assertEqual(taskRow[TASK_COL.TASK_STATUS], 'Completed', 'Task Master should automatically become Completed');

  return 'Completed from Employee Pending Tasks alone; Completion History & Task Master updated automatically.';
}

function test3_DailyTask() {
  // Use Friday 2026-12-04 so we also test working-day weekend skipping (Mon 2026-12-07)
  insertTestTask({
    taskId: 'TEST-DAY-01',
    taskName: 'Test Daily Operations Update',
    employee: 'Test Employee A',
    email: 'test.a@example.com',
    frequency: 'Daily',
    completionType: 'Daily Update',
    dueDate: '2026-12-04',
    dueTime: '18:00'
  });

  // Submitting without a daily update confirmation should fail validation
  const badRes = completeTask({
    taskId: 'TEST-DAY-01',
    ticketId: '',
    updateNote: ''
  }, '2026-12-04 17:30:00');
  assertTrue(!badRes.success, 'Daily task without update confirmation should be rejected');

  // Submitting with WhatsApp update note and NO Ticket ID should succeed
  const okRes = completeTask({
    taskId: 'TEST-DAY-01',
    ticketId: '',
    updateNote: 'Shared daily status update in team WhatsApp group.'
  }, '2026-12-04 17:35:00');
  assertTrue(okRes.success, 'Daily task completion should succeed without Ticket ID');
  assertEqual(okRes.nextDueDate, '2026-12-07', 'Friday daily task should skip Sat/Sun and become due Monday 2026-12-07');

  const histRow = findHistoryByCycleId('TEST-DAY-01-C1');
  assertTrue(histRow !== null, 'Daily task completion should be recorded in Completion History');
  assertEqual(histRow[HISTORY_COL.TICKET_ID], 'N/A (Daily Update)', 'Ticket ID should be marked N/A for daily task');
  assertTrue(
    String(histRow[HISTORY_COL.COMPLETION_PROOF]).indexOf('WhatsApp') !== -1,
    'WhatsApp update text should be stored in Completion Proof'
  );

  return 'Daily task completed without Ticket ID; weekend skipped to next working day (2026-12-07).';
}

function test4_SameDayManagerAlert() {
  insertTestTask({
    taskId: 'TEST-ALT-01',
    taskName: 'Test Alert Portal Task',
    employee: 'Test Employee C',
    email: 'test.c@example.com',
    frequency: '7 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-01',
    dueTime: '17:00'
  });

  // Before deadline (16:00) -> Pending, no alert
  runFullAutomationCycle('2026-12-01 16:00:00');
  let taskRow = findTaskRow('TEST-ALT-01');
  assertEqual(taskRow[TASK_COL.TASK_STATUS], 'Pending', 'Task should still be Pending at 16:00');
  assertTrue(findEscalationByCycleId('TEST-ALT-01-C1') === null, 'No alert should exist before deadline');

  // Same day after deadline (17:15) -> Overdue, Manager Alert sent
  runFullAutomationCycle('2026-12-01 17:15:00');
  taskRow = findTaskRow('TEST-ALT-01');
  assertEqual(taskRow[TASK_COL.TASK_STATUS], 'Overdue', 'Task should become Overdue at 17:15');

  const escRow = findEscalationByCycleId('TEST-ALT-01-C1');
  assertTrue(escRow !== null, 'Escalation Log entry should be created on same-day overdue');
  assertEqual(escRow[ESCALATION_COL.ESCALATION_STATUS], 'Alert Sent - Awaiting Acknowledgement', 'Status should await ack');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 1, 'Notification Count should be 1');

  return 'Same-day manager alert generated at 17:15 after 17:00 deadline.';
}

function test5_ManagerAcknowledgement() {
  insertTestTask({
    taskId: 'TEST-ACK-01',
    taskName: 'Test Ack Task',
    employee: 'Test Employee B',
    email: 'test.b@example.com',
    frequency: '7 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-01',
    dueTime: '17:00'
  });

  runFullAutomationCycle('2026-12-01 17:20:00');
  let escRow = findEscalationByCycleId('TEST-ACK-01-C1');
  assertTrue(escRow !== null, 'Manager alert should exist before acknowledgement');

  // Manager acknowledges alert
  const ackRes = acknowledgeManagerAlert('TEST-ACK-01-C1', 'Followed up with Employee B', '2026-12-01 18:00:00');
  assertTrue(ackRes.success, 'Acknowledgement should succeed');

  escRow = findEscalationByCycleId('TEST-ACK-01-C1');
  assertEqual(escRow[ESCALATION_COL.ACK_STATUS], 'Acknowledged', 'Ack status should be Acknowledged');
  assertTrue(Boolean(escRow[ESCALATION_COL.ACK_DATE]), 'Ack date/time should be captured');
  assertEqual(escRow[ESCALATION_COL.ESCALATION_STATUS], 'Acknowledged - Task Still Pending', 'Should distinguish ack while pending');

  // Now employee completes the task after alert
  const compRes = completeTask({
    taskId: 'TEST-ACK-01',
    ticketId: 'TKT-ACK-55'
  }, '2026-12-01 19:00:00');
  assertTrue(compRes.success, 'Task completion after alert should succeed');

  escRow = findEscalationByCycleId('TEST-ACK-01-C1');
  assertEqual(escRow[ESCALATION_COL.ESCALATION_STATUS], 'Task Completed After Alert', 'Escalation status should update on completion');

  return 'Manager acknowledgement captured and post-alert task completion updated Escalation Log.';
}

function test6_LeadershipEscalation() {
  insertTestTask({
    taskId: 'TEST-ESC-01',
    taskName: 'Test Escalation Task',
    employee: 'Test Employee D',
    email: 'test.d@example.com',
    frequency: '30 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-01', // Tuesday
    dueTime: '17:00'
  });

  // Same day alert
  runFullAutomationCycle('2026-12-01 17:30:00');
  let escRow = findEscalationByCycleId('TEST-ESC-01-C1');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 1, 'Manager alert sent on 2026-12-01');

  // Next working day (Wednesday 2026-12-02) after 10:00 SLA -> Leadership Escalation
  runFullAutomationCycle('2026-12-02 10:15:00');
  escRow = findEscalationByCycleId('TEST-ESC-01-C1');
  assertEqual(escRow[ESCALATION_COL.ESCALATION_STATUS], 'Escalated to Leadership', 'Should escalate to leadership');
  assertTrue(Boolean(escRow[ESCALATION_COL.LEADERSHIP_ESCALATION_DATE]), 'Leadership escalation timestamp should be saved');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 2, 'Notification Count should increment to 2');

  return 'Unresolved task escalated to leadership on next working day after configured SLA.';
}

function test7_EscalationTiming() {
  // Test Friday due date (2026-12-04 17:00) -> skips weekend -> escalates Monday 2026-12-07 10:00
  insertTestTask({
    taskId: 'TEST-SLA-01',
    taskName: 'Test Weekend SLA Task',
    employee: 'Test Employee C',
    email: 'test.c@example.com',
    frequency: '15 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-04', // Friday
    dueTime: '17:00'
  });

  // 1. Friday 16:59 -> Pending, 0 notifications
  runFullAutomationCycle('2026-12-04 16:59:00');
  assertTrue(findEscalationByCycleId('TEST-SLA-01-C1') === null, 'No alert before Friday 17:00');

  // 2. Friday 17:05 -> Manager Alert (Count = 1)
  runFullAutomationCycle('2026-12-04 17:05:00');
  let escRow = findEscalationByCycleId('TEST-SLA-01-C1');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 1, 'Manager alert fires Friday at 17:05');

  // 3. Saturday 11:00 & Sunday 11:00 -> Must NOT escalate on weekend
  runFullAutomationCycle('2026-12-05 11:00:00');
  runFullAutomationCycle('2026-12-06 11:00:00');
  escRow = findEscalationByCycleId('TEST-SLA-01-C1');
  assertEqual(escRow[ESCALATION_COL.ESCALATION_STATUS], 'Alert Sent - Awaiting Acknowledgement', 'Should not escalate on weekend');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 1, 'Count remains 1 over weekend');

  // 4. Monday 09:30 (before 10:00 SLA) -> Still 1
  runFullAutomationCycle('2026-12-07 09:30:00');
  escRow = findEscalationByCycleId('TEST-SLA-01-C1');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 1, 'Should not escalate before 10:00 on Monday');

  // 5. Monday 10:05 -> Escalates to Leadership (Count = 2)
  runFullAutomationCycle('2026-12-07 10:05:00');
  escRow = findEscalationByCycleId('TEST-SLA-01-C1');
  assertEqual(escRow[ESCALATION_COL.ESCALATION_STATUS], 'Escalated to Leadership', 'Should escalate Monday after 10:00');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 2, 'Count becomes 2 on Monday escalation');

  return 'SLA sequence verified: Fri 17:05 alert -> skipped weekend -> Mon 10:05 leadership escalation.';
}

function test8_NoDuplicates() {
  insertTestTask({
    taskId: 'TEST-DUP-01',
    taskName: 'Test Deduplication Task',
    employee: 'Test Employee B',
    email: 'test.b@example.com',
    frequency: '7 Days',
    completionType: 'Ticket ID',
    dueDate: '2026-12-01',
    dueTime: '17:00'
  });

  // Run automation 3 times after overdue
  runFullAutomationCycle('2026-12-01 17:10:00');
  runFullAutomationCycle('2026-12-01 17:30:00');
  runFullAutomationCycle('2026-12-01 18:00:00');

  assertEqual(countEscalationRowsForCycle('TEST-DUP-01-C1'), 1, 'Should create only 1 Escalation Log row');
  let escRow = findEscalationByCycleId('TEST-DUP-01-C1');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 1, 'Should send only 1 Manager Alert');

  // Run automation 3 times after escalation threshold
  runFullAutomationCycle('2026-12-02 10:10:00');
  runFullAutomationCycle('2026-12-02 10:30:00');
  runFullAutomationCycle('2026-12-02 11:00:00');

  escRow = findEscalationByCycleId('TEST-DUP-01-C1');
  assertEqual(Number(escRow[ESCALATION_COL.NOTIFICATION_COUNT]), 2, 'Should send only 1 Leadership Escalation (total 2)');

  // Complete task once, then attempt duplicate completion
  const firstComp = completeTask({ taskId: 'TEST-DUP-01', ticketId: 'TKT-DUP-1' }, '2026-12-02 12:00:00');
  assertTrue(firstComp.success, 'First completion should succeed');

  const secondComp = completeTask({ taskId: 'TEST-DUP-01', ticketId: 'TKT-DUP-2' }, '2026-12-02 12:05:00');
  assertTrue(!secondComp.success, 'Second completion for same cycle must be rejected');
  assertEqual(countHistoryRowsForCycle('TEST-DUP-01-C1'), 1, 'Only 1 completion history entry allowed per cycle');

  // Run recurring cycle generation multiple times on Next Due Date (2026-12-08)
  runFullAutomationCycle('2026-12-08 09:00:00');
  runFullAutomationCycle('2026-12-08 09:15:00');
  runFullAutomationCycle('2026-12-08 09:30:00');
  const taskRow = findTaskRow('TEST-DUP-01');
  assertEqual(Number(taskRow[TASK_COL.CURRENT_CYCLE]), 2, 'Cycle should increment once to Cycle 2, not 3 or 4');

  return 'Zero duplicate alerts, escalations, completion records, or task cycles across repeated runs.';
}

// ============================================================================
// TEST HELPERS & ASSERTIONS
// ============================================================================

function insertTestTask(spec) {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  const config = getConfig();
  const due = parseDateCell(spec.dueDate);
  const nextDue = calculateNextDueDate(due, spec.frequency, due, config.workingDaysMode);

  taskSheet.appendRow([
    spec.taskId,
    spec.taskName,
    spec.employee,
    spec.email,
    spec.frequency,
    'Automated test task',
    spec.completionType,
    formatDateYMD(due),
    spec.dueTime,
    'Pending',
    '',
    formatDateYMD(nextDue),
    'Active',
    1,
    spec.taskId + '-C1'
  ]);
}

function findTaskRow(taskId) {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 15).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][TASK_COL.TASK_ID]).trim() === taskId) return rows[i];
  }
  return null;
}

function findHistoryByCycleId(cycleId) {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.COMPLETION_HISTORY);
  if (!sheet || sheet.getLastRow() < 2) return null;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 13).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][HISTORY_COL.CYCLE_ID]).trim() === cycleId) return rows[i];
  }
  return null;
}

function countHistoryRowsForCycle(cycleId) {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.COMPLETION_HISTORY);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 13).getValues();
  let count = 0;
  rows.forEach(function (r) {
    if (String(r[HISTORY_COL.CYCLE_ID]).trim() === cycleId) count++;
  });
  return count;
}

function findEscalationByCycleId(cycleId) {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);
  if (!sheet || sheet.getLastRow() < 2) return null;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][ESCALATION_COL.CYCLE_ID]).trim() === cycleId) return rows[i];
  }
  return null;
}

function countEscalationRowsForCycle(cycleId) {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 14).getValues();
  let count = 0;
  rows.forEach(function (r) {
    if (String(r[ESCALATION_COL.CYCLE_ID]).trim() === cycleId) count++;
  });
  return count;
}

/**
 * Removes ONLY rows whose Task ID starts with "TEST-" so production data is never touched.
 */
function cleanupTestRows() {
  const ss = getActiveSpreadsheetSafe();
  deleteRowsByPrefix(ss.getSheetByName(SHEET_NAMES.TASK_MASTER), 15, TASK_COL.TASK_ID, 'TEST-');
  deleteRowsByPrefix(ss.getSheetByName(SHEET_NAMES.COMPLETION_HISTORY), 13, HISTORY_COL.TASK_ID, 'TEST-');
  deleteRowsByPrefix(ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG), 14, ESCALATION_COL.TASK_ID, 'TEST-');
  deleteRowsByPrefix(ss.getSheetByName(SHEET_NAMES.EMAIL_LOG), 6, 2, 'TEST-');
}

function deleteRowsByPrefix(sheet, colCount, idColIndex, prefix) {
  if (!sheet || sheet.getLastRow() < 2) return;
  const rowCount = sheet.getLastRow() - 1;
  const rows = sheet.getRange(2, 1, rowCount, colCount).getValues();
  const kept = rows.filter(function (r) {
    const val = String(r[idColIndex] || '').trim();
    return val !== '' && val.indexOf(prefix) !== 0;
  });
  sheet.getRange(2, 1, rowCount, colCount).clearContent();
  if (kept.length > 0) {
    sheet.getRange(2, 1, kept.length, colCount).setValues(kept);
  }
}

function setSettingValueTemp(keyName, newValue) {
  const ss = getActiveSpreadsheetSafe();
  const sheet = ss.getSheetByName(SHEET_NAMES.SETTINGS);
  if (!sheet || sheet.getLastRow() < 2) return 'TRUE';
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === keyName) {
      const oldVal = rows[i][1];
      sheet.getRange(i + 2, 2).setValue(newValue);
      return oldVal;
    }
  }
  return 'TRUE';
}

function assertTrue(condition, message) {
  if (!condition) {
    throw new Error('Assertion failed: ' + message);
  }
}

function assertEqual(actual, expected, message) {
  if (actual !== expected) {
    throw new Error('Assertion failed: ' + message + ' (expected "' + expected + '", got "' + actual + '")');
  }
}
