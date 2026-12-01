/**
 * Allo Innoware - AI Operations Manager
 * TaskManager.gs: Recurring cycle logic, status updates, single-point completion, and UI data loading.
 */

/**
 * Checks all Active tasks in Task Master.
 * If a task's current cycle is Completed and today >= Next Due Date,
 * automatically opens the next recurring cycle (incrementing Cycle Number and Cycle ID).
 * Safe to run multiple times without creating duplicate cycles.
 */
function processRecurringTasks(referenceNow) {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  if (!taskSheet || taskSheet.getLastRow() < 2) return;

  const config = getConfig();
  const now = getNow(referenceNow);
  const today = dateOnly(now);

  const lastRow = taskSheet.getLastRow();
  const values = taskSheet.getRange(2, 1, lastRow - 1, 15).getValues();
  let changed = false;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const taskId = String(row[TASK_COL.TASK_ID] || '').trim();
    if (!taskId) continue;

    const activeStatus = String(row[TASK_COL.ACTIVE_STATUS] || '').trim();
    if (activeStatus !== 'Active') {
      // Requirement 14: Inactive tasks must not generate new cycles
      continue;
    }

    // Ensure Current Cycle and Cycle ID are initialized cleanly
    let currentCycle = Number(row[TASK_COL.CURRENT_CYCLE]);
    if (isNaN(currentCycle) || currentCycle < 1) {
      currentCycle = 1;
      row[TASK_COL.CURRENT_CYCLE] = 1;
      changed = true;
    }
    const expectedCycleId = taskId + '-C' + currentCycle;
    if (String(row[TASK_COL.CYCLE_ID] || '').trim() !== expectedCycleId) {
      row[TASK_COL.CYCLE_ID] = expectedCycleId;
      changed = true;
    }

    const currentStatus = String(row[TASK_COL.TASK_STATUS] || '').trim();
    const frequency = String(row[TASK_COL.FREQUENCY] || '').trim();
    const dueTimeStr = formatTimeHM(row[TASK_COL.DUE_TIME]);

    // If current cycle is Completed and Next Due Date has arrived, roll forward to the next cycle
    if (currentStatus === 'Completed') {
      const nextDueDate = parseDateCell(row[TASK_COL.NEXT_DUE_DATE]);
      if (nextDueDate && today.getTime() >= nextDueDate.getTime()) {
        const newCycle = currentCycle + 1;
        const newDueDate = nextDueDate;
        const upcomingNextDue = calculateNextDueDate(newDueDate, frequency, newDueDate, config.workingDaysMode);
        const dueDateTime = parseDateAndTime(newDueDate, dueTimeStr);
        const newStatus = (now.getTime() > dueDateTime.getTime()) ? 'Overdue' : 'Pending';

        row[TASK_COL.DUE_DATE] = formatDateYMD(newDueDate);
        row[TASK_COL.DUE_TIME] = dueTimeStr;
        row[TASK_COL.TASK_STATUS] = newStatus;
        row[TASK_COL.NEXT_DUE_DATE] = formatDateYMD(upcomingNextDue);
        row[TASK_COL.CURRENT_CYCLE] = newCycle;
        row[TASK_COL.CYCLE_ID] = taskId + '-C' + newCycle;
        changed = true;
      }
    } else if (!row[TASK_COL.NEXT_DUE_DATE]) {
      // Ensure Next Due Date is populated for visibility
      const currentDue = parseDateCell(row[TASK_COL.DUE_DATE]) || today;
      const computedNext = calculateNextDueDate(currentDue, frequency, currentDue, config.workingDaysMode);
      row[TASK_COL.NEXT_DUE_DATE] = formatDateYMD(computedNext);
      changed = true;
    }
  }

  if (changed) {
    taskSheet.getRange(2, 1, values.length, 15).setValues(values);
  }
}

/**
 * Updates Pending -> Overdue for active uncompleted tasks past their Due Date & Due Time.
 * Marks Inactive tasks as "Inactive".
 */
function updatePendingStatuses(referenceNow) {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  if (!taskSheet || taskSheet.getLastRow() < 2) return;

  const now = getNow(referenceNow);
  const lastRow = taskSheet.getLastRow();
  const values = taskSheet.getRange(2, 1, lastRow - 1, 15).getValues();
  let changed = false;

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const taskId = String(row[TASK_COL.TASK_ID] || '').trim();
    if (!taskId) continue;

    const activeStatus = String(row[TASK_COL.ACTIVE_STATUS] || '').trim();
    const currentStatus = String(row[TASK_COL.TASK_STATUS] || '').trim();

    if (activeStatus !== 'Active') {
      if (currentStatus !== 'Inactive') {
        row[TASK_COL.TASK_STATUS] = 'Inactive';
        changed = true;
      }
      continue;
    }

    if (currentStatus === 'Completed') {
      continue;
    }

    const dueDateTime = parseDateAndTime(row[TASK_COL.DUE_DATE], row[TASK_COL.DUE_TIME]);
    if (!dueDateTime) continue;

    const targetStatus = (now.getTime() > dueDateTime.getTime()) ? 'Overdue' : 'Pending';
    if (currentStatus !== targetStatus) {
      row[TASK_COL.TASK_STATUS] = targetStatus;
      changed = true;
    }
  }

  if (changed) {
    taskSheet.getRange(2, 1, values.length, 15).setValues(values);
  }
}

/**
 * Single-point completion handler used by BOTH the Google Sheet and the Web UI.
 * Validates inputs, prevents duplicate submissions with LockService, logs to Completion History,
 * updates Task Master & Escalation Log, and updates Employee Pending Tasks.
 */
function completeTask(params, referenceNow) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { success: false, message: 'System is busy processing another submission. Please try again.' };
  }

  try {
    const ss = getActiveSpreadsheetSafe();
    const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
    const historySheet = getOrCreateSheet(ss, SHEET_NAMES.COMPLETION_HISTORY);
    const escSheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);

    if (!taskSheet || taskSheet.getLastRow() < 2) {
      return { success: false, message: 'Task Master is empty or not initialized.' };
    }

    const taskId = String((params && params.taskId) || '').trim();
    const ticketIdInput = String((params && params.ticketId) || '').trim();
    const updateNoteInput = String((params && params.updateNote) || '').trim();

    if (!taskId) {
      return { success: false, message: 'Invalid Task ID.' };
    }

    const config = getConfig();
    const now = getNow(referenceNow);
    const taskRows = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();

    let matchIndex = -1;
    for (let i = 0; i < taskRows.length; i++) {
      if (String(taskRows[i][TASK_COL.TASK_ID] || '').trim() === taskId) {
        matchIndex = i;
        break;
      }
    }

    if (matchIndex === -1) {
      return { success: false, message: 'Invalid Task ID: "' + taskId + '" not found in Task Master.' };
    }

    const taskRow = taskRows[matchIndex];
    const activeStatus = String(taskRow[TASK_COL.ACTIVE_STATUS] || '').trim();
    const currentStatus = String(taskRow[TASK_COL.TASK_STATUS] || '').trim();
    const completionType = String(taskRow[TASK_COL.COMPLETION_TYPE] || '').trim();
    const taskName = String(taskRow[TASK_COL.TASK_NAME] || '').trim();
    const assignedEmployee = String(taskRow[TASK_COL.ASSIGNED_EMPLOYEE] || '').trim() || 'Unassigned Employee';
    const employeeEmail = String(taskRow[TASK_COL.EMPLOYEE_EMAIL] || '').trim();
    const frequency = String(taskRow[TASK_COL.FREQUENCY] || '').trim();
    const currentDueDate = parseDateCell(taskRow[TASK_COL.DUE_DATE]) || dateOnly(now);
    const dueTimeStr = formatTimeHM(taskRow[TASK_COL.DUE_TIME]);
    const currentCycle = Number(taskRow[TASK_COL.CURRENT_CYCLE]) || 1;
    const cycleId = String(taskRow[TASK_COL.CYCLE_ID] || (taskId + '-C' + currentCycle)).trim();

    if (activeStatus !== 'Active') {
      return { success: false, message: 'Cannot complete task "' + taskId + '" because it is Inactive.' };
    }

    if (currentStatus === 'Completed') {
      return { success: false, message: 'Cycle ' + currentCycle + ' (' + cycleId + ') is already completed.' };
    }

    // Secondary safeguard: verify Cycle ID does not already exist in Completion History
    if (isCycleAlreadyInHistory(historySheet, cycleId)) {
      return { success: false, message: 'Duplicate completion blocked: ' + cycleId + ' is already recorded in Completion History.' };
    }

    // Validate completion proof based on Completion Type
    let recordedTicketId = '';
    let recordedProof = '';

    if (completionType === 'Ticket ID') {
      if (!ticketIdInput) {
        return { success: false, message: 'Ticket ID is mandatory for portal tasks.' };
      }
      recordedTicketId = ticketIdInput;
      recordedProof = updateNoteInput
        ? ('Portal Ticket: ' + ticketIdInput + ' | ' + updateNoteInput)
        : ('Portal Ticket: ' + ticketIdInput);
    } else {
      // Daily Update (no Ticket ID required)
      if (!updateNoteInput) {
        return { success: false, message: 'Daily update confirmation is mandatory for daily tasks.' };
      }
      recordedTicketId = 'N/A (Daily Update)';
      recordedProof = updateNoteInput;
    }

    const dueDateTime = parseDateAndTime(currentDueDate, dueTimeStr);
    const completionStatus = (dueDateTime && now.getTime() <= dueDateTime.getTime())
      ? 'Completed On Time'
      : 'Completed Late';

    const nextDueDate = calculateNextDueDate(currentDueDate, frequency, now, config.workingDaysMode);
    const nextDueDateStr = formatDateYMD(nextDueDate);
    const prevDueDateStr = formatDateYMD(currentDueDate);
    const completionId = generateNextCompletionId(historySheet);

    const activeEmail = getActiveUserEmailSafe();
    const completedBy = String((params && params.completedBy) || '').trim() ||
      (activeEmail ? (assignedEmployee + ' (' + activeEmail + ')') :
      (employeeEmail ? (assignedEmployee + ' (' + employeeEmail + ')') : assignedEmployee));

    // 1. Append single immutable record to Completion History
    historySheet.appendRow([
      completionId,
      taskId,
      taskName,
      assignedEmployee,
      completedBy,
      formatDateTime(now),
      recordedTicketId,
      recordedProof,
      currentCycle,
      prevDueDateStr,
      nextDueDateStr,
      completionStatus,
      cycleId
    ]);

    // 2. Close current cycle in Task Master and record automatically calculated Next Due Date
    const sheetRowNum = matchIndex + 2;
    taskSheet.getRange(sheetRowNum, TASK_COL.TASK_STATUS + 1).setValue('Completed');
    taskSheet.getRange(sheetRowNum, TASK_COL.LAST_COMPLETED_DATE + 1).setValue(formatDateTime(now));
    taskSheet.getRange(sheetRowNum, TASK_COL.NEXT_DUE_DATE + 1).setValue(nextDueDateStr);
    taskSheet.getRange(sheetRowNum, TASK_COL.CURRENT_CYCLE + 1).setValue(currentCycle);
    taskSheet.getRange(sheetRowNum, TASK_COL.CYCLE_ID + 1).setValue(cycleId);

    // 3. If this cycle had an active alert/escalation in Escalation Log, mark it completed
    if (escSheet && escSheet.getLastRow() >= 2) {
      const escRows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).getValues();
      for (let eIdx = 0; eIdx < escRows.length; eIdx++) {
        if (String(escRows[eIdx][ESCALATION_COL.CYCLE_ID] || '').trim() === cycleId) {
          escSheet.getRange(eIdx + 2, ESCALATION_COL.ESCALATION_STATUS + 1).setValue('Task Completed After Alert');
          escSheet.getRange(eIdx + 2, ESCALATION_COL.ACK_CHECKBOX + 1).setValue(false);
          break;
        }
      }
    }

    // 4. Update Employee Pending Tasks row directly with immediate feedback
    const feedbackMsg = 'Completed (' + completionId + ') on ' + formatDateTime(now) + ' | Next due: ' + nextDueDateStr;
    updatePendingRowAfterCompletion(ss, taskId, cycleId, feedbackMsg);

    return {
      success: true,
      completionId: completionId,
      taskId: taskId,
      cycleId: cycleId,
      cycleNumber: currentCycle,
      completionStatus: completionStatus,
      nextDueDate: nextDueDateStr,
      message: 'Task "' + taskName + '" (' + cycleId + ') completed. Next cycle due on ' + nextDueDateStr + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Checks whether a Cycle ID is already logged in Completion History.
 */
function isCycleAlreadyInHistory(historySheet, cycleId) {
  if (!historySheet || historySheet.getLastRow() < 2) return false;
  const rows = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 13).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][HISTORY_COL.CYCLE_ID] || '').trim() === cycleId) {
      return true;
    }
  }
  return false;
}

/**
 * Generates sequential Completion IDs such as COMP-0001, COMP-0002.
 */
function generateNextCompletionId(historySheet) {
  let maxNum = 0;
  if (historySheet && historySheet.getLastRow() >= 2) {
    const ids = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      const m = String(ids[i][0] || '').match(/COMP-(\d+)/);
      if (m) {
        const num = Number(m[1]);
        if (num > maxNum) maxNum = num;
      }
    }
  }
  const next = maxNum + 1;
  return 'COMP-' + ('0000' + next).slice(-4);
}

/**
 * Updates the matching row in Employee Pending Tasks right after completion.
 */
function updatePendingRowAfterCompletion(ss, taskId, cycleId, feedbackMsg) {
  const pendingSheet = ss.getSheetByName(SHEET_NAMES.PENDING_TASKS);
  if (!pendingSheet || pendingSheet.getLastRow() < 2) return;

  const rows = pendingSheet.getRange(2, 1, pendingSheet.getLastRow() - 1, 14).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][PENDING_COL.TASK_ID] || '').trim() === taskId) {
      const r = i + 2;
      pendingSheet.getRange(r, PENDING_COL.CYCLE_ID + 1).setValue(cycleId);
      pendingSheet.getRange(r, PENDING_COL.CURRENT_STATUS + 1).setValue('Completed');
      pendingSheet.getRange(r, PENDING_COL.SUBMIT_CHECKBOX + 1).setValue(false);
      pendingSheet.getRange(r, PENDING_COL.FEEDBACK + 1).setValue(feedbackMsg);
      break;
    }
  }
}

/**
 * Synchronizes "Employee Pending Tasks" from "Task Master".
 * Preserves in-progress employee input for pending/overdue cycles and feedback for completed cycles.
 * Sorts Overdue first, then Pending, then Completed.
 */
function syncEmployeePendingSheet() {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  const pendingSheet = getOrCreateSheet(ss, SHEET_NAMES.PENDING_TASKS);

  if (!taskSheet || taskSheet.getLastRow() < 2) return;

  // Read existing pending sheet inputs keyed by Task ID + Cycle ID
  const existingByKey = {};
  if (pendingSheet.getLastRow() >= 2) {
    const prevRows = pendingSheet.getRange(2, 1, pendingSheet.getLastRow() - 1, 14).getValues();
    prevRows.forEach(function (r) {
      const key = String(r[PENDING_COL.TASK_ID] || '').trim() + '|' + String(r[PENDING_COL.CYCLE_ID] || '').trim();
      existingByKey[key] = r;
    });
  }

  const taskRows = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();
  const outputRows = [];

  taskRows.forEach(function (row) {
    const taskId = String(row[TASK_COL.TASK_ID] || '').trim();
    if (!taskId) return;
    if (String(row[TASK_COL.ACTIVE_STATUS] || '').trim() !== 'Active') return;

    const currentCycle = Number(row[TASK_COL.CURRENT_CYCLE]) || 1;
    const cycleId = String(row[TASK_COL.CYCLE_ID] || (taskId + '-C' + currentCycle)).trim();
    const status = String(row[TASK_COL.TASK_STATUS] || 'Pending').trim();
    const completionType = String(row[TASK_COL.COMPLETION_TYPE] || 'Ticket ID').trim();
    const requiredAction = (completionType === 'Daily Update')
      ? 'Confirm WhatsApp group update in Daily Update column & tick Submit'
      : 'Enter Portal Ticket ID & tick Submit';

    const key = taskId + '|' + cycleId;
    const prev = existingByKey[key];

    const preservedTicket = prev ? String(prev[PENDING_COL.TICKET_ID] || '') : '';
    const preservedNote = prev ? String(prev[PENDING_COL.DAILY_UPDATE] || '') : '';
    let preservedFeedback = prev ? String(prev[PENDING_COL.FEEDBACK] || '') : '';
    if (status === 'Completed' && !preservedFeedback) {
      preservedFeedback = 'Completed - Next due: ' + formatDateYMD(row[TASK_COL.NEXT_DUE_DATE]);
    }

    outputRows.push([
      taskId,
      cycleId,
      String(row[TASK_COL.ASSIGNED_EMPLOYEE] || '').trim() || 'Unassigned Employee',
      String(row[TASK_COL.TASK_NAME] || '').trim(),
      String(row[TASK_COL.FREQUENCY] || '').trim(),
      completionType,
      formatDateYMD(row[TASK_COL.DUE_DATE]),
      formatTimeHM(row[TASK_COL.DUE_TIME]),
      status,
      requiredAction,
      (completionType === 'Daily Update' && !preservedTicket) ? 'Not Required' : preservedTicket,
      preservedNote,
      false,
      preservedFeedback
    ]);
  });

  // Sort Overdue -> Pending -> Completed
  const statusRank = { 'Overdue': 1, 'Pending': 2, 'Completed': 3 };
  outputRows.sort(function (a, b) {
    const ra = statusRank[a[PENDING_COL.CURRENT_STATUS]] || 9;
    const rb = statusRank[b[PENDING_COL.CURRENT_STATUS]] || 9;
    if (ra !== rb) return ra - rb;
    return String(a[PENDING_COL.TASK_ID]).localeCompare(String(b[PENDING_COL.TASK_ID]));
  });

  // Clear old content & validations cleanly
  if (pendingSheet.getLastRow() >= 2) {
    const clearRows = pendingSheet.getLastRow() - 1;
    pendingSheet.getRange(2, 1, clearRows, 14).clearContent();
    pendingSheet.getRange(2, PENDING_COL.SUBMIT_CHECKBOX + 1, clearRows, 1).clearDataValidations();
  }

  if (outputRows.length > 0) {
    pendingSheet.getRange(2, 1, outputRows.length, 14).setValues(outputRows);
    const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    pendingSheet.getRange(2, PENDING_COL.SUBMIT_CHECKBOX + 1, outputRows.length, 1).setDataValidation(checkboxRule);
    // Lightly shade editable input columns (K & L) so employees see immediately where to type
    pendingSheet.getRange(2, PENDING_COL.TICKET_ID + 1, outputRows.length, 2).setBackground('#fefce8');
  }
}

/**
 * Returns consolidated data for the HTML Web Dashboard.
 */
function getAppData() {
  const ss = getActiveSpreadsheetSafe();
  const config = getConfig();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  const escSheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);
  const histSheet = ss.getSheetByName(SHEET_NAMES.COMPLETION_HISTORY);

  const tasks = [];
  const employeeMap = {};

  if (taskSheet && taskSheet.getLastRow() >= 2) {
    const tRows = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();
    tRows.forEach(function (r) {
      const taskId = String(r[TASK_COL.TASK_ID] || '').trim();
      if (!taskId) return;
      if (taskId.indexOf('TEST-') === 0) return; // keep internal test rows hidden from Web UI

      const activeStatus = String(r[TASK_COL.ACTIVE_STATUS] || '').trim();
      const employee = String(r[TASK_COL.ASSIGNED_EMPLOYEE] || '').trim() || 'Unassigned Employee';
      const status = String(r[TASK_COL.TASK_STATUS] || 'Pending').trim();

      const item = {
        taskId: taskId,
        taskName: String(r[TASK_COL.TASK_NAME] || '').trim(),
        assignedEmployee: employee,
        employeeEmail: String(r[TASK_COL.EMPLOYEE_EMAIL] || '').trim(),
        frequency: String(r[TASK_COL.FREQUENCY] || '').trim(),
        description: String(r[TASK_COL.DESCRIPTION] || '').trim(),
        completionType: String(r[TASK_COL.COMPLETION_TYPE] || '').trim(),
        dueDate: formatDateYMD(r[TASK_COL.DUE_DATE]),
        dueTime: formatTimeHM(r[TASK_COL.DUE_TIME]),
        status: status,
        lastCompletedDate: r[TASK_COL.LAST_COMPLETED_DATE] ? formatDateTime(r[TASK_COL.LAST_COMPLETED_DATE]) : '',
        nextDueDate: formatDateYMD(r[TASK_COL.NEXT_DUE_DATE]),
        activeStatus: activeStatus,
        currentCycle: Number(r[TASK_COL.CURRENT_CYCLE]) || 1,
        cycleId: String(r[TASK_COL.CYCLE_ID] || '').trim()
      };
      tasks.push(item);

      if (activeStatus === 'Active') {
        if (!employeeMap[employee]) {
          employeeMap[employee] = { employee: employee, pending: 0, overdue: 0, completed: 0 };
        }
        if (status === 'Pending') employeeMap[employee].pending++;
        else if (status === 'Overdue') employeeMap[employee].overdue++;
        else if (status === 'Completed') employeeMap[employee].completed++;
      }
    });
  }

  const escalations = [];
  let awaitingAckCount = 0;
  let escalatedCount = 0;

  if (escSheet && escSheet.getLastRow() >= 2) {
    const eRows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).getValues();
    eRows.forEach(function (r) {
      const taskId = String(r[ESCALATION_COL.TASK_ID] || '').trim();
      if (!taskId || taskId.indexOf('TEST-') === 0) return;

      const ackStatus = String(r[ESCALATION_COL.ACK_STATUS] || '').trim();
      const escStatus = String(r[ESCALATION_COL.ESCALATION_STATUS] || '').trim();

      if (ackStatus === 'Pending Acknowledgement' && escStatus !== 'Task Completed After Alert') {
        awaitingAckCount++;
      }
      if (escStatus === 'Escalated to Leadership') {
        escalatedCount++;
      }

      escalations.push({
        taskId: taskId,
        taskName: String(r[ESCALATION_COL.TASK_NAME] || '').trim(),
        employee: String(r[ESCALATION_COL.EMPLOYEE] || '').trim(),
        originalDueDate: formatDateYMD(r[ESCALATION_COL.ORIGINAL_DUE_DATE]),
        managerAlertDate: r[ESCALATION_COL.MANAGER_ALERT_DATE] ? formatDateTime(r[ESCALATION_COL.MANAGER_ALERT_DATE]) : '',
        ackStatus: ackStatus,
        ackDate: r[ESCALATION_COL.ACK_DATE] ? formatDateTime(r[ESCALATION_COL.ACK_DATE]) : '',
        leadershipEscalationDate: r[ESCALATION_COL.LEADERSHIP_ESCALATION_DATE] ? formatDateTime(r[ESCALATION_COL.LEADERSHIP_ESCALATION_DATE]) : '',
        escalationStatus: escStatus,
        lastNotificationSent: r[ESCALATION_COL.LAST_NOTIFICATION_SENT] ? formatDateTime(r[ESCALATION_COL.LAST_NOTIFICATION_SENT]) : '',
        notificationCount: Number(r[ESCALATION_COL.NOTIFICATION_COUNT]) || 0,
        cycleId: String(r[ESCALATION_COL.CYCLE_ID] || '').trim(),
        managerNotes: String(r[ESCALATION_COL.MANAGER_NOTES] || '').trim()
      });
    });
  }
  escalations.reverse();

  const history = [];
  if (histSheet && histSheet.getLastRow() >= 2) {
    const hRows = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 13).getValues();
    hRows.forEach(function (r) {
      const taskId = String(r[HISTORY_COL.TASK_ID] || '').trim();
      if (!taskId || taskId.indexOf('TEST-') === 0) return;
      history.push({
        completionId: String(r[HISTORY_COL.COMPLETION_ID] || '').trim(),
        taskId: taskId,
        taskName: String(r[HISTORY_COL.TASK_NAME] || '').trim(),
        assignedEmployee: String(r[HISTORY_COL.ASSIGNED_EMPLOYEE] || '').trim(),
        completedBy: String(r[HISTORY_COL.COMPLETED_BY] || '').trim(),
        completionDateTime: r[HISTORY_COL.COMPLETION_DATETIME] ? formatDateTime(r[HISTORY_COL.COMPLETION_DATETIME]) : '',
        ticketId: String(r[HISTORY_COL.TICKET_ID] || '').trim(),
        proof: String(r[HISTORY_COL.COMPLETION_PROOF] || '').trim(),
        cycleNumber: Number(r[HISTORY_COL.CYCLE_NUMBER]) || 1,
        previousDueDate: formatDateYMD(r[HISTORY_COL.PREVIOUS_DUE_DATE]),
        nextDueDate: formatDateYMD(r[HISTORY_COL.NEXT_DUE_DATE]),
        completionStatus: String(r[HISTORY_COL.COMPLETION_STATUS] || '').trim(),
        cycleId: String(r[HISTORY_COL.CYCLE_ID] || '').trim()
      });
    });
  }
  history.reverse();

  const activeTasks = tasks.filter(function (t) { return t.activeStatus === 'Active'; });
  const summary = {
    totalActive: activeTasks.length,
    pending: activeTasks.filter(function (t) { return t.status === 'Pending'; }).length,
    completed: activeTasks.filter(function (t) { return t.status === 'Completed'; }).length,
    overdue: activeTasks.filter(function (t) { return t.status === 'Overdue'; }).length,
    awaitingAck: awaitingAckCount,
    escalated: escalatedCount,
    employeeBreakdown: Object.keys(employeeMap).sort().map(function (k) { return employeeMap[k]; })
  };

  return {
    tasks: tasks,
    employees: Object.keys(employeeMap).sort(),
    summary: summary,
    escalations: escalations,
    history: history.slice(0, 50),
    slaConfig: {
      managerName: config.managerName,
      workingDaysMode: config.workingDaysMode,
      managerAlertGraceMinutes: config.managerAlertGraceMinutes,
      leadershipEscalationWorkingDays: config.leadershipEscalationWorkingDays,
      leadershipEscalationTime: config.leadershipEscalationTime
    }
  };
}
