/**
 * Allo Innoware - AI Operations Manager
 * Notification.gs: Manager alerts, manager acknowledgement, leadership escalation, and email logging.
 */

/**
 * Checks all Active uncompleted tasks that have passed Due Date + Due Time (+ grace minutes).
 * Sends ONE same-day email alert to the Manager per Cycle ID and logs it in Escalation Log.
 */
function checkAndSendManagerAlerts(referenceNow) {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  const escSheet = getOrCreateSheet(ss, SHEET_NAMES.ESCALATION_LOG);
  if (!taskSheet || taskSheet.getLastRow() < 2) return;

  const config = getConfig();
  const now = getNow(referenceNow);
  const graceMs = config.managerAlertGraceMinutes * 60 * 1000;

  // Build map of existing Cycle IDs in Escalation Log to guarantee zero duplicate alerts
  const loggedCycles = {};
  if (escSheet.getLastRow() >= 2) {
    const escRows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).getValues();
    escRows.forEach(function (r) {
      const cId = String(r[ESCALATION_COL.CYCLE_ID] || '').trim();
      if (cId) loggedCycles[cId] = true;
    });
  }

  const taskRows = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();
  for (let i = 0; i < taskRows.length; i++) {
    const row = taskRows[i];
    const taskId = String(row[TASK_COL.TASK_ID] || '').trim();
    if (!taskId) continue;

    if (String(row[TASK_COL.ACTIVE_STATUS] || '').trim() !== 'Active') continue;
    const status = String(row[TASK_COL.TASK_STATUS] || '').trim();
    if (status === 'Completed') continue;

    const currentCycle = Number(row[TASK_COL.CURRENT_CYCLE]) || 1;
    const cycleId = String(row[TASK_COL.CYCLE_ID] || (taskId + '-C' + currentCycle)).trim();

    // Already alerted for this cycle -> skip
    if (loggedCycles[cycleId]) continue;

    const dueDateTime = parseDateAndTime(row[TASK_COL.DUE_DATE], row[TASK_COL.DUE_TIME]);
    if (!dueDateTime) continue;

    if (now.getTime() >= dueDateTime.getTime() + graceMs) {
      const taskName = String(row[TASK_COL.TASK_NAME] || '').trim();
      const employeeName = String(row[TASK_COL.ASSIGNED_EMPLOYEE] || '').trim() || 'Unassigned Employee';
      const employeeEmail = String(row[TASK_COL.EMPLOYEE_EMAIL] || '').trim() || 'Not configured';
      const description = String(row[TASK_COL.DESCRIPTION] || '').trim();
      const completionType = String(row[TASK_COL.COMPLETION_TYPE] || '').trim();
      const dueDateStr = formatDateYMD(row[TASK_COL.DUE_DATE]);
      const dueTimeStr = formatTimeHM(row[TASK_COL.DUE_TIME]);

      const ackLink = config.webAppUrl
        ? (config.webAppUrl + '?action=ack&cycleId=' + encodeURIComponent(cycleId))
        : '';

      const subject = '[Allo Ops Alert] Pending Task: ' + taskName + ' (' + employeeName + ') - Due ' + dueDateStr;
      const bodyLines = [
        'Hello ' + config.managerName + ',',
        '',
        'The following recurring operational task was not completed by its scheduled deadline and requires your attention:',
        '',
        'Task ID: ' + taskId + ' (' + cycleId + ')',
        'Task Name: ' + taskName,
        'Assigned Employee: ' + employeeName + ' (' + employeeEmail + ')',
        'Due Date & Time: ' + dueDateStr + ' at ' + dueTimeStr,
        'Current Status: ' + status,
        'Expected Proof: ' + completionType,
        'Task Details: ' + description,
        '',
        'ACTION REQUIRED:',
        '1. Follow up with ' + employeeName + ' to ensure the task is completed in "Employee Pending Tasks".',
        '2. Acknowledge this alert so leadership knows you have reviewed it:'
      ];

      if (ackLink) {
        bodyLines.push('   Click here to acknowledge: ' + ackLink);
      } else {
        bodyLines.push('   Open the "Escalation Log" tab in Google Sheets and tick "Acknowledge Alert" for ' + cycleId + ' (or use the Web Dashboard).');
      }

      bodyLines.push('');
      bodyLines.push('Note: If this task remains unresolved by ' + config.leadershipEscalationTime + ' after ' + config.leadershipEscalationWorkingDays + ' working day(s), it will automatically escalate to leadership.');
      bodyLines.push('');
      bodyLines.push('Regards,');
      bodyLines.push('Allo Innoware AI Operations Manager');

      sendEmailSafe(config.managerEmail, subject, bodyLines.join('\n'), 'Manager Alert', cycleId);

      const nowStr = formatDateTime(now);
      const newRow = [
        taskId,
        taskName,
        employeeName,
        dueDateStr,
        nowStr,
        'Pending Acknowledgement',
        '',
        '',
        'Alert Sent - Awaiting Acknowledgement',
        nowStr,
        1,
        cycleId,
        false,
        ''
      ];

      escSheet.appendRow(newRow);
      // Add checkbox validation on the newly added row's Acknowledge Alert column
      const newRowNum = escSheet.getLastRow();
      const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
      escSheet.getRange(newRowNum, ESCALATION_COL.ACK_CHECKBOX + 1).setDataValidation(checkboxRule);

      loggedCycles[cycleId] = true;
    }
  }
}

/**
 * Records Manager Acknowledgement for an alerted task cycle.
 * Can be called from the Escalation Log checkbox, the Web Dashboard button, or the email link.
 */
function acknowledgeManagerAlert(cycleIdOrTaskId, managerNote, referenceNow) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { success: false, message: 'System busy. Please try again.' };
  }

  try {
    const ss = getActiveSpreadsheetSafe();
    const escSheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);
    if (!escSheet || escSheet.getLastRow() < 2) {
      return { success: false, message: 'Escalation Log is empty.' };
    }

    const key = String(cycleIdOrTaskId || '').trim();
    if (!key) {
      return { success: false, message: 'Missing Cycle ID or Task ID.' };
    }

    const now = getNow(referenceNow);
    const rows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).getValues();
    let targetIndex = -1;

    // Prefer exact Cycle ID match; fallback to latest row matching Task ID
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][ESCALATION_COL.CYCLE_ID] || '').trim() === key) {
        targetIndex = i;
        break;
      }
    }
    if (targetIndex === -1) {
      for (let i = rows.length - 1; i >= 0; i--) {
        if (String(rows[i][ESCALATION_COL.TASK_ID] || '').trim() === key) {
          targetIndex = i;
          break;
        }
      }
    }

    if (targetIndex === -1) {
      return { success: false, message: 'No alert entry found for "' + key + '".' };
    }

    const rowNum = targetIndex + 2;
    const row = rows[targetIndex];
    const currentEscStatus = String(row[ESCALATION_COL.ESCALATION_STATUS] || '').trim();
    const cycleId = String(row[ESCALATION_COL.CYCLE_ID] || '').trim();

    if (currentEscStatus === 'Task Completed After Alert') {
      escSheet.getRange(rowNum, ESCALATION_COL.ACK_CHECKBOX + 1).setValue(false);
      return { success: true, message: 'Task "' + cycleId + '" was already completed after the alert.' };
    }

    const ackDateStr = row[ESCALATION_COL.ACK_DATE]
      ? formatDateTime(row[ESCALATION_COL.ACK_DATE])
      : formatDateTime(now);

    escSheet.getRange(rowNum, ESCALATION_COL.ACK_STATUS + 1).setValue('Acknowledged');
    escSheet.getRange(rowNum, ESCALATION_COL.ACK_DATE + 1).setValue(ackDateStr);
    escSheet.getRange(rowNum, ESCALATION_COL.ACK_CHECKBOX + 1).setValue(false);

    if (managerNote) {
      escSheet.getRange(rowNum, ESCALATION_COL.MANAGER_NOTES + 1).setValue(String(managerNote).trim());
    }

    if (currentEscStatus === 'Alert Sent - Awaiting Acknowledgement') {
      escSheet.getRange(rowNum, ESCALATION_COL.ESCALATION_STATUS + 1).setValue('Acknowledged - Task Still Pending');
    }

    return {
      success: true,
      cycleId: cycleId,
      acknowledgedAt: ackDateStr,
      message: 'Manager acknowledgement recorded for ' + cycleId + ' at ' + ackDateStr + '.'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Checks alerted rows in Escalation Log and escalates to Leadership if the task remains
 * unresolved beyond the configured SLA (default: next working day at 10:00).
 * Never sends duplicate escalation emails for the same Cycle ID.
 */
function checkAndSendLeadershipEscalations(referenceNow) {
  const ss = getActiveSpreadsheetSafe();
  const taskSheet = ss.getSheetByName(SHEET_NAMES.TASK_MASTER);
  const escSheet = ss.getSheetByName(SHEET_NAMES.ESCALATION_LOG);
  if (!taskSheet || !escSheet || taskSheet.getLastRow() < 2 || escSheet.getLastRow() < 2) return;

  const config = getConfig();
  const now = getNow(referenceNow);

  // Index Task Master rows by Cycle ID for quick status lookup
  const taskByCycle = {};
  const taskRows = taskSheet.getRange(2, 1, taskSheet.getLastRow() - 1, 15).getValues();
  taskRows.forEach(function (r) {
    const cId = String(r[TASK_COL.CYCLE_ID] || '').trim();
    if (cId) taskByCycle[cId] = r;
  });

  const escRows = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 14).getValues();
  for (let i = 0; i < escRows.length; i++) {
    const row = escRows[i];
    const escStatus = String(row[ESCALATION_COL.ESCALATION_STATUS] || '').trim();
    const existingLeadDate = String(row[ESCALATION_COL.LEADERSHIP_ESCALATION_DATE] || '').trim();
    const cycleId = String(row[ESCALATION_COL.CYCLE_ID] || '').trim();

    // Skip already resolved or already escalated items
    if (escStatus === 'Task Completed After Alert') continue;
    if (existingLeadDate || escStatus === 'Escalated to Leadership') continue;

    const taskRow = taskByCycle[cycleId];
    if (taskRow) {
      const taskStatus = String(taskRow[TASK_COL.TASK_STATUS] || '').trim();
      const activeStatus = String(taskRow[TASK_COL.ACTIVE_STATUS] || '').trim();
      if (taskStatus === 'Completed') {
        escSheet.getRange(i + 2, ESCALATION_COL.ESCALATION_STATUS + 1).setValue('Task Completed After Alert');
        continue;
      }
      if (activeStatus !== 'Active') continue;
    }

    const alertDate = parseDateTimeSafe(row[ESCALATION_COL.MANAGER_ALERT_DATE]);
    if (!alertDate) continue;

    // Compute SLA threshold: alertDate + N working days at configured escalation time
    const escalationDay = getNextWorkingDay(
      dateOnly(alertDate),
      config.workingDaysMode,
      config.leadershipEscalationWorkingDays
    );
    const escalationThreshold = parseDateAndTime(escalationDay, config.leadershipEscalationTime);
    if (!escalationThreshold) continue;

    if (now.getTime() >= escalationThreshold.getTime()) {
      const taskId = String(row[ESCALATION_COL.TASK_ID] || '').trim();
      const taskName = String(row[ESCALATION_COL.TASK_NAME] || '').trim();
      const employeeName = String(row[ESCALATION_COL.EMPLOYEE] || '').trim();
      const originalDueStr = formatDateYMD(row[ESCALATION_COL.ORIGINAL_DUE_DATE]);
      const originalDue = parseDateCell(row[ESCALATION_COL.ORIGINAL_DUE_DATE]) || dateOnly(alertDate);
      const alertDateStr = formatDateTime(alertDate);
      const ackStatus = String(row[ESCALATION_COL.ACK_STATUS] || 'Pending Acknowledgement').trim();
      const ackDateStr = row[ESCALATION_COL.ACK_DATE] ? formatDateTime(row[ESCALATION_COL.ACK_DATE]) : '';
      const currentTaskStatus = taskRow ? String(taskRow[TASK_COL.TASK_STATUS] || 'Overdue').trim() : 'Overdue';

      const daysOverdue = Math.max(
        1,
        Math.floor((dateOnly(now).getTime() - originalDue.getTime()) / (24 * 60 * 60 * 1000))
      );

      const ackSummary = (ackStatus === 'Acknowledged' && ackDateStr)
        ? ('Acknowledged (on ' + ackDateStr + ', task still unresolved)')
        : ackStatus;

      const subject = '[ESCALATION] Overdue Task: ' + taskName + ' (' + employeeName + ') - ' + daysOverdue + ' day(s) overdue';
      const bodyLines = [
        'Hello ' + config.leadershipName + ',',
        '',
        'The following recurring operational task has exceeded the escalation SLA and remains unresolved:',
        '',
        'Employee Name: ' + employeeName,
        'Task Name: ' + taskName + ' (' + taskId + ' / ' + cycleId + ')',
        'Original Due Date: ' + originalDueStr,
        'Manager Alert Date: ' + alertDateStr,
        'Manager Acknowledgement Status: ' + ackSummary,
        'Days Overdue: ' + daysOverdue,
        'Current Task Status: ' + currentTaskStatus,
        '',
        'Please review and intervene as appropriate.',
        '',
        'Regards,',
        'Allo Innoware AI Operations Manager'
      ];

      sendEmailSafe(config.leadershipEmail, subject, bodyLines.join('\n'), 'Leadership Escalation', cycleId);

      const nowStr = formatDateTime(now);
      const prevCount = Number(row[ESCALATION_COL.NOTIFICATION_COUNT]) || 0;
      const rowNum = i + 2;

      escSheet.getRange(rowNum, ESCALATION_COL.LEADERSHIP_ESCALATION_DATE + 1).setValue(nowStr);
      escSheet.getRange(rowNum, ESCALATION_COL.ESCALATION_STATUS + 1).setValue('Escalated to Leadership');
      escSheet.getRange(rowNum, ESCALATION_COL.LAST_NOTIFICATION_SENT + 1).setValue(nowStr);
      escSheet.getRange(rowNum, ESCALATION_COL.NOTIFICATION_COUNT + 1).setValue(prevCount + 1);
    }
  }
}

/**
 * Safely sends an email via MailApp and records both successes and failures in Email Log.
 * Never throws an uncaught error so one bad email address cannot break the automation cycle.
 */
function sendEmailSafe(recipient, subject, body, emailType, referenceId) {
  const ss = getActiveSpreadsheetSafe();
  const emailLogSheet = getOrCreateSheet(ss, SHEET_NAMES.EMAIL_LOG);
  const config = getConfig();
  const timestamp = formatDateTime(new Date());

  const cleanRecipient = String(recipient || '').trim();
  if (!cleanRecipient || cleanRecipient.indexOf('@') === -1) {
    const errStatus = 'FAILED: Invalid or missing recipient email "' + cleanRecipient + '"';
    Logger.log(errStatus);
    emailLogSheet.appendRow([timestamp, emailType, referenceId, cleanRecipient, subject, errStatus]);
    return { sent: false, status: errStatus };
  }

  if (!config.sendRealEmails) {
    const dryStatus = 'LOGGED ONLY (Send Real Emails = FALSE)';
    Logger.log('[DryRun Email] To: ' + cleanRecipient + ' | Subject: ' + subject);
    emailLogSheet.appendRow([timestamp, emailType, referenceId, cleanRecipient, subject, dryStatus]);
    return { sent: true, dryRun: true, status: dryStatus };
  }

  try {
    MailApp.sendEmail(cleanRecipient, subject, body);
    const okStatus = 'SENT';
    emailLogSheet.appendRow([timestamp, emailType, referenceId, cleanRecipient, subject, okStatus]);
    return { sent: true, status: okStatus };
  } catch (err) {
    const failStatus = 'FAILED: ' + (err && err.message ? err.message : String(err));
    Logger.log('Email failure for ' + referenceId + ': ' + failStatus);
    emailLogSheet.appendRow([timestamp, emailType, referenceId, cleanRecipient, subject, failStatus]);
    return { sent: false, status: failStatus };
  }
}
