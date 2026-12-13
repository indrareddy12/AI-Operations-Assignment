/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation Automation
 *
 * Google Sheets + Google Apps Script prototype implementing:
 *  - Single-point employee completion (Ticket ID or Daily 1-click checkbox/webhook)
 *  - Automatic recurring cycle rollover (Daily working-day, 7d, 15d, 30d)
 *  - Manager single-pane dashboard & acknowledgement tracking
 *  - Same-day L1 manager alerts & L2 leadership escalation (unacknowledged or unresolved)
 *  - Idempotent alert/cycle transitions (zero duplicate emails or duplicate cycles)
 */

const SHEETS = {
  PENDING: 'Employee_Pending_View',
  MANAGER: 'Manager_Dashboard',
  MASTER: 'Task_Master',
  COMPLETIONS: 'Completion_Log',
  ESCALATIONS: 'Escalation_Log',
  CONFIG: 'Config',
  TEST_RESULTS: 'Test_Results'
};

// 1-based column indices for Task_Master
const MASTER_COL = {
  TASK_ID: 1,
  TASK_NAME: 2,
  ASSIGNED_TO: 3,
  EMP_EMAIL: 4,
  MGR_EMAIL: 5,
  FREQ_TYPE: 6,
  INTERVAL_DAYS: 7,
  SCHEDULE_ANCHOR: 8,
  WINDOW_DAYS: 9,
  CUTOFF_TIME: 10,
  PROOF_TYPE: 11,
  TICKET_PATTERN: 12,
  ACTIVE: 13,
  CYCLE_NUM: 14,
  CYCLE_STATUS: 15,
  CYCLE_ID: 16,
  DUE_DATE: 17,
  LAST_COMPLETED_AT: 18,
  LAST_COMPLETED_BY: 19,
  LAST_PROOF: 20,
  L1_SENT_CYCLE: 21,
  L2_SENT_CYCLE: 22,
  MGR_ACK_CYCLE: 23
};

// 1-based column indices for Employee_Pending_View (data starts at row 6)
const PENDING_START_ROW = 6;
const PENDING_COL = {
  TASK_ID: 1,
  CYCLE_ID: 2,
  TASK_NAME: 3,
  ASSIGNED_TO: 4,
  FREQUENCY: 5,
  DUE_DATE: 6,
  CUTOFF_TIME: 7,
  STATUS: 8,
  PROOF_INPUT: 9,
  DAILY_DONE: 10,
  NOTES: 11,
  REQUIRED_PROOF: 12
};

// 1-based column indices for Manager_Dashboard (active alerts start at row 15)
const MGR_ALERT_START_ROW = 15;
const MGR_ALERT_COL = {
  ALERT_ID: 1,
  TASK_ID: 2,
  CYCLE_ID: 3,
  TASK_NAME: 4,
  ASSIGNED_TO: 5,
  DUE_DATE: 6,
  ALERT_STAGE: 7,
  SENT_AT: 8,
  UNRESOLVED_HOURS: 9,
  MGR_ACK: 10,
  ACK_BY: 11,
  ACK_AT: 12,
  MGR_NOTES: 13,
  RESOLUTION_STATUS: 14
};

// 1-based column indices for Escalation_Log
const ESC_COL = {
  ALERT_ID: 1,
  IDEMPOTENCY_KEY: 2,
  TASK_ID: 3,
  CYCLE_ID: 4,
  TASK_NAME: 5,
  ASSIGNED_TO: 6,
  DUE_DATE: 7,
  MGR_ACK: 8,
  ALERT_LEVEL: 9,
  REASON: 10,
  SENT_TO: 11,
  SENT_AT: 12,
  RESOLUTION_STATUS: 13,
  ACK_BY: 14,
  ACK_AT: 15,
  MGR_NOTES: 16,
  RESOLVED_AT: 17
};

/**
 * Adds operational menu to Google Sheets UI.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Allo Ops Automation')
    .addItem('1. Install Automation Triggers', 'installTriggers')
    .addItem('2. Sync Pending View & Manager Dashboard', 'syncAllViews')
    .addItem('3. Run Scheduled SLA & Escalation Check Now', 'runScheduledChecks')
    .addSeparator()
    .addItem('Run Full 8-Case Verification Suite (Safe Sandbox)', 'runAllTests')
    .addItem('Reset Demo Scenario Data', 'resetDemoScenario')
    .addToUi();
}

/**
 * Installs idempotent installable triggers:
 *  - onEditHandler (installable so MailApp & User email work reliably)
 *  - runScheduledChecks every 15 minutes
 */
function installTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    const fn = t.getHandlerFunction();
    if (fn === 'onEditHandler' || fn === 'runScheduledChecks') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('onEditHandler')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ScriptApp.newTrigger('runScheduledChecks')
    .timeBased()
    .everyMinutes(15)
    .create();

  syncAllViews();
  ss.toast('Triggers installed (onEdit + 15-min SLA checker) and views synced.', 'Allo Ops', 6);
}

/**
 * Installable onEdit handler.
 * Handles:
 *  1) Employee filter dropdown in Employee_Pending_View!B2
 *  2) Single-point completion in Employee_Pending_View (Col I Ticket/Proof or Col J Checkbox)
 *  3) Manager acknowledgement in Manager_Dashboard (Col J Checkbox or Col M Notes)
 */
function onEditHandler(e, nowOverride, actorOverride) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  // Filter change does not require script lock for mutation
  if (sheetName === SHEETS.PENDING && row === 2 && col === 2) {
    syncEmployeePendingView(nowOverride);
    return;
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const now = nowOverride || new Date();
    const actor = actorOverride || getActorEmail_();

    if (sheetName === SHEETS.PENDING && row >= PENDING_START_ROW) {
      handlePendingViewEdit_(sheet, row, col, e.value, now, actor);
    } else if (sheetName === SHEETS.MANAGER && row >= MGR_ALERT_START_ROW) {
      handleManagerDashboardEdit_(sheet, row, col, now, actor);
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Processes an employee edit in Employee_Pending_View.
 */
function handlePendingViewEdit_(pendingSheet, row, col, editedVal, now, actor) {
  if (col !== PENDING_COL.PROOF_INPUT && col !== PENDING_COL.DAILY_DONE) {
    return;
  }

  const rowValues = pendingSheet.getRange(row, 1, 1, 12).getValues()[0];
  const taskId = String(rowValues[PENDING_COL.TASK_ID - 1] || '').trim();
  const cycleId = String(rowValues[PENDING_COL.CYCLE_ID - 1] || '').trim();
  if (!taskId || !cycleId) return;

  const proofInput = String(rowValues[PENDING_COL.PROOF_INPUT - 1] || '').trim();
  const dailyDone = rowValues[PENDING_COL.DAILY_DONE - 1] === true || String(rowValues[PENDING_COL.DAILY_DONE - 1]).toUpperCase() === 'TRUE';
  const notes = String(rowValues[PENDING_COL.NOTES - 1] || '').trim();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const taskRowInfo = findMasterRowByTaskId_(masterSheet, taskId);
  if (!taskRowInfo) return;

  const proofType = String(taskRowInfo.data[MASTER_COL.PROOF_TYPE - 1] || '').trim();
  const ticketPattern = String(taskRowInfo.data[MASTER_COL.TICKET_PATTERN - 1] || '').trim();

  if (proofType === 'TICKET_ID') {
    if (col === PENDING_COL.DAILY_DONE && !proofInput) {
      pendingSheet.getRange(row, PENDING_COL.DAILY_DONE).setValue(false);
      safeToast_(ss, 'Enter a valid Ticket ID in Column I for portal tasks.', 'Ticket ID Required', 5);
      return;
    }
    if (!proofInput) return;
    if (ticketPattern) {
      const regex = new RegExp(ticketPattern);
      if (!regex.test(proofInput)) {
        safeToast_(ss, 'Ticket ID "' + proofInput + '" does not match required format (' + ticketPattern + ').', 'Invalid Ticket ID', 6);
        return;
      }
    }
  } else {
    // WHATSAPP_CHECK (Daily Task): accept checkbox TRUE or proof text entry
    if (col === PENDING_COL.DAILY_DONE && !dailyDone) return;
    if (col === PENDING_COL.PROOF_INPUT && !proofInput && !dailyDone) return;
  }

  const finalProof = proofInput || (dailyDone ? 'WhatsApp Update Confirmed (1-Click)' : '');
  const result = completeTaskCycle_({
    taskId: taskId,
    expectedCycleId: cycleId,
    proof: finalProof,
    notes: notes,
    completedBy: actor || String(taskRowInfo.data[MASTER_COL.ASSIGNED_TO - 1]),
    channel: 'Pending View',
    now: now
  });

  if (result.status === 'COMPLETED') {
    safeToast_(
      ss,
      'Completed ' + cycleId + '. Next cycle ' + result.nextCycleId + ' scheduled for ' + result.nextDueDate + '.',
      'Task Completed',
      6
    );
  }
}

/**
 * Core atomic cycle completion logic shared by Sheet onEdit, Web App, and Webhook.
 */
function completeTaskCycle_(params) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig_(ss);
  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const completionSheet = ss.getSheetByName(SHEETS.COMPLETIONS);
  const escSheet = ss.getSheetByName(SHEETS.ESCALATIONS);

  const taskInfo = findMasterRowByTaskId_(masterSheet, params.taskId);
  if (!taskInfo) {
    return { status: 'NOT_FOUND' };
  }

  const rowIdx = taskInfo.row;
  const rowData = taskInfo.data;
  const currentCycleId = String(rowData[MASTER_COL.CYCLE_ID - 1] || '').trim();

  // Idempotency guard: if cycle already closed/rolled over, do not double-complete
  if (params.expectedCycleId && currentCycleId !== params.expectedCycleId) {
    return { status: 'ALREADY_COMPLETED', currentCycleId: currentCycleId };
  }
  if (hasCompletionForCycle_(completionSheet, currentCycleId)) {
    return { status: 'ALREADY_COMPLETED', currentCycleId: currentCycleId };
  }

  const now = params.now || new Date();
  const dueDateKey = parseDateKey_(rowData[MASTER_COL.DUE_DATE - 1], tz);
  const cutoffStr = formatTimeStr_(rowData[MASTER_COL.CUTOFF_TIME - 1]) || '17:00';
  const cutoffDt = buildCutoffDate_(dueDateKey, cutoffStr, tz);
  const cycleStatus = String(rowData[MASTER_COL.CYCLE_STATUS - 1] || '');

  let slaResult = 'On Time';
  if (cycleStatus === 'Escalated' || String(rowData[MASTER_COL.L2_SENT_CYCLE - 1]) === currentCycleId) {
    slaResult = 'Late (After Escalation)';
  } else if (now.getTime() > cutoffDt.getTime()) {
    slaResult = 'Late (Before Escalation)';
  }

  const nextCycleNum = Number(rowData[MASTER_COL.CYCLE_NUM - 1] || 1) + 1;
  const nextCycleId = params.taskId + '-C' + pad3_(nextCycleNum);
  const nextDueDate = computeNextDueDate_(rowData, dueDateKey, now, cfg);
  const completedAtStr = formatDateTime_(now, tz);

  // 1. Append immutable audit entry to Completion_Log
  const logId = 'CMP-' + pad4_(Math.max(1, completionSheet.getLastRow()));
  completionSheet.appendRow([
    logId,
    params.taskId,
    currentCycleId,
    rowData[MASTER_COL.TASK_NAME - 1],
    rowData[MASTER_COL.ASSIGNED_TO - 1],
    dueDateKey,
    completedAtStr,
    params.completedBy,
    rowData[MASTER_COL.PROOF_TYPE - 1],
    params.proof,
    params.notes || '',
    params.channel || 'Pending View',
    slaResult,
    nextCycleId,
    nextDueDate
  ]);

  // 2. Resolve any open alerts for this cycle in Escalation_Log
  resolveEscalationsForCycle_(escSheet, currentCycleId, completedAtStr);

  // 3. Advance Task_Master to next cycle
  const nextWindowStatus = computeCycleStatus_(nextDueDate, Number(rowData[MASTER_COL.WINDOW_DAYS - 1] || 0), cutoffStr, now, cfg, false, false);
  masterSheet.getRange(rowIdx, MASTER_COL.CYCLE_NUM).setValue(nextCycleNum);
  masterSheet.getRange(rowIdx, MASTER_COL.CYCLE_STATUS).setValue(nextWindowStatus);
  masterSheet.getRange(rowIdx, MASTER_COL.CYCLE_ID).setValue(nextCycleId);
  masterSheet.getRange(rowIdx, MASTER_COL.DUE_DATE).setValue(nextDueDate);
  masterSheet.getRange(rowIdx, MASTER_COL.LAST_COMPLETED_AT).setValue(completedAtStr);
  masterSheet.getRange(rowIdx, MASTER_COL.LAST_COMPLETED_BY).setValue(params.completedBy);
  masterSheet.getRange(rowIdx, MASTER_COL.LAST_PROOF).setValue(params.proof);

  // 4. Refresh views so completed item disappears from Employee_Pending_View immediately
  syncEmployeePendingView(now);
  syncManagerDashboard(now);

  return {
    status: 'COMPLETED',
    logId: logId,
    closedCycleId: currentCycleId,
    nextCycleId: nextCycleId,
    nextDueDate: nextDueDate,
    slaResult: slaResult
  };
}

/**
 * Handles manager acknowledgement checkbox or action notes in Manager_Dashboard.
 */
function handleManagerDashboardEdit_(mgrSheet, row, col, now, actor) {
  if (col !== MGR_ALERT_COL.MGR_ACK && col !== MGR_ALERT_COL.MGR_NOTES) {
    return;
  }

  const rowValues = mgrSheet.getRange(row, 1, 1, 14).getValues()[0];
  const alertId = String(rowValues[MGR_ALERT_COL.ALERT_ID - 1] || '').trim();
  const taskId = String(rowValues[MGR_ALERT_COL.TASK_ID - 1] || '').trim();
  const cycleId = String(rowValues[MGR_ALERT_COL.CYCLE_ID - 1] || '').trim();
  if (!alertId || !taskId || !cycleId) return;

  const isAckChecked = rowValues[MGR_ALERT_COL.MGR_ACK - 1] === true || String(rowValues[MGR_ALERT_COL.MGR_ACK - 1]).toUpperCase() === 'TRUE';
  const notes = String(rowValues[MGR_ALERT_COL.MGR_NOTES - 1] || '').trim();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig_(ss);
  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const escSheet = ss.getSheetByName(SHEETS.ESCALATIONS);
  const masterSheet = ss.getSheetByName(SHEETS.MASTER);

  const escData = escSheet.getDataRange().getValues();
  const ackAtStr = formatDateTime_(now, tz);
  const ackBy = actor || cfg.DEFAULT_MANAGER_EMAIL || 'Manager';

  for (let i = 1; i < escData.length; i++) {
    if (String(escData[i][ESC_COL.ALERT_ID - 1]).trim() === alertId || String(escData[i][ESC_COL.CYCLE_ID - 1]).trim() === cycleId) {
      const escRow = i + 1;
      if (col === MGR_ALERT_COL.MGR_ACK) {
        escSheet.getRange(escRow, ESC_COL.MGR_ACK).setValue(isAckChecked);
        if (isAckChecked) {
          escSheet.getRange(escRow, ESC_COL.ACK_BY).setValue(ackBy);
          escSheet.getRange(escRow, ESC_COL.ACK_AT).setValue(ackAtStr);
        } else {
          escSheet.getRange(escRow, ESC_COL.ACK_BY).setValue('');
          escSheet.getRange(escRow, ESC_COL.ACK_AT).setValue('');
        }
      }
      if (notes) {
        escSheet.getRange(escRow, ESC_COL.MGR_NOTES).setValue(notes);
      }
    }
  }

  const taskInfo = findMasterRowByTaskId_(masterSheet, taskId);
  if (taskInfo && String(taskInfo.data[MASTER_COL.CYCLE_ID - 1]).trim() === cycleId) {
    masterSheet.getRange(taskInfo.row, MASTER_COL.MGR_ACK_CYCLE).setValue(isAckChecked ? cycleId : '');
  }

  syncManagerDashboard(now);
  if (isAckChecked) {
    safeToast_(ss, 'Manager acknowledgement recorded for ' + cycleId + ' by ' + ackBy + '.', 'Acknowledged', 5);
  }
}

/**
 * Scheduled job (every 15 mins) — detects pending/overdue tasks, fires L1 Manager Alerts,
 * and escalates unacknowledged or persistently unresolved tasks to Leadership (L2).
 *
 * Returns a summary object for observability & automated verification.
 */
function runScheduledChecks(nowOverride, mailSink) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadConfig_(ss);
    const tz = cfg.TIMEZONE || 'Asia/Kolkata';
    const now = nowOverride || new Date();

    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const escSheet = ss.getSheetByName(SHEETS.ESCALATIONS);
    const masterData = masterSheet.getDataRange().getValues();
    const existingKeys = getExistingIdempotencyKeys_(escSheet);

    const l1Batch = [];
    const l2Batch = [];
    let updatedCount = 0;

    for (let i = 1; i < masterData.length; i++) {
      const row = masterData[i];
      const rowIdx = i + 1;
      const taskId = String(row[MASTER_COL.TASK_ID - 1] || '').trim();
      const isActive = row[MASTER_COL.ACTIVE - 1] === true || String(row[MASTER_COL.ACTIVE - 1]).toUpperCase() === 'TRUE';
      if (!taskId || !isActive) continue;

      const cycleId = String(row[MASTER_COL.CYCLE_ID - 1] || '').trim();
      const dueDateKey = parseDateKey_(row[MASTER_COL.DUE_DATE - 1], tz);
      const cutoffStr = formatTimeStr_(row[MASTER_COL.CUTOFF_TIME - 1]) || '17:00';
      const freqType = String(row[MASTER_COL.FREQ_TYPE - 1] || 'EVERY_N_DAYS').toUpperCase();
      const windowDays = Number(row[MASTER_COL.WINDOW_DAYS - 1] || 0);

      const cutoffDt = buildCutoffDate_(dueDateKey, cutoffStr, tz);
      const l1GraceMin = freqType === 'DAILY' ? Number(cfg.DAILY_L1_GRACE_MINUTES || 30) : Number(cfg.PORTAL_L1_GRACE_MINUTES || 30);
      const l1ThresholdDt = new Date(cutoffDt.getTime() + l1GraceMin * 60000);

      const l1Key = taskId + '|' + cycleId + '|L1';
      const l2Key = taskId + '|' + cycleId + '|L2';
      const l1AlreadySent = String(row[MASTER_COL.L1_SENT_CYCLE - 1] || '') === cycleId || Boolean(existingKeys[l1Key]);
      const l2AlreadySent = String(row[MASTER_COL.L2_SENT_CYCLE - 1] || '') === cycleId || Boolean(existingKeys[l2Key]);
      const mgrAcked = String(row[MASTER_COL.MGR_ACK_CYCLE - 1] || '') === cycleId || isCycleAckedInEscLog_(escSheet, cycleId);

      // L1: Same-day Manager Alert once past cutoff + grace period
      if (!l1AlreadySent && now.getTime() >= l1ThresholdDt.getTime()) {
        const mgrEmail = String(row[MASTER_COL.MGR_EMAIL - 1] || cfg.DEFAULT_MANAGER_EMAIL || '').trim();
        const alertId = nextAlertId_(escSheet, l1Batch.length + l2Batch.length);
        const sentAtStr = formatDateTime_(now, tz);
        const item = {
          alertId: alertId,
          idempotencyKey: l1Key,
          taskId: taskId,
          cycleId: cycleId,
          taskName: String(row[MASTER_COL.TASK_NAME - 1]),
          assignedTo: String(row[MASTER_COL.ASSIGNED_TO - 1]),
          dueDate: dueDateKey,
          cutoffStr: cutoffStr,
          level: 'L1_MANAGER_ALERT',
          reason: 'Missed cutoff (' + cutoffStr + ' + ' + l1GraceMin + 'm grace)',
          sentTo: mgrEmail,
          sentAt: sentAtStr,
          masterRow: rowIdx
        };
        l1Batch.push(item);
        existingKeys[l1Key] = true;
      }

      // L2: Leadership Escalation (Unacknowledged SLA OR Hard Unresolved SLA)
      const l1SentAt = getL1SentTime_(escSheet, l1Batch, taskId, cycleId) || l1ThresholdDt;
      const l2UnackHours = freqType === 'DAILY' ? Number(cfg.DAILY_L2_UNACK_HOURS || 16) : Number(cfg.PORTAL_L2_UNACK_HOURS || 24);
      const l2UnresolvedHours = freqType === 'DAILY' ? Number(cfg.DAILY_L2_UNRESOLVED_HOURS || 19) : Number(cfg.PORTAL_L2_UNRESOLVED_HOURS || 48);

      const unackDeadlineDt = new Date(l1SentAt.getTime() + l2UnackHours * 3600000);
      const hardUnresolvedDeadlineDt = new Date(cutoffDt.getTime() + l2UnresolvedHours * 3600000);

      let l2Reason = '';
      if (!mgrAcked && now.getTime() >= unackDeadlineDt.getTime()) {
        l2Reason = 'Unacknowledged by Manager within ' + l2UnackHours + 'h SLA';
      } else if (now.getTime() >= hardUnresolvedDeadlineDt.getTime()) {
        l2Reason = 'Unresolved past hard ' + l2UnresolvedHours + 'h escalation SLA';
      }

      if (!l2AlreadySent && (l1AlreadySent || l1Batch.some(function (x) { return x.cycleId === cycleId; })) && l2Reason) {
        const leadershipEmails = String(cfg.LEADERSHIP_EMAILS || '').trim();
        const alertId = nextAlertId_(escSheet, l1Batch.length + l2Batch.length);
        const sentAtStr = formatDateTime_(now, tz);
        const item2 = {
          alertId: alertId,
          idempotencyKey: l2Key,
          taskId: taskId,
          cycleId: cycleId,
          taskName: String(row[MASTER_COL.TASK_NAME - 1]),
          assignedTo: String(row[MASTER_COL.ASSIGNED_TO - 1]),
          dueDate: dueDateKey,
          cutoffStr: cutoffStr,
          level: 'L2_LEADERSHIP_ESCALATION',
          reason: l2Reason,
          sentTo: leadershipEmails,
          sentAt: sentAtStr,
          masterRow: rowIdx,
          mgrAcked: mgrAcked
        };
        l2Batch.push(item2);
        existingKeys[l2Key] = true;
      }

      // Compute & persist accurate Cycle Status
      const effectiveL1 = l1AlreadySent || l1Batch.some(function (x) { return x.cycleId === cycleId; });
      const effectiveL2 = l2AlreadySent || l2Batch.some(function (x) { return x.cycleId === cycleId; });
      const newStatus = computeCycleStatus_(dueDateKey, windowDays, cutoffStr, now, cfg, effectiveL1, effectiveL2);
      if (String(row[MASTER_COL.CYCLE_STATUS - 1]) !== newStatus) {
        masterSheet.getRange(rowIdx, MASTER_COL.CYCLE_STATUS).setValue(newStatus);
        updatedCount++;
      }
    }

    // Persist L1 alerts & send consolidated digest email per manager
    if (l1Batch.length > 0) {
      appendEscalationBatch_(escSheet, l1Batch);
      l1Batch.forEach(function (item) {
        masterSheet.getRange(item.masterRow, MASTER_COL.L1_SENT_CYCLE).setValue(item.cycleId);
      });
      dispatchBatchEmails_(ss, cfg, l1Batch, 'L1', mailSink);
    }

    // Persist L2 escalations & send consolidated escalation email to leadership
    if (l2Batch.length > 0) {
      appendEscalationBatch_(escSheet, l2Batch);
      l2Batch.forEach(function (item) {
        masterSheet.getRange(item.masterRow, MASTER_COL.L2_SENT_CYCLE).setValue(item.cycleId);
      });
      dispatchBatchEmails_(ss, cfg, l2Batch, 'L2', mailSink);
    }

    syncEmployeePendingView(now);
    syncManagerDashboard(now);

    return {
      l1SentCount: l1Batch.length,
      l2SentCount: l2Batch.length,
      statusesUpdated: updatedCount,
      l1Items: l1Batch,
      l2Items: l2Batch
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Syncs both Employee_Pending_View and Manager_Dashboard.
 */
function syncAllViews() {
  const now = new Date();
  syncEmployeePendingView(now);
  syncManagerDashboard(now);
}

/**
 * Materializes Employee_Pending_View from Task_Master.
 * Keeps single-point input columns (I, J, K) cleanly reset per pending cycle.
 */
function syncEmployeePendingView(nowOverride) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig_(ss);
  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const now = nowOverride || new Date();

  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
  const filterEmployee = String(pendingSheet.getRange(2, 2).getValue() || 'All Employees').trim();

  const masterData = masterSheet.getDataRange().getValues();
  const pendingRows = [];

  for (let i = 1; i < masterData.length; i++) {
    const r = masterData[i];
    const taskId = String(r[MASTER_COL.TASK_ID - 1] || '').trim();
    const isActive = r[MASTER_COL.ACTIVE - 1] === true || String(r[MASTER_COL.ACTIVE - 1]).toUpperCase() === 'TRUE';
    if (!taskId || !isActive) continue;

    const assignedTo = String(r[MASTER_COL.ASSIGNED_TO - 1] || '').trim();
    if (filterEmployee && filterEmployee !== 'All Employees' && assignedTo !== filterEmployee) {
      continue;
    }

    const dueDateKey = parseDateKey_(r[MASTER_COL.DUE_DATE - 1], tz);
    const windowDays = Number(r[MASTER_COL.WINDOW_DAYS - 1] || 0);
    const cutoffStr = formatTimeStr_(r[MASTER_COL.CUTOFF_TIME - 1]) || '17:00';
    const cycleId = String(r[MASTER_COL.CYCLE_ID - 1] || '').trim();
    const l1Sent = String(r[MASTER_COL.L1_SENT_CYCLE - 1] || '') === cycleId;
    const l2Sent = String(r[MASTER_COL.L2_SENT_CYCLE - 1] || '') === cycleId;

    const status = computeCycleStatus_(dueDateKey, windowDays, cutoffStr, now, cfg, l1Sent, l2Sent);
    if (status === 'Scheduled') continue; // Future cycle not yet in action window

    const freqType = String(r[MASTER_COL.FREQ_TYPE - 1] || '');
    const intervalDays = Number(r[MASTER_COL.INTERVAL_DAYS - 1] || 1);
    const freqLabel = freqType === 'DAILY' ? 'Daily (Working Days)' : 'Every ' + intervalDays + ' Days';
    const proofType = String(r[MASTER_COL.PROOF_TYPE - 1] || '');
    const proofLabel = proofType === 'TICKET_ID' ? 'Enter Ticket ID (Col I)' : 'WhatsApp Update + Check Box (Col J)';

    pendingRows.push([
      taskId,
      cycleId,
      String(r[MASTER_COL.TASK_NAME - 1] || ''),
      assignedTo,
      freqLabel,
      dueDateKey,
      cutoffStr,
      status,
      '',     // Col I: Employee Ticket ID / Proof input
      false,  // Col J: Daily Done? checkbox
      '',     // Col K: Optional notes
      proofLabel
    ]);
  }

  // Sort urgent items first (Escalated -> Manager Alerted -> Overdue -> Due Today -> Due Soon)
  const priority = { 'Escalated': 1, 'Manager Alerted': 2, 'Overdue': 3, 'Due Today': 4, 'Due Soon': 5 };
  pendingRows.sort(function (a, b) {
    const pa = priority[a[7]] || 9;
    const pb = priority[b[7]] || 9;
    if (pa !== pb) return pa - pb;
    return String(a[5]).localeCompare(String(b[5]));
  });

  // Clear existing rows cleanly
  const maxClear = Math.max(pendingSheet.getLastRow(), PENDING_START_ROW + 20) - PENDING_START_ROW + 1;
  if (maxClear > 0) {
    const clearRange = pendingSheet.getRange(PENDING_START_ROW, 1, maxClear, 12);
    clearRange.clearContent();
    clearRange.removeCheckboxes();
  }

  if (pendingRows.length > 0) {
    const targetRange = pendingSheet.getRange(PENDING_START_ROW, 1, pendingRows.length, 12);
    targetRange.setValues(pendingRows);
    pendingSheet.getRange(PENDING_START_ROW, PENDING_COL.DAILY_DONE, pendingRows.length, 1).insertCheckboxes();
  }

  pendingSheet.getRange(2, 5).setValue(formatDateTime_(now, tz));
  pendingSheet.getRange(2, 8).setValue(pendingRows.length);
}

/**
 * Syncs open/recent alerts onto Manager_Dashboard so the Manager has single-pane visibility & Ack controls.
 */
function syncManagerDashboard(nowOverride) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig_(ss);
  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const now = nowOverride || new Date();

  const mgrSheet = ss.getSheetByName(SHEETS.MANAGER);
  const escSheet = ss.getSheetByName(SHEETS.ESCALATIONS);
  const escData = escSheet.getDataRange().getValues();

  const dashboardRows = [];
  for (let i = 1; i < escData.length; i++) {
    const r = escData[i];
    const alertId = String(r[ESC_COL.ALERT_ID - 1] || '').trim();
    if (!alertId) continue;

    const dueDateKey = parseDateKey_(r[ESC_COL.DUE_DATE - 1], tz);
    const dueDt = buildCutoffDate_(dueDateKey, '17:00', tz);
    const resolutionStatus = String(r[ESC_COL.RESOLUTION_STATUS - 1] || 'Open');
    const unresolvedHours = resolutionStatus === 'Open'
      ? Math.max(0, Math.round(((now.getTime() - dueDt.getTime()) / 3600000) * 10) / 10)
      : 0;

    const mgrAck = r[ESC_COL.MGR_ACK - 1] === true || String(r[ESC_COL.MGR_ACK - 1]).toUpperCase() === 'TRUE';

    dashboardRows.push([
      alertId,
      String(r[ESC_COL.TASK_ID - 1]),
      String(r[ESC_COL.CYCLE_ID - 1]),
      String(r[ESC_COL.TASK_NAME - 1]),
      String(r[ESC_COL.ASSIGNED_TO - 1]),
      dueDateKey,
      String(r[ESC_COL.ALERT_LEVEL - 1]),
      String(r[ESC_COL.SENT_AT - 1]),
      unresolvedHours,
      mgrAck,
      String(r[ESC_COL.ACK_BY - 1] || ''),
      String(r[ESC_COL.ACK_AT - 1] || ''),
      String(r[ESC_COL.MGR_NOTES - 1] || ''),
      resolutionStatus
    ]);
  }

  // Show Open items first, newest on top
  dashboardRows.sort(function (a, b) {
    if (a[13] !== b[13]) return a[13] === 'Open' ? -1 : 1;
    return String(b[0]).localeCompare(String(a[0]));
  });

  const maxClear = Math.max(mgrSheet.getLastRow(), MGR_ALERT_START_ROW + 20) - MGR_ALERT_START_ROW + 1;
  if (maxClear > 0) {
    const clearRange = mgrSheet.getRange(MGR_ALERT_START_ROW, 1, maxClear, 14);
    clearRange.clearContent();
    clearRange.removeCheckboxes();
  }

  if (dashboardRows.length > 0) {
    mgrSheet.getRange(MGR_ALERT_START_ROW, 1, dashboardRows.length, 14).setValues(dashboardRows);
    mgrSheet.getRange(MGR_ALERT_START_ROW, MGR_ALERT_COL.MGR_ACK, dashboardRows.length, 1).insertCheckboxes();
  }
}

/**
 * Optional Webhook Endpoint (for WhatsApp Bot / Google Form / Make.com Daily Update Bridge).
 * Expects JSON: { secret, taskId, cycleId, completedBy, proof, notes }
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfg = loadConfig_(ss);
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (cfg.WEBHOOK_SECRET && payload.secret !== cfg.WEBHOOK_SECRET) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Unauthorized' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const taskInfo = findMasterRowByTaskId_(masterSheet, payload.taskId || 'TSK-001');
    if (!taskInfo) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Task not found' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const cycleId = payload.cycleId || String(taskInfo.data[MASTER_COL.CYCLE_ID - 1]);
    const res = completeTaskCycle_({
      taskId: taskInfo.data[MASTER_COL.TASK_ID - 1],
      expectedCycleId: cycleId,
      proof: payload.proof || 'WhatsApp Group Update Webhook',
      notes: payload.notes || '',
      completedBy: payload.completedBy || String(taskInfo.data[MASTER_COL.ASSIGNED_TO - 1]),
      channel: 'WhatsApp Webhook',
      now: new Date()
    });

    return ContentService.createTextOutput(JSON.stringify({ ok: true, result: res }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Optional Web App GET Endpoint for 1-click Manager Acknowledgement from Email Links.
 * Example: <webAppUrl>?action=ack&alertId=ALT-0001&by=manager@alloinnoware.com
 */
function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.action === 'ack' && params.alertId) {
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const mgrSheet = ss.getSheetByName(SHEETS.MANAGER);
      const data = mgrSheet.getDataRange().getValues();
      for (let i = MGR_ALERT_START_ROW - 1; i < data.length; i++) {
        if (String(data[i][MGR_ALERT_COL.ALERT_ID - 1]).trim() === params.alertId) {
          mgrSheet.getRange(i + 1, MGR_ALERT_COL.MGR_ACK).setValue(true);
          handleManagerDashboardEdit_(mgrSheet, i + 1, MGR_ALERT_COL.MGR_ACK, new Date(), params.by || 'Manager (Email Link)');
          return HtmlService.createHtmlOutput('<h3>Acknowledged ' + params.alertId + '</h3><p>Recorded in Allo Innoware Ops Tracker.</p>');
        }
      }
    } finally {
      lock.releaseLock();
    }
  }
  return HtmlService.createHtmlOutput('<h3>Allo Innoware Recurring Task Ops API</h3><p>Active.</p>');
}

// ============================================================================
// RECURRENCE, STATUS & SLA HELPERS
// ============================================================================

function computeNextDueDate_(masterRow, currentDueDateKey, completionNow, cfg) {
  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const freqType = String(masterRow[MASTER_COL.FREQ_TYPE - 1] || 'EVERY_N_DAYS').toUpperCase();
  const intervalDays = Math.max(1, Number(masterRow[MASTER_COL.INTERVAL_DAYS - 1] || 1));
  const anchor = String(masterRow[MASTER_COL.SCHEDULE_ANCHOR - 1] || 'DUE_DATE').toUpperCase();

  const workingDays = parseWorkingDays_(cfg.WORKING_DAYS || '1,2,3,4,5,6');
  const holidays = parseHolidaySet_(cfg.HOLIDAYS || '');
  const todayKey = formatDateKey_(completionNow, tz);

  if (freqType === 'DAILY') {
    // If completing a past-due daily task on a later working day, queue next working day after max(dueDate, today)
    const baseKey = currentDueDateKey >= todayKey ? currentDueDateKey : todayKey;
    return nextWorkingDayKey_(baseKey, workingDays, holidays);
  }

  const baseDateKey = anchor === 'COMPLETION_DATE' ? todayKey : currentDueDateKey;
  let candidateKey = addDaysToKey_(baseDateKey, intervalDays);
  // If candidate lands on a non-working day / holiday, roll forward to next working day
  while (!isWorkingDayKey_(candidateKey, workingDays, holidays)) {
    candidateKey = addDaysToKey_(candidateKey, 1);
  }
  return candidateKey;
}

function computeCycleStatus_(dueDateKey, windowDays, cutoffStr, now, cfg, l1Sent, l2Sent) {
  if (l2Sent) return 'Escalated';
  if (l1Sent) return 'Manager Alerted';

  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const todayKey = formatDateKey_(now, tz);
  const cutoffDt = buildCutoffDate_(dueDateKey, cutoffStr, tz);

  if (now.getTime() > cutoffDt.getTime() || todayKey > dueDateKey) {
    return 'Overdue';
  }
  if (todayKey === dueDateKey) {
    return 'Due Today';
  }
  const windowStartKey = addDaysToKey_(dueDateKey, -Math.max(0, windowDays));
  if (todayKey >= windowStartKey) {
    return 'Due Soon';
  }
  return 'Scheduled';
}

function dispatchBatchEmails_(ss, cfg, items, level, mailSink) {
  const dryRun = String(cfg.DRY_RUN_EMAILS || 'FALSE').toUpperCase() === 'TRUE';
  const grouped = {};

  items.forEach(function (item) {
    const recipient = item.sentTo || cfg.DEFAULT_MANAGER_EMAIL;
    if (!grouped[recipient]) grouped[recipient] = [];
    grouped[recipient].push(item);
  });

  const sheetUrl = ss.getUrl ? ss.getUrl() : '';
  Object.keys(grouped).forEach(function (recipient) {
    const list = grouped[recipient];
    const subject = level === 'L1'
      ? '[Allo Ops — Same-Day Alert] ' + list.length + ' Pending Recurring Task(s) Missed Cutoff'
      : '[Allo Ops — LEADERSHIP ESCALATION] ' + list.length + ' Unresolved / Unacknowledged Task(s)';

    const lines = [
      level === 'L1'
        ? 'The following recurring operational task(s) passed their scheduled cutoff and require manager follow-up & acknowledgement:'
        : 'URGENT: The following recurring operational task(s) breached SLA and are escalated to Leadership:',
      ''
    ];
    list.forEach(function (it, idx) {
      lines.push(
        (idx + 1) + '. [' + it.taskId + ' / ' + it.cycleId + '] ' + it.taskName +
        ' | Assignee: ' + it.assignedTo +
        ' | Due: ' + it.dueDate + ' ' + it.cutoffStr +
        ' | Reason: ' + it.reason
      );
    });
    lines.push('');
    lines.push('Manager Action Required: Open Manager_Dashboard tab, review item(s), check "Manager Ack?", and record follow-up notes.');
    if (sheetUrl) lines.push('Sheet Link: ' + sheetUrl);

    const body = lines.join('\n');
    if (mailSink) {
      mailSink.push({ to: recipient, subject: subject, body: body, level: level, items: list });
    }
    if (!dryRun && recipient) {
      MailApp.sendEmail({ to: recipient, subject: subject, body: body });
    }
  });
}

function appendEscalationBatch_(escSheet, items) {
  const rows = items.map(function (it) {
    return [
      it.alertId,
      it.idempotencyKey,
      it.taskId,
      it.cycleId,
      it.taskName,
      it.assignedTo,
      it.dueDate,
      false,
      it.level,
      it.reason,
      it.sentTo,
      it.sentAt,
      'Open',
      '',
      '',
      '',
      ''
    ];
  });
  const startRow = escSheet.getLastRow() + 1;
  escSheet.getRange(startRow, 1, rows.length, 17).setValues(rows);
  escSheet.getRange(startRow, ESC_COL.MGR_ACK, rows.length, 1).insertCheckboxes();
}

function resolveEscalationsForCycle_(escSheet, cycleId, resolvedAtStr) {
  const data = escSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][ESC_COL.CYCLE_ID - 1]).trim() === cycleId && String(data[i][ESC_COL.RESOLUTION_STATUS - 1]).trim() === 'Open') {
      escSheet.getRange(i + 1, ESC_COL.RESOLUTION_STATUS).setValue('Resolved');
      escSheet.getRange(i + 1, ESC_COL.RESOLVED_AT).setValue(resolvedAtStr);
    }
  }
}

// ============================================================================
// UTILITY HELPERS
// ============================================================================

function loadConfig_(ss) {
  const sheet = ss.getSheetByName(SHEETS.CONFIG);
  const values = sheet.getDataRange().getValues();
  const cfg = {};
  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][0] || '').trim();
    if (k) cfg[k] = String(values[i][1] === undefined || values[i][1] === null ? '' : values[i][1]).trim();
  }
  return cfg;
}

function findMasterRowByTaskId_(masterSheet, taskId) {
  const data = masterSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][MASTER_COL.TASK_ID - 1] || '').trim() === taskId) {
      return { row: i + 1, data: data[i] };
    }
  }
  return null;
}

function hasCompletionForCycle_(completionSheet, cycleId) {
  const data = completionSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2] || '').trim() === cycleId) return true;
  }
  return false;
}

function getExistingIdempotencyKeys_(escSheet) {
  const data = escSheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const k = String(data[i][ESC_COL.IDEMPOTENCY_KEY - 1] || '').trim();
    if (k) map[k] = true;
  }
  return map;
}

function isCycleAckedInEscLog_(escSheet, cycleId) {
  const data = escSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][ESC_COL.CYCLE_ID - 1]).trim() === cycleId) {
      const ack = data[i][ESC_COL.MGR_ACK - 1];
      if (ack === true || String(ack).toUpperCase() === 'TRUE') return true;
    }
  }
  return false;
}

function getL1SentTime_(escSheet, newL1Batch, taskId, cycleId) {
  const data = escSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][ESC_COL.TASK_ID - 1]).trim() === taskId &&
        String(data[i][ESC_COL.CYCLE_ID - 1]).trim() === cycleId &&
        String(data[i][ESC_COL.ALERT_LEVEL - 1]).trim() === 'L1_MANAGER_ALERT') {
      const parsed = parseDateTimeVal_(data[i][ESC_COL.SENT_AT - 1]);
      if (parsed) return parsed;
    }
  }
  for (let j = 0; j < newL1Batch.length; j++) {
    if (newL1Batch[j].cycleId === cycleId) {
      const p = parseDateTimeVal_(newL1Batch[j].sentAt);
      if (p) return p;
    }
  }
  return null;
}

function parseDateTimeVal_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  const s = String(val || '').trim();
  if (!s) return null;
  const parsed = new Date(s.replace(' ', 'T') + '+05:30');
  return isNaN(parsed.getTime()) ? null : parsed;
}

function nextAlertId_(escSheet, offset) {
  const num = Math.max(1, escSheet.getLastRow() + offset);
  return 'ALT-' + pad4_(num);
}

function getActorEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (err) {
    return '';
  }
}

function safeToast_(ss, msg, title, seconds) {
  try {
    if (ss && ss.toast) ss.toast(msg, title, seconds);
  } catch (e) {}
}

function parseDateKey_(val, tz) {
  if (val instanceof Date) return Utilities.formatDate(val, tz, 'yyyy-MM-dd');
  return String(val || '').trim().slice(0, 10);
}

function formatDateKey_(date, tz) {
  return Utilities.formatDate(date, tz, 'yyyy-MM-dd');
}

function formatDateTime_(date, tz) {
  return Utilities.formatDate(date, tz, 'yyyy-MM-dd HH:mm:ss');
}

function formatTimeStr_(val) {
  if (val instanceof Date) {
    return pad2_(val.getHours()) + ':' + pad2_(val.getMinutes());
  }
  const s = String(val || '').trim();
  if (/^\d{1,2}:\d{2}/.test(s)) {
    const parts = s.split(':');
    return pad2_(Number(parts[0])) + ':' + pad2_(Number(parts[1]));
  }
  return s;
}

function buildCutoffDate_(dateKey, timeStr, tz) {
  return Utilities.parseDate(dateKey + ' ' + timeStr, tz, 'yyyy-MM-dd HH:mm');
}

function addDaysToKey_(dateKey, days) {
  const parts = dateKey.split('-').map(Number);
  const dt = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2] + days));
  return dt.toISOString().slice(0, 10);
}

function parseWorkingDays_(str) {
  const set = {};
  String(str).split(',').forEach(function (s) {
    const n = Number(s.trim());
    if (!isNaN(n)) set[n] = true;
  });
  return set;
}

function parseHolidaySet_(str) {
  const set = {};
  String(str).split(',').forEach(function (s) {
    const t = s.trim();
    if (t) set[t] = true;
  });
  return set;
}

function isWorkingDayKey_(dateKey, workingDays, holidays) {
  if (holidays[dateKey]) return false;
  const parts = dateKey.split('-').map(Number);
  const dow = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2])).getUTCDay();
  return Boolean(workingDays[dow]);
}

function nextWorkingDayKey_(dateKey, workingDays, holidays) {
  let candidate = addDaysToKey_(dateKey, 1);
  let guard = 0;
  while (!isWorkingDayKey_(candidate, workingDays, holidays) && guard < 30) {
    candidate = addDaysToKey_(candidate, 1);
    guard++;
  }
  return candidate;
}

function pad2_(n) { return (n < 10 ? '0' : '') + n; }
function pad3_(n) { return (n < 10 ? '00' : n < 100 ? '0' : '') + n; }
function pad4_(n) { return (n < 10 ? '000' : n < 100 ? '00' : n < 1000 ? '0' : '') + n; }

// ============================================================================
// DEMO DATA SEEDER & IN-SHEET 8-TEST VERIFICATION SUITE
// ============================================================================

/**
 * Resets the workbook to a clean baseline with the 4 core assignment tasks + extra demo test scenario.
 */
function resetDemoScenario(nowOverride) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = loadConfig_(ss);
  const tz = cfg.TIMEZONE || 'Asia/Kolkata';
  const now = nowOverride || new Date();
  const todayKey = formatDateKey_(now, tz);
  const mgrEmail = cfg.DEFAULT_MANAGER_EMAIL || 'manager.ops@alloinnoware.example';

  const masterSheet = ss.getSheetByName(SHEETS.MASTER);
  const compSheet = ss.getSheetByName(SHEETS.COMPLETIONS);
  const escSheet = ss.getSheetByName(SHEETS.ESCALATIONS);

  if (masterSheet.getLastRow() > 1) masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 23).clearContent();
  if (compSheet.getLastRow() > 1) compSheet.getRange(2, 1, compSheet.getLastRow() - 1, 15).clearContent();
  if (escSheet.getLastRow() > 1) {
    const r = escSheet.getRange(2, 1, escSheet.getLastRow() - 1, 17);
    r.clearContent();
    r.removeCheckboxes();
  }

  const seedRows = [
    ['TSK-001', 'Daily Operations Update', 'Employee A', 'emp.a@alloinnoware.example', mgrEmail, 'DAILY', 1, 'WORKING_DAY', 0, '18:00', 'WHATSAPP_CHECK', '', true, 1, 'Due Today', 'TSK-001-C001', todayKey, '', '', '', '', '', ''],
    ['TSK-002', 'Portal Task A', 'Employee B', 'emp.b@alloinnoware.example', mgrEmail, 'EVERY_N_DAYS', 7, 'DUE_DATE', 2, '17:00', 'TICKET_ID', '^[A-Za-z0-9_-]{3,}$', true, 1, 'Due Today', 'TSK-002-C001', todayKey, '', '', '', '', '', ''],
    ['TSK-003', 'Portal Task B', 'Employee C', 'emp.c@alloinnoware.example', mgrEmail, 'EVERY_N_DAYS', 15, 'DUE_DATE', 3, '17:00', 'TICKET_ID', '^[A-Za-z0-9_-]{3,}$', true, 1, 'Due Today', 'TSK-003-C001', todayKey, '', '', '', '', '', ''],
    ['TSK-004', 'Portal Task C', 'Employee D', 'emp.d@alloinnoware.example', mgrEmail, 'EVERY_N_DAYS', 30, 'DUE_DATE', 3, '17:00', 'TICKET_ID', '^[A-Za-z0-9_-]{3,}$', true, 1, 'Due Today', 'TSK-004-C001', todayKey, '', '', '', '', '', '']
  ];
  masterSheet.getRange(2, 1, seedRows.length, 23).setValues(seedRows);

  const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
  pendingSheet.getRange(2, 2).setValue('All Employees');
  syncEmployeePendingView(now);
  syncManagerDashboard(now);
}

/**
 * Runs all 8 assignment test cases safely (with DRY_RUN_EMAILS forced in-memory via mailSink,
 * then restores demo baseline) and writes a structured report to Test_Results.
 */
function runAllTests() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName(SHEETS.CONFIG);
  const dryRunRow = findConfigRow_(cfgSheet, 'DRY_RUN_EMAILS');
  const prevDryRun = dryRunRow ? cfgSheet.getRange(dryRunRow, 2).getValue() : 'FALSE';
  if (dryRunRow) cfgSheet.getRange(dryRunRow, 2).setValue('TRUE');

  const results = [];
  const baseDate = new Date('2026-12-14T10:00:00+05:30'); // Monday

  try {
    resetDemoScenario(baseDate);
    const pendingSheet = ss.getSheetByName(SHEETS.PENDING);
    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const mgrSheet = ss.getSheetByName(SHEETS.MANAGER);

    // TEST 1 & 2: Single-point completion of Portal Task A (7-day) & Recurring cycle rollover
    const rowB = findPendingRowByTaskId_(pendingSheet, 'TSK-002');
    pendingSheet.getRange(rowB, PENDING_COL.PROOF_INPUT).setValue('TKT-7001');
    onEditHandler({ range: pendingSheet.getRange(rowB, PENDING_COL.PROOF_INPUT), value: 'TKT-7001' }, new Date('2026-12-14T11:30:00+05:30'), 'emp.b@alloinnoware.example');
    const masterB = findMasterRowByTaskId_(masterSheet, 'TSK-002').data;
    const t1Pass = Number(masterB[MASTER_COL.CYCLE_NUM - 1]) === 2 &&
      String(masterB[MASTER_COL.CYCLE_ID - 1]) === 'TSK-002-C002' &&
      parseDateKey_(masterB[MASTER_COL.DUE_DATE - 1], 'Asia/Kolkata') === '2026-12-21';
    results.push(['Test 1 — Recurring cycle (7d)', t1Pass ? 'PASS' : 'FAIL', 'Cycle rolled to ' + masterB[MASTER_COL.CYCLE_ID - 1] + ', next due ' + parseDateKey_(masterB[MASTER_COL.DUE_DATE - 1], 'Asia/Kolkata')]);

    const t2Pass = !findPendingRowByTaskId_(pendingSheet, 'TSK-002') && String(masterB[MASTER_COL.LAST_PROOF - 1]) === 'TKT-7001';
    results.push(['Test 2 — Single-point completion', t2Pass ? 'PASS' : 'FAIL', 'Single edit on Employee_Pending_View logged TKT-7001 & cleared pending row']);

    // TEST 3: Daily task completion via 1-click checkbox
    const rowA = findPendingRowByTaskId_(pendingSheet, 'TSK-001');
    pendingSheet.getRange(rowA, PENDING_COL.PROOF_INPUT).setValue('Posted EOD sales update in WhatsApp');
    pendingSheet.getRange(rowA, PENDING_COL.DAILY_DONE).setValue(true);
    onEditHandler({ range: pendingSheet.getRange(rowA, PENDING_COL.DAILY_DONE), value: 'TRUE' }, new Date('2026-12-14T17:15:00+05:30'), 'emp.a@alloinnoware.example');
    const masterA = findMasterRowByTaskId_(masterSheet, 'TSK-001').data;
    const t3Pass = String(masterA[MASTER_COL.CYCLE_ID - 1]) === 'TSK-001-C002' &&
      parseDateKey_(masterA[MASTER_COL.DUE_DATE - 1], 'Asia/Kolkata') === '2026-12-15';
    results.push(['Test 3 — Daily task method', t3Pass ? 'PASS' : 'FAIL', '1-click checkbox + snippet closed C001; next working day: ' + parseDateKey_(masterA[MASTER_COL.DUE_DATE - 1], 'Asia/Kolkata')]);

    // TEST 7 (early boundary): At 17:15 (within 30-min grace after 17:00), NO L1 alert yet
    const sinkBoundary = [];
    const resBoundary = runScheduledChecks(new Date('2026-12-14T17:15:00+05:30'), sinkBoundary);

    // TEST 4: Same-day manager alert at 17:35 (past 17:00 + 30m grace) for TSK-003 & TSK-004
    const sinkL1 = [];
    const resL1 = runScheduledChecks(new Date('2026-12-14T17:35:00+05:30'), sinkL1);
    const t4Pass = resL1.l1SentCount === 2 && sinkL1.length === 1; // 2 items batched into 1 same-day manager digest email
    results.push(['Test 4 — Same-day manager alert', t4Pass ? 'PASS' : 'FAIL', 'Triggered ' + resL1.l1SentCount + ' L1 alerts in ' + sinkL1.length + ' batched manager email at 17:35']);

    // TEST 5: Manager acknowledges TSK-003 in Manager_Dashboard, then Employee C completes it
    const alertRowC = findManagerAlertRowByTaskId_(mgrSheet, 'TSK-003');
    mgrSheet.getRange(alertRowC, MGR_ALERT_COL.MGR_NOTES).setValue('Followed up with Employee C; ticket arriving');
    mgrSheet.getRange(alertRowC, MGR_ALERT_COL.MGR_ACK).setValue(true);
    onEditHandler({ range: mgrSheet.getRange(alertRowC, MGR_ALERT_COL.MGR_ACK), value: 'TRUE' }, new Date('2026-12-14T18:10:00+05:30'), 'manager.ops@alloinnoware.example');
    const masterC1 = findMasterRowByTaskId_(masterSheet, 'TSK-003').data;
    const t5Acked = String(masterC1[MASTER_COL.MGR_ACK_CYCLE - 1]) === 'TSK-003-C001';

    // Employee C subsequently resolves TSK-003
    const rowC = findPendingRowByTaskId_(pendingSheet, 'TSK-003');
    pendingSheet.getRange(rowC, PENDING_COL.PROOF_INPUT).setValue('TKT-1509');
    onEditHandler({ range: pendingSheet.getRange(rowC, PENDING_COL.PROOF_INPUT), value: 'TKT-1509' }, new Date('2026-12-15T11:00:00+05:30'), 'emp.c@alloinnoware.example');
    const masterC2 = findMasterRowByTaskId_(masterSheet, 'TSK-003').data;
    const t5Pass = t5Acked && String(masterC2[MASTER_COL.CYCLE_ID - 1]) === 'TSK-003-C002' && parseDateKey_(masterC2[MASTER_COL.DUE_DATE - 1], 'Asia/Kolkata') === '2026-12-29';
    results.push(['Test 5 — Manager ack & resolution', t5Pass ? 'PASS' : 'FAIL', 'Manager Ack recorded; subsequent TKT-1509 resolved alert & rolled 15d task to 2026-12-29']);

    // TEST 6: Leadership escalation (TSK-004 was NEVER acknowledged by manager, >24h after L1 at 17:35 on Dec 14)
    const sinkL2 = [];
    const resL2 = runScheduledChecks(new Date('2026-12-15T18:00:00+05:30'), sinkL2);
    const t6Pass = resL2.l2SentCount === 1 && resL2.l2Items[0].taskId === 'TSK-004';
    results.push(['Test 6 — Leadership escalation', t6Pass ? 'PASS' : 'FAIL', 'TSK-004 escalated to leadership after 24h unacknowledged SLA']);

    // TEST 7: Timing/SLA boundaries verified
    const t7Pass = resBoundary.l1SentCount === 0 && resL1.l1SentCount === 2 && resL2.l2SentCount === 1;
    results.push(['Test 7 — Escalation timing SLA', t7Pass ? 'PASS' : 'FAIL', 'Grace window respected at 17:15 (0 alerts); L1 at 17:35; L2 at +24h']);

    // TEST 8: Idempotency — re-run scheduler 2 more times & replay duplicate completion
    const sinkDup1 = [];
    const sinkDup2 = [];
    const dupRun1 = runScheduledChecks(new Date('2026-12-15T18:10:00+05:30'), sinkDup1);
    const dupRun2 = runScheduledChecks(new Date('2026-12-15T18:20:00+05:30'), sinkDup2);
    const replayComp = completeTaskCycle_({
      taskId: 'TSK-002',
      expectedCycleId: 'TSK-002-C001',
      proof: 'TKT-7001',
      completedBy: 'emp.b@alloinnoware.example',
      now: new Date('2026-12-15T18:20:00+05:30')
    });
    const t8Pass = dupRun1.l1SentCount === 0 && dupRun1.l2SentCount === 0 &&
      dupRun2.l1SentCount === 0 && dupRun2.l2SentCount === 0 &&
      sinkDup1.length === 0 && sinkDup2.length === 0 &&
      replayComp.status === 'ALREADY_COMPLETED';
    results.push(['Test 8 — No duplicate alerts/work', t8Pass ? 'PASS' : 'FAIL', '2 repeated runs produced 0 duplicate emails & replay completion was blocked (' + replayComp.status + ')']);

    writeTestResultsSheet_(ss, results, new Date());
  } finally {
    if (dryRunRow) cfgSheet.getRange(dryRunRow, 2).setValue(prevDryRun);
    resetDemoScenario(new Date());
  }

  return results;
}

function writeTestResultsSheet_(ss, results, ranAt) {
  let sheet = ss.getSheetByName(SHEETS.TEST_RESULTS);
  if (!sheet) sheet = ss.insertSheet(SHEETS.TEST_RESULTS);
  sheet.clear();
  sheet.getRange(1, 1, 1, 3).setValues([['Test Case', 'Status', 'Observed Evidence (' + formatDateTime_(ranAt, 'Asia/Kolkata') + ')']]);
  sheet.getRange(2, 1, results.length, 3).setValues(results);
}

function findConfigRow_(cfgSheet, key) {
  const data = cfgSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === key) return i + 1;
  }
  return null;
}

function findPendingRowByTaskId_(pendingSheet, taskId) {
  const data = pendingSheet.getDataRange().getValues();
  for (let i = PENDING_START_ROW - 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === taskId) return i + 1;
  }
  return null;
}

function findManagerAlertRowByTaskId_(mgrSheet, taskId) {
  const data = mgrSheet.getDataRange().getValues();
  for (let i = MGR_ALERT_START_ROW - 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === taskId) return i + 1;
  }
  return null;
}
