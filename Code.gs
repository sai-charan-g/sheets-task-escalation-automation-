/**
 * Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation Automation
 *
 * Tabs required in the Google Sheet:
 *   1. Task_Master
 *   2. Active_Tasks
 *   3. Completion_Log
 *   4. Manager_Dashboard (formula-driven view)
 */

const SHEETS = {
  MASTER: 'Task_Master',
  ACTIVE: 'Active_Tasks',
  LOG: 'Completion_Log',
};

const MASTER_COL = {
  TASK_ID: 1,
  TASK_NAME: 2,
  ASSIGNED_TO: 3,
  EMPLOYEE_EMAIL: 4,
  FREQUENCY_DAYS: 5,
  WORKING_DAYS_ONLY: 6,
  CUTOFF_HOUR: 7,
  ESCALATION_HOURS: 8,
  PROOF_TYPE: 9,
  NEXT_DUE_DATE: 10,
  MANAGER_EMAIL: 11,
  LEADERSHIP_EMAIL: 12,
  ACTIVE: 13,
};

const ACTIVE_COL = {
  CYCLE_ID: 1,
  TASK_ID: 2,
  TASK_NAME: 3,
  ASSIGNED_TO: 4,
  DUE_DATE: 5,
  STATUS: 6,
  REQUIRED_PROOF: 7,
  COMPLETION_PROOF: 8,
  COMPLETED_BY: 9,
  COMPLETED_AT: 10,
  MANAGER_ALERT_SENT_AT: 11,
  MANAGER_ACK: 12,
  MANAGER_ACK_AT: 13,
  LEADERSHIP_ESCALATED_AT: 14,
};

/**
 * Adds a custom menu to the Google Sheet for easy testing & administration.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Allo Ops Automation')
    .addItem('1. Generate Due Tasks Now', 'generateDueTasks')
    .addItem('2. Check Alerts & Escalations Now', 'checkAlertsAndEscalations')
    .addSeparator()
    .addItem('Initialize Sheet Headers & Demo Data', 'setupDemoSheet')
    .addItem('Setup Automatic Triggers', 'setupTriggers')
    .addToUi();
}

/**
 * One-time setup helper: populates headers, 4 dummy tasks, and Manager_Dashboard formulas.
 */
function setupDemoSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userEmail = Session.getActiveUser().getEmail() || 'test@example.com';
  const today = stripTime(new Date());

  const master = ss.getSheetByName(SHEETS.MASTER) || ss.insertSheet(SHEETS.MASTER);
  master.clearContents();
  master.getRange(1, 1, 5, 13).setValues([
    ['Task_ID', 'Task_Name', 'Assigned_To', 'Employee_Email', 'Frequency_Days', 'Working_Days_Only', 'Cutoff_Hour', 'Escalation_Hours', 'Proof_Type', 'Next_Due_Date', 'Manager_Email', 'Leadership_Email', 'Active'],
    ['TSK-01', 'Daily Operations Update', 'Employee A', userEmail, 1, true, 18, 18, 'WhatsApp Update Confirmation', today, userEmail, userEmail, true],
    ['TSK-02', 'Portal Task A', 'Employee B', userEmail, 7, false, 18, 18, 'Ticket ID', today, userEmail, userEmail, true],
    ['TSK-03', 'Portal Task B', 'Employee C', userEmail, 15, false, 18, 18, 'Ticket ID', today, userEmail, userEmail, true],
    ['TSK-04', 'Portal Task C', 'Employee D', userEmail, 30, false, 18, 18, 'Ticket ID', today, userEmail, userEmail, true],
  ]);
  master.setFrozenRows(1);
  master.getRange(1, 1, 1, 13).setFontWeight('bold');

  const active = ss.getSheetByName(SHEETS.ACTIVE) || ss.insertSheet(SHEETS.ACTIVE);
  active.clearContents();
  active.getRange(1, 1, 1, 14).setValues([[
    'Cycle_ID', 'Task_ID', 'Task_Name', 'Assigned_To', 'Due_Date', 'Status',
    'Required_Proof', 'Completion_Proof', 'Completed_By', 'Completed_At',
    'Manager_Alert_Sent_At', 'Manager_Ack', 'Manager_Ack_At', 'Leadership_Escalated_At',
  ]]);
  active.setFrozenRows(1);
  active.getRange(1, 1, 1, 14).setFontWeight('bold');

  const log = ss.getSheetByName(SHEETS.LOG) || ss.insertSheet(SHEETS.LOG);
  log.clearContents();
  log.getRange(1, 1, 1, 9).setValues([[
    'Cycle_ID', 'Task_ID', 'Task_Name', 'Assigned_To', 'Due_Date',
    'Completed_By', 'Completed_At', 'Completion_Proof', 'Was_Overdue',
  ]]);
  log.setFrozenRows(1);
  log.getRange(1, 1, 1, 9).setFontWeight('bold');

  const dash = ss.getSheetByName('Manager_Dashboard') || ss.insertSheet('Manager_Dashboard');
  dash.clearContents();
  dash.getRange('A1').setValue('Pending & Overdue Tasks').setFontWeight('bold');
  dash.getRange('A2').setFormula('=IFERROR(FILTER(Active_Tasks!A2:N, Active_Tasks!F2:F<>"Completed"), "All tasks completed!")');
  dash.getRange('A15').setValue('Awaiting Manager Acknowledgement').setFontWeight('bold');
  dash.getRange('A16').setFormula('=IFERROR(FILTER(Active_Tasks!A2:N, Active_Tasks!K2:K<>"", Active_Tasks!L2:L=FALSE), "No alerts awaiting acknowledgement")');
}

/**
 * Installs required triggers idempotently (removes existing project triggers first).
 */
function setupTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach((trigger) => ScriptApp.deleteTrigger(trigger));

  ScriptApp.newTrigger('handleEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ScriptApp.newTrigger('generateDueTasks')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();

  ScriptApp.newTrigger('checkAlertsAndEscalations')
    .timeBased()
    .everyHours(1)
    .create();

  SpreadsheetApp.getUi().alert('Triggers installed: handleEdit (onEdit), generateDueTasks (9 AM daily), checkAlertsAndEscalations (hourly).');
}

/**
 * Generates due task cycles in Active_Tasks from Task_Master.
 * Idempotent: uses Cycle_ID (Task_ID + "_" + yyyy-MM-dd) to prevent duplicate cycles.
 */
function generateDueTasks() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    Logger.log('generateDueTasks: Could not acquire lock.');
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const activeSheet = ss.getSheetByName(SHEETS.ACTIVE);
    const logSheet = ss.getSheetByName(SHEETS.LOG);

    if (!masterSheet || !activeSheet || !logSheet) {
      throw new Error('Missing one or more required sheets: Task_Master, Active_Tasks, Completion_Log');
    }

    const tz = ss.getSpreadsheetTimeZone();
    const today = stripTime(new Date());
    const existingCycles = getExistingCycleIds(activeSheet, logSheet);

    const masterLastRow = masterSheet.getLastRow();
    if (masterLastRow < 2) return;

    const masterRows = masterSheet.getRange(2, 1, masterLastRow - 1, MASTER_COL.ACTIVE).getValues();
    const rowsToAppend = [];

    masterRows.forEach((row) => {
      const isActive = row[MASTER_COL.ACTIVE - 1] === true || String(row[MASTER_COL.ACTIVE - 1]).toUpperCase() === 'TRUE';
      if (!isActive) return;

      const taskId = String(row[MASTER_COL.TASK_ID - 1]).trim();
      const taskName = row[MASTER_COL.TASK_NAME - 1];
      const assignedTo = row[MASTER_COL.ASSIGNED_TO - 1];
      const workingDaysOnly = row[MASTER_COL.WORKING_DAYS_ONLY - 1] === true || String(row[MASTER_COL.WORKING_DAYS_ONLY - 1]).toUpperCase() === 'TRUE';
      const proofType = row[MASTER_COL.PROOF_TYPE - 1];
      const rawDueDate = row[MASTER_COL.NEXT_DUE_DATE - 1];

      if (!taskId || !rawDueDate) return;

      const dueDate = stripTime(new Date(rawDueDate));
      if (dueDate.getTime() > today.getTime()) return;
      if (workingDaysOnly && isWeekend(today)) return;

      const dueDateStr = Utilities.formatDate(dueDate, tz, 'yyyy-MM-dd');
      const cycleId = `${taskId}_${dueDateStr}`;

      if (existingCycles.has(cycleId)) return;

      existingCycles.add(cycleId);
      rowsToAppend.push([
        cycleId,
        taskId,
        taskName,
        assignedTo,
        dueDate,
        'Pending',
        proofType,
        '',    // Completion_Proof
        '',    // Completed_By
        '',    // Completed_At
        '',    // Manager_Alert_Sent_At
        false, // Manager_Ack
        '',    // Manager_Ack_At
        '',    // Leadership_Escalated_At
      ]);
    });

    if (rowsToAppend.length > 0) {
      const startRow = activeSheet.getLastRow() + 1;
      activeSheet.getRange(startRow, 1, rowsToAppend.length, ACTIVE_COL.LEADERSHIP_ESCALATED_AT).setValues(rowsToAppend);
      activeSheet.getRange(startRow, ACTIVE_COL.MANAGER_ACK, rowsToAppend.length, 1).insertCheckboxes();
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Installable onEdit trigger for single-point task completion and manager acknowledgement.
 */
function handleEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEETS.ACTIVE) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row < 2 || e.range.getNumRows() > 1) return;

  if (col !== ACTIVE_COL.COMPLETION_PROOF && col !== ACTIVE_COL.MANAGER_ACK) return;

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    Logger.log('handleEdit: Could not acquire lock.');
    return;
  }

  try {
    const rowValues = sheet.getRange(row, 1, 1, ACTIVE_COL.LEADERSHIP_ESCALATED_AT).getValues()[0];
    const now = new Date();

    if (col === ACTIVE_COL.MANAGER_ACK) {
      const isAcked = rowValues[ACTIVE_COL.MANAGER_ACK - 1] === true;
      if (isAcked && !rowValues[ACTIVE_COL.MANAGER_ACK_AT - 1]) {
        sheet.getRange(row, ACTIVE_COL.MANAGER_ACK_AT).setValue(now);
      }
      return;
    }

    // Single-point completion when Completion_Proof is entered
    const proof = String(rowValues[ACTIVE_COL.COMPLETION_PROOF - 1] || '').trim();
    const currentStatus = String(rowValues[ACTIVE_COL.STATUS - 1] || '').trim();
    if (!proof || currentStatus === 'Completed') return;

    const cycleId = rowValues[ACTIVE_COL.CYCLE_ID - 1];
    const taskId = rowValues[ACTIVE_COL.TASK_ID - 1];
    const taskName = rowValues[ACTIVE_COL.TASK_NAME - 1];
    const assignedTo = rowValues[ACTIVE_COL.ASSIGNED_TO - 1];
    const dueDate = new Date(rowValues[ACTIVE_COL.DUE_DATE - 1]);
    const actor = Session.getActiveUser().getEmail() || assignedTo;
    const wasOverdue = currentStatus === 'Overdue' || Boolean(rowValues[ACTIVE_COL.MANAGER_ALERT_SENT_AT - 1]);

    // Update Active_Tasks row
    sheet.getRange(row, ACTIVE_COL.STATUS).setValue('Completed');
    sheet.getRange(row, ACTIVE_COL.COMPLETED_BY).setValue(actor);
    sheet.getRange(row, ACTIVE_COL.COMPLETED_AT).setValue(now);

    // Append to Completion_Log (idempotent check on Cycle_ID)
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName(SHEETS.LOG);
    if (!cycleExistsInSheet(logSheet, cycleId)) {
      logSheet.appendRow([
        cycleId,
        taskId,
        taskName,
        assignedTo,
        dueDate,
        actor,
        now,
        proof,
        wasOverdue,
      ]);
    }

    // Advance Next_Due_Date in Task_Master automatically
    advanceMasterDueDate(ss.getSheetByName(SHEETS.MASTER), taskId, dueDate);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Hourly job: sends same-day manager alerts and leadership escalations.
 * Idempotent: checks timestamp columns before sending any email.
 */
function checkAlertsAndEscalations() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) {
    Logger.log('checkAlertsAndEscalations: Could not acquire lock.');
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const masterSheet = ss.getSheetByName(SHEETS.MASTER);
    const activeSheet = ss.getSheetByName(SHEETS.ACTIVE);

    const activeLastRow = activeSheet.getLastRow();
    if (activeLastRow < 2) return;

    const masterMap = buildMasterMap(masterSheet);
    const activeRows = activeSheet.getRange(2, 1, activeLastRow - 1, ACTIVE_COL.LEADERSHIP_ESCALATED_AT).getValues();
    const now = new Date();
    const sheetUrl = ss.getUrl();

    activeRows.forEach((row, idx) => {
      const sheetRow = idx + 2;
      const status = String(row[ACTIVE_COL.STATUS - 1] || '').trim();
      if (status === 'Completed') return;

      const taskId = String(row[ACTIVE_COL.TASK_ID - 1]).trim();
      const config = masterMap.get(taskId);
      if (!config) return;

      const taskName = row[ACTIVE_COL.TASK_NAME - 1];
      const assignedTo = row[ACTIVE_COL.ASSIGNED_TO - 1];
      const dueDate = new Date(row[ACTIVE_COL.DUE_DATE - 1]);
      const cutoffTime = new Date(dueDate);
      cutoffTime.setHours(config.cutoffHour, 0, 0, 0);

      const managerAlertSentAt = row[ACTIVE_COL.MANAGER_ALERT_SENT_AT - 1];
      const managerAck = row[ACTIVE_COL.MANAGER_ACK - 1] === true;
      const leadershipEscalatedAt = row[ACTIVE_COL.LEADERSHIP_ESCALATED_AT - 1];

      // 1. Same-day Manager Alert
      if (!managerAlertSentAt && now.getTime() >= cutoffTime.getTime()) {
        if (config.managerEmail && MailApp.getRemainingDailyQuota() > 0) {
          const subject = `[Pending Task Alert] ${taskName} — ${assignedTo}`;
          const body =
            `Hello Manager,\n\n` +
            `The following recurring task is still pending past today's ${config.cutoffHour}:00 cutoff:\n\n` +
            `• Task: ${taskName} (${taskId})\n` +
            `• Assigned To: ${assignedTo}\n` +
            `• Due Date: ${Utilities.formatDate(dueDate, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd')}\n` +
            `• Required Proof: ${row[ACTIVE_COL.REQUIRED_PROOF - 1]}\n\n` +
            `Please review and check "Manager_Ack" in the sheet:\n${sheetUrl}\n`;

          MailApp.sendEmail(config.managerEmail, subject, body);
          activeSheet.getRange(sheetRow, ACTIVE_COL.STATUS).setValue('Overdue');
          activeSheet.getRange(sheetRow, ACTIVE_COL.MANAGER_ALERT_SENT_AT).setValue(now);
        }
        return;
      }

      // 2. Leadership Escalation
      if (managerAlertSentAt && !leadershipEscalatedAt) {
        const alertTime = new Date(managerAlertSentAt);
        const escalationDeadline = new Date(alertTime.getTime() + config.escalationHours * 60 * 60 * 1000);

        if (now.getTime() >= escalationDeadline.getTime()) {
          if (config.leadershipEmail && MailApp.getRemainingDailyQuota() > 0) {
            const ackText = managerAck ? 'Yes (acknowledged, still unresolved)' : 'No (unacknowledged by manager)';
            const subject = `[ESCALATION] Unresolved Recurring Task: ${taskName} — ${assignedTo}`;
            const body =
              `Hello Leadership,\n\n` +
              `The following task has remained unresolved beyond the ${config.escalationHours}-hour SLA:\n\n` +
              `• Task: ${taskName} (${taskId})\n` +
              `• Assigned To: ${assignedTo}\n` +
              `• Due Date: ${Utilities.formatDate(dueDate, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd')}\n` +
              `• Manager Alerted At: ${Utilities.formatDate(alertTime, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HH:mm')}\n` +
              `• Manager Acknowledged: ${ackText}\n\n` +
              `Sheet Link:\n${sheetUrl}\n`;

            MailApp.sendEmail({
              to: config.leadershipEmail,
              cc: config.managerEmail || '',
              subject: subject,
              body: body,
            });
            activeSheet.getRange(sheetRow, ACTIVE_COL.LEADERSHIP_ESCALATED_AT).setValue(now);
          }
        }
      }
    });
  } finally {
    lock.releaseLock();
  }
}

/* ==================== HELPERS ==================== */

function advanceMasterDueDate(masterSheet, taskId, completedDueDate) {
  const lastRow = masterSheet.getLastRow();
  if (lastRow < 2) return;

  const data = masterSheet.getRange(2, 1, lastRow - 1, MASTER_COL.ACTIVE).getValues();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][MASTER_COL.TASK_ID - 1]).trim() === String(taskId).trim()) {
      const freqDays = Number(data[i][MASTER_COL.FREQUENCY_DAYS - 1]) || 1;
      const workingDaysOnly =
        data[i][MASTER_COL.WORKING_DAYS_ONLY - 1] === true ||
        String(data[i][MASTER_COL.WORKING_DAYS_ONLY - 1]).toUpperCase() === 'TRUE';

      const nextDate = getNextDueDate(completedDueDate, freqDays, workingDaysOnly);
      masterSheet.getRange(i + 2, MASTER_COL.NEXT_DUE_DATE).setValue(nextDate);
      break;
    }
  }
}

function getNextDueDate(fromDate, frequencyDays, workingDaysOnly) {
  const next = stripTime(new Date(fromDate));
  next.setDate(next.getDate() + frequencyDays);

  if (workingDaysOnly) {
    while (isWeekend(next)) {
      next.setDate(next.getDate() + 1);
    }
  }
  return next;
}

function buildMasterMap(masterSheet) {
  const map = new Map();
  const lastRow = masterSheet.getLastRow();
  if (lastRow < 2) return map;

  const rows = masterSheet.getRange(2, 1, lastRow - 1, MASTER_COL.ACTIVE).getValues();
  rows.forEach((row) => {
    const taskId = String(row[MASTER_COL.TASK_ID - 1]).trim();
    if (!taskId) return;
    map.set(taskId, {
      cutoffHour: Number(row[MASTER_COL.CUTOFF_HOUR - 1]) || 18,
      escalationHours: Number(row[MASTER_COL.ESCALATION_HOURS - 1]) || 18,
      managerEmail: String(row[MASTER_COL.MANAGER_EMAIL - 1] || '').trim(),
      leadershipEmail: String(row[MASTER_COL.LEADERSHIP_EMAIL - 1] || '').trim(),
    });
  });
  return map;
}

function getExistingCycleIds(activeSheet, logSheet) {
  const ids = new Set();
  [activeSheet, logSheet].forEach((sheet) => {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;
    const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    values.forEach((r) => {
      const id = String(r[0] || '').trim();
      if (id) ids.add(id);
    });
  });
  return ids;
}

function cycleExistsInSheet(sheet, cycleId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const values = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  return values.some((r) => String(r[0] || '').trim() === String(cycleId).trim());
}

function stripTime(date) {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function isWeekend(date) {
  const day = date.getDay();
  return day === 0 || day === 6;
}
