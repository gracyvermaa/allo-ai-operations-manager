/**
 * Allo Innoware — AI Operations / Founder's Office
 * Recurring Task Tracking, Pending Reports & Escalation Automation
 *
 * Google Sheets is the operating interface. This Apps Script file:
 *  1. Creates all sheets, headers, dummy tasks and formatting (setupPrototype).
 *  2. Lets employees complete work from ONE place: Employee_Report.
 *  3. Closes the current cycle and opens the next cycle automatically.
 *  4. Sends one manager alert per task cycle when it is due/overdue.
 *  5. Tracks manager acknowledgement on Manager_Dashboard.
 *  6. Escalates once to leadership after the configured SLA.
 *  7. Is safe to run repeatedly: Cycle ID is the idempotency key everywhere.
 *
 * HOW TO USE
 *  Extensions > Apps Script > paste this file > Save.
 *  Run setupPrototype once and approve the permissions Google asks for.
 *  Fill MANAGER_EMAIL and LEADERSHIP_EMAIL on the Config sheet.
 *  Then use the "AI Operations" menu in the spreadsheet.
 */

// ---------------------------------------------------------------------------
// Sheet names and exact column structures
// ---------------------------------------------------------------------------

var SHEETS = {
  CONFIG: 'Config',
  TASK_MASTER: 'Task_Master',
  EMPLOYEE_REPORT: 'Employee_Report',
  COMPLETION_LOG: 'Completion_Log',
  MANAGER_DASHBOARD: 'Manager_Dashboard',
  ESCALATION_LOG: 'Escalation_Log',
  TEST_LOG: 'Test_Log',
  INSTRUCTIONS: 'Instructions'
};

var HEADERS = {
  Config: ['Setting', 'Value', 'Notes'],
  Task_Master: [
    'Task ID', 'Task Name', 'Assigned Employee', 'Employee Email',
    'Frequency (Days)', 'Task Type', 'Required Completion Proof',
    'Current Cycle Start', 'Due Date', 'Status', 'Active',
    'Cycle ID', 'Last Completed At'
  ],
  Employee_Report: [
    'Employee', 'Task ID', 'Task Name', 'Cycle ID', 'Due Date',
    'Task Status', 'Required Completion Proof',
    'Ticket ID / Completion Update', 'Mark Complete',
    'Completion Action / Result', 'Employee Email'
  ],
  Completion_Log: [
    'Task ID', 'Cycle ID', 'Employee', 'Completion Date and Time',
    'Ticket ID or Proof', 'Completion Status', 'Completed By', 'Task Name'
  ],
  Escalation_Log: [
    'Task ID', 'Cycle ID', 'Employee', 'Due Date', 'First Alert Date',
    'Manager Acknowledgement', 'Manager Acknowledged At', 'Escalation Date',
    'Leadership Notification Status', 'Resolution Status',
    'Last Manager Alert Date', 'Task Name'
  ],
  Test_Log: [
    'Test #', 'Test Case', 'Expected Result', 'Actual / Evidence',
    'Result', 'Checked At', 'How to Demonstrate'
  ]
};

var COLOURS = {
  headerBg: '#1f4e79',
  headerText: '#ffffff',
  inputBg: '#fff2cc',   // pale yellow = "type / tick here"
  titleBg: '#d9e2f3'
};

// ---------------------------------------------------------------------------
// Menu
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('AI Operations')
    .addItem('1. Setup / repair prototype', 'setupPrototype')
    .addItem('2. Install automatic triggers', 'installTriggers')
    .addSeparator()
    .addItem('Refresh employee report + dashboard', 'refreshAll')
    .addItem('Process completions now', 'processCompletions')
    .addItem('Process manager acknowledgements now', 'processAcknowledgements')
    .addItem('Run daily check now (alerts + escalation)', 'runDailyCheck')
    .addSeparator()
    .addItem('Run self-tests (8 assignment tests)', 'runSelfTests')
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Demo helpers')
      .addItem('Reset demo data', 'resetDemoData')
      .addItem('Make Portal Task A overdue', 'demoMakePortalTaskAOverdue')
      .addItem('Make Portal Task A escalation-ready', 'demoMakePortalTaskAEscalationReady'))
    .addToUi();
}

// ---------------------------------------------------------------------------
// 1. Setup — safe to run again; it repairs structure without wiping real data
// ---------------------------------------------------------------------------

function setupPrototype() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  ensureSheet_(ss, SHEETS.CONFIG, HEADERS.Config, [28, 38, 70]);
  ensureSheet_(ss, SHEETS.TASK_MASTER, HEADERS.Task_Master,
    [12, 30, 18, 30, 16, 16, 26, 18, 14, 14, 10, 24, 20]);
  ensureSheet_(ss, SHEETS.EMPLOYEE_REPORT, HEADERS.Employee_Report,
    [18, 12, 30, 24, 14, 14, 26, 32, 15, 38, 30]);
  ensureSheet_(ss, SHEETS.COMPLETION_LOG, HEADERS.Completion_Log,
    [12, 24, 18, 22, 42, 18, 30, 30]);
  ensureSheet_(ss, SHEETS.MANAGER_DASHBOARD, null,
    [28, 20, 16, 26, 24, 20, 30, 26]);
  ensureSheet_(ss, SHEETS.ESCALATION_LOG, HEADERS.Escalation_Log,
    [12, 24, 18, 14, 16, 24, 22, 16, 30, 18, 22, 30]);
  ensureSheet_(ss, SHEETS.TEST_LOG, HEADERS.Test_Log,
    [9, 30, 42, 52, 14, 20, 52]);
  ensureSheet_(ss, SHEETS.INSTRUCTIONS, null, [110]);

  setupConfigDefaults_();
  setupDummyTasksIfEmpty_();
  applyTaskMasterFormulasAndValidation_();
  writeInstructions_();
  removeEmptyDefaultSheet_(ss);
  refreshAll();

  toast_('Prototype ready. Fill MANAGER_EMAIL and LEADERSHIP_EMAIL on Config, ' +
    'then run "Install automatic triggers" from the AI Operations menu.');
}

function setupConfigDefaults_() {
  var sheet = getSheet_(SHEETS.CONFIG);
  var existing = {};
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][0]) existing[String(values[i][0]).trim()] = true;
  }

  var defaults = [
    ['COMPANY_NAME', 'Allo Innoware', 'Used in email subjects.'],
    ['MANAGER_EMAIL', '', 'REQUIRED. For the demo, put your own email here.'],
    ['LEADERSHIP_EMAIL', '', 'REQUIRED. For the demo, your own email is fine (subject line differs).'],
    ['ESCALATION_SLA_DAYS', 2, 'Escalate to leadership this many days after the Due Date if still unresolved.'],
    ['ALERT_HOUR', 18, 'Hour (0-23, spreadsheet timezone) for the daily alert/escalation check. 18 = 6 PM.'],
    ['SEND_EMAILS', true, 'Set to FALSE to test the logic without sending email.']
  ];

  defaults.forEach(function (row) {
    if (!existing[row[0]]) sheet.appendRow(row);
  });

  // Yellow input cells for the values a human must fill in.
  var data = sheet.getDataRange().getValues();
  for (var r = 1; r < data.length; r++) {
    sheet.getRange(r + 1, 2).setBackground(COLOURS.inputBg);
  }
}

function setupDummyTasksIfEmpty_() {
  var sheet = getSheet_(SHEETS.TASK_MASTER);
  if (sheet.getLastRow() > 1) return; // Never overwrite existing tasks.
  writeDummyTasks_();
}

function writeDummyTasks_() {
  var sheet = getSheet_(SHEETS.TASK_MASTER);
  var today = startOfDay_(new Date());

  // Staggered starts so the demo opens with one task due today and the
  // portal tasks due in 1, 5 and 10 days.
  var rows = [
    ['TASK-001', 'Daily Operations Update', 'Employee A', 'employee.a@example.com',
      1, 'Daily Update', 'Checkbox confirmation', today, '', '', true, '', ''],
    ['TASK-002', 'Portal Task A', 'Employee B', 'employee.b@example.com',
      7, 'Portal', 'Ticket ID', addDays_(today, -5), '', '', true, '', ''],
    ['TASK-003', 'Portal Task B', 'Employee C', 'employee.c@example.com',
      15, 'Portal', 'Ticket ID', addDays_(today, -9), '', '', true, '', ''],
    ['TASK-004', 'Portal Task C', 'Employee D', 'employee.d@example.com',
      30, 'Portal', 'Ticket ID', addDays_(today, -19), '', '', true, '', '']
  ];

  sheet.getRange(2, 1, rows.length, HEADERS.Task_Master.length).setValues(rows);
}

/**
 * Due Date, Status and Cycle ID are formulas, so they are always consistent
 * even if someone edits Current Cycle Start by hand.
 *   Due Date = Current Cycle Start + Frequency - 1   (inclusive cycle)
 *   Cycle ID = Task ID + cycle start date            (unique per cycle)
 */
function applyTaskMasterFormulasAndValidation_() {
  var sheet = getSheet_(SHEETS.TASK_MASTER);
  var lastRow = Math.max(sheet.getLastRow(), 2);

  for (var r = 2; r <= lastRow; r++) {
    if (!sheet.getRange(r, 1).getValue()) continue;
    sheet.getRange(r, 9).setFormula(
      '=IF(OR(H' + r + '="",E' + r + '=""),"",H' + r + '+E' + r + '-1)');
    sheet.getRange(r, 10).setFormula(
      '=IF(K' + r + '=FALSE,"Inactive",' +
      'IF(H' + r + '>TODAY(),"Upcoming",' +
      'IF(I' + r + '<TODAY(),"Overdue",' +
      'IF(I' + r + '=TODAY(),"Due Today","Pending"))))');
    sheet.getRange(r, 12).setFormula(
      '=IF(OR(A' + r + '="",H' + r + '=""),"",A' + r + '&"-"&TEXT(H' + r + ',"yyyymmdd"))');
  }

  var body = sheet.getRange(2, 1, lastRow - 1, HEADERS.Task_Master.length);
  sheet.getRange(2, 8, lastRow - 1, 2).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(2, 13, lastRow - 1, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(2, 11, lastRow - 1, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  sheet.getRange(2, 6, lastRow - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Daily Update', 'Portal'], true).build());
  sheet.getRange(2, 7, lastRow - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Checkbox confirmation', 'Ticket ID'], true).build());
  body.setVerticalAlignment('middle');
}

function writeInstructions_() {
  var sheet = getSheet_(SHEETS.INSTRUCTIONS);
  sheet.clear();
  var lines = [
    ['Allo Innoware — AI Operations Manager (Google Sheets prototype)'],
    [''],
    ['EMPLOYEES — only use Employee_Report.'],
    ['  Portal task: type the Ticket ID in the yellow column, then tick "Mark Complete".'],
    ['  Daily task: no Ticket ID needed. Optionally type a short update, then tick "Mark Complete".'],
    ['  The system records who completed it and when, closes the cycle and opens the next one.'],
    [''],
    ['MANAGER — use Manager_Dashboard. Tick "Manager Acknowledgement" for an alert to acknowledge it.'],
    ['  Acknowledging does not cancel escalation; only completing the task resolves it.'],
    [''],
    ['AUTOMATION — run "Install automatic triggers" once from the AI Operations menu.'],
    ['  9 AM: refresh the employee report and dashboard.'],
    ['  Config ALERT_HOUR (default 6 PM): manager alert for due/overdue tasks,'],
    ['  plus leadership escalation for tasks unresolved past the SLA.'],
    [''],
    ['CONFIG — set MANAGER_EMAIL, LEADERSHIP_EMAIL and ESCALATION_SLA_DAYS on the Config sheet.'],
    [''],
    ['DEMO — AI Operations menu > Demo helpers, then "Run daily check now".'],
    ['  "Run self-tests" writes evidence for all 8 assignment tests to Test_Log.']
  ];
  sheet.getRange(1, 1, lines.length, 1).setValues(lines);
  sheet.getRange(1, 1).setFontWeight('bold').setFontSize(13)
    .setBackground(COLOURS.titleBg);
  sheet.setColumnWidth(1, 115);
}

function removeEmptyDefaultSheet_(ss) {
  var sheet = ss.getSheetByName('Sheet1');
  if (sheet && ss.getSheets().length > 1 &&
      sheet.getLastRow() <= 1 && sheet.getLastColumn() <= 1 &&
      !sheet.getRange(1, 1).getValue()) {
    ss.deleteSheet(sheet);
  }
}

// ---------------------------------------------------------------------------
// 2. Triggers — install once; re-running replaces, never duplicates
// ---------------------------------------------------------------------------

function installTriggers() {
  var config = getConfig_();
  var ours = ['handleEdit', 'refreshAll', 'runDailyCheck'];

  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (ours.indexOf(trigger.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Installable edit trigger (a simple onEdit cannot send email / use locks).
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();

  // Morning refresh so employees see today's pending list.
  ScriptApp.newTrigger('refreshAll').timeBased()
    .everyDays(1).atHour(9).nearMinute(0).create();

  // Same-day manager alert + escalation check (default 6 PM).
  ScriptApp.newTrigger('runDailyCheck').timeBased()
    .everyDays(1).atHour(config.alertHour).nearMinute(0).create();

  toast_('Triggers installed: edit handling, 9 AM refresh, and a daily ' +
    'alert/escalation check at hour ' + config.alertHour + '.');
}

/** Installable edit handler: completion ticks and manager acknowledgements. */
function handleEdit(e) {
  if (!e || !e.range) return;
  var sheetName = e.range.getSheet().getName();

  if (sheetName === SHEETS.EMPLOYEE_REPORT && e.range.getColumn() === 9 &&
      e.value === 'TRUE') {
    processCompletions();
  } else if (sheetName === SHEETS.MANAGER_DASHBOARD && e.value === 'TRUE') {
    processAcknowledgements();
  }
}

// ---------------------------------------------------------------------------
// 3. Refresh — employee report and manager dashboard are generated views.
//    Task_Master is the single source of truth, so nothing is duplicated.
// ---------------------------------------------------------------------------

function refreshAll() {
  applyTaskMasterFormulasAndValidation_();
  SpreadsheetApp.flush();
  refreshEmployeeReport_();
  refreshManagerDashboard_();
}

function refreshEmployeeReport_() {
  var sheet = getSheet_(SHEETS.EMPLOYEE_REPORT);

  // Preserve anything an employee has typed but not yet submitted,
  // keyed by Cycle ID, so a refresh never eats their input.
  var preserved = {};
  var old = sheet.getDataRange().getValues();
  for (var i = 1; i < old.length; i++) {
    if (old[i][3]) {
      preserved[old[i][3]] = {
        proof: old[i][7], checked: old[i][8] === true, result: old[i][9]
      };
    }
  }

  var tasks = readTasks_().filter(function (t) { return t.active; });
  tasks.sort(function (a, b) {
    if (a.employee !== b.employee) return a.employee < b.employee ? -1 : 1;
    return a.dueDate - b.dueDate;
  });

  clearDataRows_(sheet, HEADERS.Employee_Report.length);

  var rows = tasks.map(function (t) {
    var keep = preserved[t.cycleId] || {};
    var result = keep.result || '';
    if (!result && t.status === 'Upcoming') {
      result = 'Next cycle opens ' + formatDate_(t.cycleStart) + '.';
    }
    return [
      t.employee, t.taskId, t.taskName, t.cycleId, t.dueDate, t.status,
      t.requiredProof, keep.proof || '', keep.checked === true, result,
      t.employeeEmail
    ];
  });

  if (rows.length) {
    sheet.getRange(2, 1, rows.length, HEADERS.Employee_Report.length)
      .setValues(rows);
    sheet.getRange(2, 5, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    // Yellow = the only two columns an employee touches.
    sheet.getRange(2, 8, rows.length, 2).setBackground(COLOURS.inputBg);
    sheet.getRange(2, 9, rows.length, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireCheckbox().build());
    applyStatusColours_(sheet, 6, rows.length);
  }
}

function refreshManagerDashboard_() {
  var sheet = getSheet_(SHEETS.MANAGER_DASHBOARD);

  // Preserve acknowledgement ticks that have not been processed yet
  // (for example if the edit trigger is not installed), keyed by Cycle ID.
  var preservedAcks = {};
  var oldValues = sheet.getDataRange().getValues();
  for (var i = 0; i < oldValues.length; i++) {
    if (oldValues[i][0] === 'Task ID' &&
        oldValues[i][4] === 'Manager Acknowledgement') {
      for (var r = i + 1; r < oldValues.length; r++) {
        if (oldValues[r][7] && oldValues[r][4] === true) {
          preservedAcks[oldValues[r][7]] = true;
        }
      }
      break;
    }
  }

  sheet.clear();
  sheet.setFrozenRows(2);

  var tasks = readTasks_().filter(function (t) { return t.active; });
  var employees = unique_(tasks.map(function (t) { return t.employee; })).sort();
  var escalations = readEscalations_()
    .filter(function (r) { return r.resolutionStatus !== 'Resolved'; })
    .sort(function (a, b) { return a.dueDate - b.dueDate; });

  // Title + KPI block. Values are formulas over Task_Master / Escalation_Log,
  // so the dashboard is correct even between script runs.
  var kpis = [
    ['Metric', 'Value', 'Notes'],
    ['Total Active Tasks', '=COUNTIF(Task_Master!K:K,TRUE)',
      'Active recurring tasks in Task_Master.'],
    ['Pending Tasks',
      '=COUNTIFS(Task_Master!K:K,TRUE,Task_Master!J:J,"Pending")' +
      '+COUNTIFS(Task_Master!K:K,TRUE,Task_Master!J:J,"Due Today")' +
      '+COUNTIFS(Task_Master!K:K,TRUE,Task_Master!J:J,"Upcoming")',
      'Open cycles that are not overdue (includes due today and upcoming).'],
    ['Overdue Tasks',
      '=COUNTIFS(Task_Master!K:K,TRUE,Task_Master!J:J,"Overdue")',
      'Open cycles past their due date.'],
    ['Due Today',
      '=COUNTIFS(Task_Master!K:K,TRUE,Task_Master!J:J,"Due Today")',
      'Must be completed today.'],
    ['Manager Alert Status', '=COUNT(Escalation_Log!E2:E)&" alert(s) sent"',
      'One alert per task cycle; see Escalation_Log.'],
    ['Escalation Status', '=COUNT(Escalation_Log!H2:H)&" escalation(s) sent"',
      'One leadership escalation per task cycle after the SLA.']
  ];
  sheet.getRange(1, 1).setValue(
    'Manager Dashboard — ' + getConfig_().companyName)
    .setFontWeight('bold').setFontSize(13).setBackground(COLOURS.titleBg);
  sheet.getRange(2, 1, kpis.length, 3).setValues(kpis);
  styleHeaderRow_(sheet, 2, 3);
  sheet.getRange(3, 1, kpis.length - 1, 1).setFontWeight('bold');

  // Employee-wise pending summary (formulas, one row per employee).
  var summaryTitleRow = 2 + kpis.length + 1; // row 10
  sheet.getRange(summaryTitleRow, 1)
    .setValue('Employee-wise Pending Summary')
    .setFontWeight('bold').setBackground(COLOURS.titleBg);
  var summaryHeaderRow = summaryTitleRow + 1;
  sheet.getRange(summaryHeaderRow, 1, 1, 4)
    .setValues([['Employee', 'Pending', 'Overdue', 'Total Open']]);
  styleHeaderRow_(sheet, summaryHeaderRow, 4);

  employees.forEach(function (employee, idx) {
    var r = summaryHeaderRow + 1 + idx;
    var name = '"' + employee.replace(/"/g, '""') + '"';
    sheet.getRange(r, 1).setValue(employee);
    sheet.getRange(r, 2).setFormula(
      '=COUNTIFS(Task_Master!C:C,' + name + ',Task_Master!K:K,TRUE,Task_Master!J:J,"Pending")' +
      '+COUNTIFS(Task_Master!C:C,' + name + ',Task_Master!K:K,TRUE,Task_Master!J:J,"Due Today")' +
      '+COUNTIFS(Task_Master!C:C,' + name + ',Task_Master!K:K,TRUE,Task_Master!J:J,"Upcoming")');
    sheet.getRange(r, 3).setFormula(
      '=COUNTIFS(Task_Master!C:C,' + name + ',Task_Master!K:K,TRUE,Task_Master!J:J,"Overdue")');
    sheet.getRange(r, 4).setFormula(
      '=COUNTIFS(Task_Master!C:C,' + name + ',Task_Master!K:K,TRUE)');
  });

  // Manager alerts + acknowledgement. The manager only ticks column E.
  var alertTitleRow = summaryHeaderRow + 1 + Math.max(employees.length, 1) + 1;
  sheet.getRange(alertTitleRow, 1)
    .setValue('Manager Alerts, Acknowledgement & Escalation ' +
      '(tick column E to acknowledge)')
    .setFontWeight('bold').setBackground(COLOURS.titleBg);
  var alertHeaderRow = alertTitleRow + 1;
  sheet.getRange(alertHeaderRow, 1, 1, 8).setValues([[
    'Task ID', 'Employee', 'Due Date', 'Manager Alert Status',
    'Manager Acknowledgement', 'Acknowledged At', 'Escalation Status',
    'Cycle ID'
  ]]);
  styleHeaderRow_(sheet, alertHeaderRow, 8);

  if (!escalations.length) {
    sheet.getRange(alertHeaderRow + 1, 1)
      .setValue('No open alerts. Due/overdue tasks will appear here after the daily check.');
  }

  escalations.forEach(function (esc, idx) {
    var r = alertHeaderRow + 1 + idx;
    sheet.getRange(r, 1, 1, 8).setValues([[
      esc.taskId, esc.employee, esc.dueDate,
      esc.firstAlertDate
        ? 'Sent ' + formatDate_(esc.firstAlertDate)
        : 'Pending (check MANAGER_EMAIL on Config)',
      esc.managerAcknowledgement === 'Yes' || preservedAcks[esc.cycleId] === true,
      esc.managerAcknowledgedAt || '',
      esc.leadershipStatus === 'Sent'
        ? 'Escalated ' + formatDate_(esc.escalationDate)
        : 'Not escalated',
      esc.cycleId
    ]]);
    sheet.getRange(r, 3).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(r, 6).setNumberFormat('yyyy-mm-dd hh:mm');
    sheet.getRange(r, 5).setBackground(COLOURS.inputBg)
      .setDataValidation(
        SpreadsheetApp.newDataValidation().requireCheckbox().build());
  });
}

// ---------------------------------------------------------------------------
// 4. Completion — the single operating point is Employee_Report
// ---------------------------------------------------------------------------

/**
 * Scans Employee_Report for ticked rows and completes those cycles.
 * Runs from the edit trigger, the menu, or by hand — all paths are
 * idempotent because Completion_Log is checked by Cycle ID first.
 */
function processCompletions() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    toast_('Another automation run is in progress. Try again in a moment.');
    return 0;
  }
  try {
    var sheet = getSheet_(SHEETS.EMPLOYEE_REPORT);
    var values = sheet.getDataRange().getValues();
    var completed = 0;
    var messages = [];

    for (var i = 1; i < values.length; i++) {
      if (values[i][8] !== true) continue; // "Mark Complete" not ticked.
      var outcome = completeOneCycle_({
        taskId: values[i][1],
        cycleId: values[i][3],
        proofInput: String(values[i][7] || '').trim()
      });
      if (outcome.ok) completed++;
      messages.push(outcome.message);
      if (!outcome.ok) {
        // Untick and explain, so the employee fixes it and ticks again.
        sheet.getRange(i + 1, 9).setValue(false);
        sheet.getRange(i + 1, 10).setValue(outcome.message);
      }
    }

    refreshAll();
    if (messages.length) toast_(messages.join(' '));
    return completed;
  } finally {
    lock.releaseLock();
  }
}

function completeOneCycle_(request) {
  var tasks = readTasks_();
  var task = null;
  for (var i = 0; i < tasks.length; i++) {
    if (tasks[i].taskId === request.taskId) task = tasks[i];
  }
  if (!task) return { ok: false, message: 'Task ' + request.taskId + ' not found in Task_Master.' };
  if (!task.active) return { ok: false, message: task.taskName + ' is inactive.' };

  var today = startOfDay_(new Date());
  if (task.cycleId !== request.cycleId) {
    return { ok: false, message: task.taskName + ' has already moved to a new cycle; report refreshed.' };
  }
  if (task.cycleStart > today) {
    return { ok: false, message: task.taskName + ' opens on ' +
      formatDate_(task.cycleStart) + ' and cannot be completed yet.' };
  }

  var check = validateProof_(task, request.proofInput);
  if (!check.ok) return { ok: false, message: check.message };

  var now = new Date();
  var completedBy = currentUserEmail_() || task.employeeEmail || task.employee;
  var proof = check.proof;
  if (task.requiredProof !== 'Ticket ID') {
    // Daily task: checkbox + timestamp + who ticked it is the proof.
    proof = 'Daily update confirmed (checkbox) by ' + completedBy +
      (request.proofInput ? ' — ' + request.proofInput : '');
  }

  // Duplicate guard: one Completion_Log row per Cycle ID, ever.
  var existing = findCompletion_(task.cycleId);
  if (!existing) {
    getSheet_(SHEETS.COMPLETION_LOG).appendRow([
      task.taskId, task.cycleId, task.employee, now, proof,
      'Completed', completedBy, task.taskName
    ]);
  } else {
    now = existing.completedAt; // Recover cleanly if a previous run stopped midway.
  }

  advanceToNextCycle_(task, now);
  resolveEscalation_(task.cycleId);
  return {
    ok: true,
    message: task.taskName + ' completed. Next cycle due ' +
      formatDate_(addDays_(startOfDay_(now), task.frequencyDays)) + '.'
  };
}

/** Portal tasks need a Ticket ID; daily tasks need only the checkbox. */
function validateProof_(task, proofInput) {
  if (task.requiredProof === 'Ticket ID' && !proofInput) {
    return {
      ok: false,
      message: 'Enter the Ticket ID for ' + task.taskName + ', then tick Mark Complete again.'
    };
  }
  return { ok: true, proof: proofInput };
}

/**
 * Close the current cycle and open the next one.
 * Next cycle starts the day after completion, so:
 *   daily task completed today  -> next due tomorrow
 *   7-day task completed today  -> next due in 7 days
 * Due Date / Status / Cycle ID update themselves via their formulas.
 */
function advanceToNextCycle_(task, completedAt) {
  var sheet = getSheet_(SHEETS.TASK_MASTER);
  sheet.getRange(task.row, 8).setValue(addDays_(startOfDay_(completedAt), 1));
  sheet.getRange(task.row, 13).setValue(completedAt);
  SpreadsheetApp.flush();
}

function findCompletion_(cycleId) {
  var values = getSheet_(SHEETS.COMPLETION_LOG).getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][1] === cycleId) {
      return { completedAt: values[i][3], proof: values[i][4] };
    }
  }
  return null;
}

function resolveEscalation_(cycleId) {
  var sheet = getSheet_(SHEETS.ESCALATION_LOG);
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][1] === cycleId && values[i][9] !== 'Resolved') {
      sheet.getRange(i + 1, 10).setValue('Resolved');
      if (values[i][8] !== 'Sent') {
        sheet.getRange(i + 1, 9).setValue('Not Required - Resolved');
      }
    }
  }
}

// ---------------------------------------------------------------------------
// 5. Manager acknowledgement — ticked on Manager_Dashboard, stored in the log
// ---------------------------------------------------------------------------

function processAcknowledgements() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return 0;
  try {
    var dashboard = getSheet_(SHEETS.MANAGER_DASHBOARD);
    var values = dashboard.getDataRange().getValues();
    var headerRow = -1;
    for (var i = 0; i < values.length; i++) {
      if (values[i][0] === 'Task ID' && values[i][4] === 'Manager Acknowledgement') {
        headerRow = i;
        break;
      }
    }
    if (headerRow === -1) return 0;

    var log = getSheet_(SHEETS.ESCALATION_LOG);
    var logValues = log.getDataRange().getValues();
    var updated = 0;

    for (var r = headerRow + 1; r < values.length; r++) {
      if (values[r][4] !== true || !values[r][7]) continue;
      for (var j = 1; j < logValues.length; j++) {
        if (logValues[j][1] === values[r][7] && logValues[j][5] !== 'Yes') {
          log.getRange(j + 1, 6).setValue('Yes');
          log.getRange(j + 1, 7).setValue(new Date());
          updated++;
        }
      }
    }

    refreshManagerDashboard_();
    if (updated) {
      toast_(updated + ' alert(s) acknowledged. Escalation still applies ' +
        'if the task is not completed within the SLA.');
    }
    return updated;
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// 6. Daily check — same-day manager alert, then leadership escalation by SLA
//
// Policy (deliberately simple and spam-free):
//  - A task that is due today or overdue gets ONE manager alert per cycle,
//    sent by the daily check on the due date itself (default 6 PM).
//  - If it is still unresolved ESCALATION_SLA_DAYS after its due date,
//    leadership gets ONE escalation email per cycle.
//  - Manager acknowledgement is recorded but does not stop escalation;
//    only completing the task resolves it.
//  - Re-running this function never re-sends an alert or escalation,
//    because First Alert Date / Leadership Status are checked first.
// ---------------------------------------------------------------------------

function runDailyCheck() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    toast_('Another automation run is in progress. Try again in a moment.');
    return;
  }
  try {
    var config = getConfig_();
    var today = startOfDay_(new Date());
    refreshAll();

    var tasks = readTasks_().filter(function (t) {
      return t.active && t.dueDate && t.dueDate <= today;
    });

    // Make sure every due/overdue cycle has exactly one Escalation_Log row.
    tasks.forEach(function (task) { ensureEscalationRow_(task); });
    var escalations = escalationMapByCycle_();

    // --- Manager alert: cycles never alerted before -----------------------
    var managerCandidates = tasks.filter(function (t) {
      var esc = escalations[t.cycleId];
      return esc && !esc.firstAlertDate && esc.resolutionStatus !== 'Resolved';
    });
    var managerSent = 0;
    if (managerCandidates.length) {
      if (sendAlertEmail_(config, config.managerEmail, 'Manager Alert',
          managerCandidates, today)) {
        managerCandidates.forEach(function (t) {
          updateEscalation_(t.cycleId, { firstAlertDate: today, lastAlertDate: today });
        });
        managerSent = managerCandidates.length;
      }
    }

    // --- Leadership escalation: unresolved past the SLA -------------------
    escalations = escalationMapByCycle_();
    var escalationCandidates = tasks.filter(function (t) {
      var esc = escalations[t.cycleId];
      return esc && esc.resolutionStatus !== 'Resolved' &&
        esc.leadershipStatus !== 'Sent' &&
        isEscalationDue_(t.dueDate, config.slaDays, today);
    });
    var escalationsSent = 0;
    if (escalationCandidates.length) {
      if (sendAlertEmail_(config, config.leadershipEmail, 'Leadership Escalation',
          escalationCandidates, today)) {
        escalationCandidates.forEach(function (t) {
          updateEscalation_(t.cycleId, {
            escalationDate: today, leadershipStatus: 'Sent'
          });
        });
        escalationsSent = escalationCandidates.length;
      }
    }

    refreshAll();
    toast_('Daily check done. Manager alerts sent: ' + managerSent +
      '. Leadership escalations sent: ' + escalationsSent + '.' +
      emailConfigHint_(config));
  } finally {
    lock.releaseLock();
  }
}

/** Escalate on/after Due Date + SLA days. Pure function, unit-tested below. */
function isEscalationDue_(dueDate, slaDays, today) {
  return startOfDay_(today) >= addDays_(startOfDay_(dueDate), slaDays);
}

function ensureEscalationRow_(task) {
  var existing = escalationMapByCycle_()[task.cycleId];
  if (existing) return existing;
  getSheet_(SHEETS.ESCALATION_LOG).appendRow([
    task.taskId, task.cycleId, task.employee, task.dueDate, '',
    'Pending', '', '', 'Not Sent', 'Open', '', task.taskName
  ]);
  return escalationMapByCycle_()[task.cycleId];
}

function updateEscalation_(cycleId, changes) {
  var sheet = getSheet_(SHEETS.ESCALATION_LOG);
  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][1] !== cycleId) continue;
    if (changes.firstAlertDate) sheet.getRange(i + 1, 5).setValue(changes.firstAlertDate);
    if (changes.lastAlertDate) sheet.getRange(i + 1, 11).setValue(changes.lastAlertDate);
    if (changes.escalationDate) sheet.getRange(i + 1, 8).setValue(changes.escalationDate);
    if (changes.leadershipStatus) sheet.getRange(i + 1, 9).setValue(changes.leadershipStatus);
    return;
  }
}

function readEscalations_() {
  var values = getSheet_(SHEETS.ESCALATION_LOG).getDataRange().getValues();
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    if (!values[i][1]) continue;
    rows.push({
      row: i + 1,
      taskId: values[i][0], cycleId: values[i][1], employee: values[i][2],
      dueDate: values[i][3] ? startOfDay_(values[i][3]) : null,
      firstAlertDate: values[i][4] || null,
      managerAcknowledgement: values[i][5],
      managerAcknowledgedAt: values[i][6] || null,
      escalationDate: values[i][7] || null,
      leadershipStatus: values[i][8],
      resolutionStatus: values[i][9],
      lastAlertDate: values[i][10] || null,
      taskName: values[i][11]
    });
  }
  return rows;
}

function escalationMapByCycle_() {
  var map = {};
  readEscalations_().forEach(function (r) { map[r.cycleId] = r; });
  return map;
}

/**
 * Sends ONE consolidated email listing all candidate tasks.
 * Returns true only if the email was actually sent, so callers only
 * mark alerts as sent when they really went out.
 */
function sendAlertEmail_(config, recipient, kind, tasks, today) {
  if (!config.sendEmails) {
    Logger.log(kind + ' skipped: SEND_EMAILS is FALSE on Config.');
    return false;
  }
  if (!isUsableEmail_(recipient)) {
    Logger.log(kind + ' skipped: recipient not configured on Config.');
    return false;
  }

  var lines = tasks.map(function (t) {
    return '- ' + t.taskName + ' (' + t.taskId + ') — ' + t.employee +
      ' — due ' + formatDate_(t.dueDate) + ' — status: ' + t.status +
      ' — proof required: ' + t.requiredProof + ' — cycle: ' + t.cycleId;
  });

  var subject = '[' + config.companyName + '] ' + kind + ': ' +
    tasks.length + ' task(s) need attention — ' + formatDate_(today);
  var body =
    (kind === 'Manager Alert'
      ? 'The following recurring tasks are due today or overdue and not yet completed:\n\n'
      : 'The following recurring tasks are still unresolved after the ' +
        config.slaDays + '-day escalation SLA:\n\n') +
    lines.join('\n') +
    '\n\nOpen the tracker: ' + SpreadsheetApp.getActiveSpreadsheet().getUrl() +
    '\nEmployees complete tasks from the Employee_Report sheet.' +
    (kind === 'Manager Alert'
      ? '\nManager: please acknowledge on the Manager_Dashboard sheet.'
      : '');

  try {
    MailApp.sendEmail(recipient, subject, body);
    return true;
  } catch (err) {
    Logger.log(kind + ' email failed: ' + err.message);
    return false;
  }
}

function emailConfigHint_(config) {
  var missing = [];
  if (!isUsableEmail_(config.managerEmail)) missing.push('MANAGER_EMAIL');
  if (!isUsableEmail_(config.leadershipEmail)) missing.push('LEADERSHIP_EMAIL');
  if (!config.sendEmails) return ' SEND_EMAILS is FALSE, so no email was sent.';
  return missing.length
    ? ' Set ' + missing.join(' and ') + ' on Config to enable email.'
    : '';
}

function isUsableEmail_(email) {
  return !!email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) &&
    email.toLowerCase().indexOf('@example.com') === -1;
}

// ---------------------------------------------------------------------------
// 7. Self-tests — evidence for the 8 assignment tests, written to Test_Log.
//    Logic tests run instantly; email tests report PASS only when the log
//    proves an email went out, otherwise READY / BLOCKED with instructions.
// ---------------------------------------------------------------------------

function runSelfTests() {
  refreshAll();
  var config = getConfig_();
  var tasks = readTasks_().filter(function (t) { return t.active; });
  var completions = getSheet_(SHEETS.COMPLETION_LOG).getDataRange().getValues().slice(1)
    .filter(function (r) { return r[1]; });
  var escalations = readEscalations_();
  var reportRows = Math.max(
    getSheet_(SHEETS.EMPLOYEE_REPORT).getLastRow() - 1, 0);
  var now = new Date();
  var results = [];

  // 1. Recurring cycle logic (pure date maths).
  var start = new Date(2026, 0, 1);
  var due = calculateDueDate_(start, 7);
  var nextDue = addDays_(due, 7); // completed on due date -> next due +7
  results.push([1, 'Recurring cycle logic',
    '7-day cycle starting 2026-01-01 is due 2026-01-07; completing it opens a cycle due 2026-01-14.',
    'Calculated due ' + formatDate_(due) + ', next due ' + formatDate_(nextDue) + '.',
    (formatDate_(due) === '2026-01-07' && formatDate_(nextDue) === '2026-01-14')
      ? 'PASS' : 'FAIL', now,
    'Complete any task on Employee_Report and watch Task_Master open the next cycle.']);

  // 2. Single-point completion.
  results.push([2, 'Single-point completion',
    'Every active task appears once on Employee_Report; employees update only there.',
    reportRows + ' report row(s) for ' + tasks.length + ' active task(s).',
    reportRows === tasks.length ? 'PASS' : 'FAIL', now,
    'Show Employee_Report: Ticket ID column + Mark Complete checkbox are the only inputs.']);

  // 3. Daily task completion without Ticket ID.
  var daily = { taskName: 'Daily Operations Update', requiredProof: 'Checkbox confirmation' };
  var portal = { taskName: 'Portal Task A', requiredProof: 'Ticket ID' };
  var dailyOk = validateProof_(daily, '').ok;
  var portalBlocked = !validateProof_(portal, '').ok;
  results.push([3, 'Daily task completion without Ticket ID',
    'Daily task accepts checkbox-only proof; portal task rejects a blank Ticket ID.',
    'Daily accepted: ' + dailyOk + '. Portal without Ticket ID rejected: ' + portalBlocked + '.',
    (dailyOk && portalBlocked) ? 'PASS' : 'FAIL', now,
    'Tick Mark Complete for Daily Operations Update with the Ticket ID column left blank.']);

  // 4. Same-day manager alert.
  var alerted = escalations.filter(function (r) { return r.firstAlertDate; });
  results.push([4, 'Same-day manager alert',
    'Daily check emails the manager about due/overdue tasks on the due date itself.',
    alerted.length
      ? alerted.length + ' cycle(s) have a First Alert Date in Escalation_Log.'
      : (isUsableEmail_(config.managerEmail)
        ? 'Manager email configured; no alert sent yet.'
        : 'MANAGER_EMAIL is not set on Config.'),
    alerted.length ? 'PASS'
      : (isUsableEmail_(config.managerEmail) ? 'READY' : 'BLOCKED'), now,
    'Demo helpers > Make Portal Task A overdue, then Run daily check now. Check the manager inbox.']);

  // 5. Manager acknowledgement.
  var acknowledged = escalations.filter(function (r) {
    return r.managerAcknowledgement === 'Yes';
  });
  results.push([5, 'Manager acknowledgement',
    'Manager ticks acknowledgement on Manager_Dashboard; timestamp is stored in Escalation_Log.',
    acknowledged.length
      ? acknowledged.length + ' acknowledgement(s) recorded.'
      : 'No acknowledgement recorded yet.',
    acknowledged.length ? 'PASS' : 'READY', now,
    'After test 4, tick Manager Acknowledgement on Manager_Dashboard.']);

  // 6. Leadership escalation.
  var escalated = escalations.filter(function (r) {
    return r.leadershipStatus === 'Sent';
  });
  results.push([6, 'Leadership escalation',
    'Unresolved tasks past the SLA are emailed to leadership once per cycle.',
    escalated.length
      ? escalated.length + ' escalation(s) marked Sent in Escalation_Log.'
      : (isUsableEmail_(config.leadershipEmail)
        ? 'Leadership email configured; no escalation sent yet.'
        : 'LEADERSHIP_EMAIL is not set on Config.'),
    escalated.length ? 'PASS'
      : (isUsableEmail_(config.leadershipEmail) ? 'READY' : 'BLOCKED'), now,
    'Demo helpers > Make Portal Task A escalation-ready, then Run daily check now.']);

  // 7. Escalation timing and SLA.
  var dueDate = new Date(2026, 0, 5);
  var beforeSla = isEscalationDue_(dueDate, config.slaDays,
    addDays_(dueDate, config.slaDays - 1));
  var atSla = isEscalationDue_(dueDate, config.slaDays,
    addDays_(dueDate, config.slaDays));
  results.push([7, 'Escalation timing and SLA',
    'No escalation before Due Date + ' + config.slaDays + ' day(s); escalation on that day.',
    'Day before SLA escalates: ' + beforeSla + '. On SLA day escalates: ' + atSla + '.',
    (!beforeSla && atSla) ? 'PASS' : 'FAIL', now,
    'Change ESCALATION_SLA_DAYS on Config and re-run this test.']);

  // 8. No duplicates.
  var completionCycles = completions.map(function (r) { return r[1]; });
  var escalationCycles = escalations.map(function (r) { return r.cycleId; });
  var uniqueCompletions = unique_(completionCycles).length === completionCycles.length;
  var uniqueEscalations = unique_(escalationCycles).length === escalationCycles.length;
  results.push([8, 'No duplicate cycles or alerts',
    'One Completion_Log row and one Escalation_Log row per Cycle ID; re-running sends nothing twice.',
    completionCycles.length + ' completion(s), ' + escalationCycles.length +
      ' escalation row(s); all Cycle IDs unique: ' +
      (uniqueCompletions && uniqueEscalations) + '.',
    (uniqueCompletions && uniqueEscalations) ? 'PASS' : 'FAIL', now,
    'Run daily check twice in a row: the second run sends 0 alerts and 0 escalations.']);

  var sheet = getSheet_(SHEETS.TEST_LOG);
  clearDataRows_(sheet, HEADERS.Test_Log.length);
  sheet.getRange(2, 1, results.length, HEADERS.Test_Log.length).setValues(results);
  sheet.getRange(2, 6, results.length, 1).setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.getRange(2, 3, results.length, 2).setWrap(true);
  sheet.getRange(2, 7, results.length, 1).setWrap(true);

  var summary = results.map(function (r) { return r[0] + ':' + r[4]; }).join('  ');
  toast_('Self-tests written to Test_Log. ' + summary);
  return results;
}

/** Due date for a cycle: inclusive, so a 1-day cycle is due the same day. */
function calculateDueDate_(cycleStart, frequencyDays) {
  return addDays_(startOfDay_(cycleStart), frequencyDays - 1);
}

// ---------------------------------------------------------------------------
// 8. Demo helpers — time travel for the assignment demonstration only.
//    They change dates; the emails that follow are real.
// ---------------------------------------------------------------------------

function resetDemoData() {
  var ui = SpreadsheetApp.getUi();
  var answer = ui.alert('Reset demo data?',
    'This clears Completion_Log, Escalation_Log, Test_Log and resets the ' +
    'four dummy tasks. Config emails are kept.',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;

  [SHEETS.COMPLETION_LOG, SHEETS.ESCALATION_LOG, SHEETS.TEST_LOG]
    .forEach(function (name) {
      clearDataRows_(getSheet_(name), HEADERS[name].length);
    });
  clearDataRows_(getSheet_(SHEETS.EMPLOYEE_REPORT),
    HEADERS.Employee_Report.length);
  clearDataRows_(getSheet_(SHEETS.TASK_MASTER), HEADERS.Task_Master.length);
  writeDummyTasks_();
  refreshAll();
  toast_('Demo data reset. Daily task is due today; portal tasks are due in 1, 5 and 10 days.');
}

function demoMakePortalTaskAOverdue() {
  var task = findTask_('TASK-002');
  if (!task) { toast_('TASK-002 not found. Run setup first.'); return; }
  // 7-day cycle starting 7 days ago was due yesterday.
  getSheet_(SHEETS.TASK_MASTER).getRange(task.row, 8)
    .setValue(addDays_(startOfDay_(new Date()), -7));
  refreshAll();
  toast_('Portal Task A is now overdue. Run "Run daily check now" to send the manager alert.');
}

function demoMakePortalTaskAEscalationReady() {
  var config = getConfig_();
  var task = findTask_('TASK-002');
  if (!task) { toast_('TASK-002 not found. Run setup first.'); return; }

  // Simulate elapsed time: due date was SLA days ago, manager was alerted then.
  var dueDate = addDays_(startOfDay_(new Date()), -config.slaDays);
  getSheet_(SHEETS.TASK_MASTER).getRange(task.row, 8)
    .setValue(addDays_(dueDate, -(task.frequencyDays - 1)));
  SpreadsheetApp.flush();

  task = findTask_('TASK-002');
  var esc = ensureEscalationRow_(task);
  var log = getSheet_(SHEETS.ESCALATION_LOG);
  log.getRange(esc.row, 4).setValue(dueDate);
  log.getRange(esc.row, 5).setValue(dueDate);   // First Alert Date (simulated)
  log.getRange(esc.row, 11).setValue(dueDate);  // Last Manager Alert Date
  log.getRange(esc.row, 8).setValue('');        // Escalation Date
  log.getRange(esc.row, 9).setValue('Not Sent');
  log.getRange(esc.row, 10).setValue('Open');

  refreshAll();
  toast_('Portal Task A is past the ' + config.slaDays +
    '-day SLA. Run "Run daily check now" to escalate to leadership.');
}

function findTask_(taskId) {
  var tasks = readTasks_();
  for (var i = 0; i < tasks.length; i++) {
    if (tasks[i].taskId === taskId) return tasks[i];
  }
  return null;
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

function readTasks_() {
  var values = getSheet_(SHEETS.TASK_MASTER).getDataRange().getValues();
  var tasks = [];
  for (var i = 1; i < values.length; i++) {
    if (!values[i][0]) continue;
    tasks.push({
      row: i + 1,
      taskId: values[i][0],
      taskName: values[i][1],
      employee: values[i][2],
      employeeEmail: values[i][3],
      frequencyDays: Number(values[i][4]) || 1,
      taskType: values[i][5],
      requiredProof: values[i][6],
      cycleStart: values[i][7] ? startOfDay_(values[i][7]) : null,
      dueDate: values[i][8] ? startOfDay_(values[i][8]) : null,
      status: values[i][9],
      active: values[i][10] === true,
      cycleId: values[i][11],
      lastCompletedAt: values[i][12] || null
    });
  }
  return tasks;
}

function getConfig_() {
  var map = {};
  var values = getSheet_(SHEETS.CONFIG).getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (values[i][0]) map[String(values[i][0]).trim()] = values[i][1];
  }
  var alertHour = Number(map.ALERT_HOUR);
  return {
    companyName: map.COMPANY_NAME || 'Allo Innoware',
    managerEmail: String(map.MANAGER_EMAIL || '').trim(),
    leadershipEmail: String(map.LEADERSHIP_EMAIL || '').trim(),
    slaDays: Math.max(0, Number(map.ESCALATION_SLA_DAYS) || 0),
    alertHour: (alertHour >= 0 && alertHour <= 23) ? alertHour : 18,
    sendEmails: map.SEND_EMAILS !== false &&
      String(map.SEND_EMAILS).toUpperCase() !== 'FALSE'
  };
}

function getSheet_(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet "' + name + '" is missing. Run setupPrototype first.');
  return sheet;
}

function ensureSheet_(ss, name, headers, widths) {
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  if (headers) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeaderRow_(sheet, 1, headers.length);
    sheet.setFrozenRows(1);
    if (!sheet.getFilter()) {
      sheet.getRange(1, 1, 1, headers.length).createFilter();
    }
  }
  widths.forEach(function (width, idx) {
    sheet.setColumnWidth(idx + 1, width);
  });
  return sheet;
}

function styleHeaderRow_(sheet, row, columns) {
  sheet.getRange(row, 1, 1, columns)
    .setBackground(COLOURS.headerBg)
    .setFontColor(COLOURS.headerText)
    .setFontWeight('bold')
    .setWrap(true);
}

function clearDataRows_(sheet, columns) {
  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, columns).clearContent()
      .clearDataValidations();
    sheet.getRange(2, 1, lastRow - 1, columns).setBackground(null);
  }
}

function applyStatusColours_(sheet, column, rowCount) {
  var range = sheet.getRange(2, column, rowCount, 1);
  var rules = sheet.getConditionalFormatRules().filter(function (rule) {
    return rule.getRanges().every(function (r) {
      return r.getSheet().getName() !== sheet.getName() ||
        r.getColumn() !== column;
    });
  });
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Overdue').setBackground('#f4cccc').setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('Due Today').setBackground('#fce5cd').setRanges([range]).build());
  sheet.setConditionalFormatRules(rules);
}

function startOfDay_(date) {
  var d = new Date(date);
  d.setHours(0, 0, 0, 0);
  return d;
}

function addDays_(date, days) {
  var d = new Date(date);
  d.setDate(d.getDate() + days);
  return d;
}

function formatDate_(date) {
  return Utilities.formatDate(new Date(date),
    Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function currentUserEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (err) {
    return '';
  }
}

function unique_(list) {
  var seen = {};
  return list.filter(function (item) {
    if (seen[item]) return false;
    seen[item] = true;
    return true;
  });
}

function toast_(message) {
  Logger.log(message);
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast(message, 'AI Operations', 8);
  } catch (err) {
    // Trigger runs have no UI; the log line above is the record.
  }
}
