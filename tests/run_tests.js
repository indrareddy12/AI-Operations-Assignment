/**
 * Node.js Verification Harness for apps-script/Code.gs
 *
 * Loads the actual Google Apps Script source into a VM context with faithful mocks of
 * SpreadsheetApp, Utilities (Asia/Kolkata), LockService, MailApp, Session, ContentService,
 * and asserts all 8 required assignment test cases + edge cases.
 *
 * Run: node tests/run_tests.js
 */

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

// ---------------------------------------------------------------------------
// Minimal faithful Google Apps Script mock environment
// ---------------------------------------------------------------------------
class MockRange {
  constructor(sheet, row, col, numRows = 1, numCols = 1) {
    this.sheet = sheet;
    this.row = row;
    this.col = col;
    this.numRows = numRows;
    this.numCols = numCols;
  }
  getSheet() { return this.sheet; }
  getRow() { return this.row; }
  getColumn() { return this.col; }
  getValue() { return this.getValues()[0][0]; }
  setValue(val) { this.setValues([[val]]); return this; }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const rr = this.row - 1 + r;
      const rowArr = this.sheet._grid[rr] || [];
      const slice = [];
      for (let c = 0; c < this.numCols; c++) {
        const cc = this.col - 1 + c;
        slice.push(rowArr[cc] !== undefined ? rowArr[cc] : '');
      }
      out.push(slice);
    }
    return out;
  }
  setValues(values) {
    for (let r = 0; r < values.length; r++) {
      const rr = this.row - 1 + r;
      if (!this.sheet._grid[rr]) this.sheet._grid[rr] = [];
      for (let c = 0; c < values[r].length; c++) {
        const cc = this.col - 1 + c;
        this.sheet._grid[rr][cc] = values[r][c];
      }
    }
    return this;
  }
  clearContent() {
    for (let r = 0; r < this.numRows; r++) {
      const rr = this.row - 1 + r;
      if (!this.sheet._grid[rr]) continue;
      for (let c = 0; c < this.numCols; c++) {
        const cc = this.col - 1 + c;
        this.sheet._grid[rr][cc] = '';
      }
    }
    return this;
  }
  insertCheckboxes() { return this; }
  removeCheckboxes() { return this; }
}

class MockSheet {
  constructor(name) {
    this.name = name;
    this._grid = [];
  }
  getName() { return this.name; }
  getLastRow() {
    for (let r = this._grid.length - 1; r >= 0; r--) {
      const row = this._grid[r];
      if (row && row.some(v => v !== '' && v !== null && v !== undefined)) {
        return r + 1;
      }
    }
    return 0;
  }
  getLastColumn() {
    let maxC = 0;
    for (const row of this._grid) {
      if (row && row.length > maxC) maxC = row.length;
    }
    return maxC;
  }
  getRange(row, col, numRows = 1, numCols = 1) {
    return new MockRange(this, row, col, numRows, numCols);
  }
  getDataRange() {
    const lr = Math.max(1, this.getLastRow());
    const lc = Math.max(1, this.getLastColumn());
    return this.getRange(1, 1, lr, lc);
  }
  appendRow(arr) {
    const nextRow = this.getLastRow() + 1;
    this.getRange(nextRow, 1, 1, arr.length).setValues([arr]);
    return this;
  }
  clear() {
    this._grid = [];
    return this;
  }
}

class MockSpreadsheet {
  constructor() {
    this.sheets = {};
    this.toasts = [];
  }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/ALLO-INNOWARE-DEMO/edit'; }
  getSheetByName(name) { return this.sheets[name] || null; }
  insertSheet(name) {
    const s = new MockSheet(name);
    this.sheets[name] = s;
    return s;
  }
  toast(msg, title) {
    this.toasts.push({ msg, title });
  }
}

function createSeededSpreadsheet() {
  const ss = new MockSpreadsheet();

  const pending = ss.insertSheet('Employee_Pending_View');
  pending.getRange(1, 1, 1, 1).setValue('ALLO INNOWARE');
  pending.getRange(2, 1, 1, 8).setValues([['Filter by Employee:', 'All Employees', '', 'Last Synced:', '', '', 'Pending Tasks:', 0]]);
  pending.getRange(5, 1, 1, 12).setValues([[
    'Task ID', 'Cycle ID', 'Task Name', 'Assigned To', 'Frequency', 'Due Date', 'Cutoff Time',
    'Status', 'Enter Ticket ID / Proof', 'Daily Done?', 'Optional Notes', 'Required Proof Type'
  ]]);

  const mgr = ss.insertSheet('Manager_Dashboard');
  mgr.getRange(14, 1, 1, 14).setValues([[
    'Alert ID', 'Task ID', 'Cycle ID', 'Task Name', 'Assigned To', 'Due Date', 'Alert Stage',
    'Sent At', 'Unresolved Hours', 'Manager Ack?', 'Ack By', 'Ack At', 'Manager Action / Follow-up Note', 'Resolution Status'
  ]]);

  const master = ss.insertSheet('Task_Master');
  master.appendRow([
    'Task ID', 'Task Name', 'Assigned To', 'Employee Email', 'Manager Email',
    'Frequency Type', 'Interval Days', 'Schedule Anchor', 'Window Days',
    'Cutoff Time (HH:MM)', 'Proof Type', 'Ticket Pattern', 'Active',
    'Current Cycle Num', 'Cycle Status', 'Current Cycle ID', 'Current Due Date',
    'Last Completed At', 'Last Completed By', 'Last Proof / Ticket ID',
    'L1 Alert Sent Cycle', 'L2 Escalated Cycle', 'Manager Ack Cycle'
  ]);

  const comp = ss.insertSheet('Completion_Log');
  comp.appendRow([
    'Log ID', 'Task ID', 'Cycle ID', 'Task Name', 'Assigned To', 'Due Date',
    'Completed At', 'Completed By', 'Proof Type', 'Ticket ID / Proof',
    'Notes', 'Completion Channel', 'SLA Result', 'Next Cycle ID', 'Next Due Date'
  ]);

  const esc = ss.insertSheet('Escalation_Log');
  esc.appendRow([
    'Alert ID', 'Idempotency Key', 'Task ID', 'Cycle ID', 'Task Name', 'Assigned To',
    'Due Date', 'Manager Ack', 'Alert Level', 'Trigger Reason', 'Sent To',
    'Sent At', 'Resolution Status', 'Ack By', 'Ack At', 'Manager Notes', 'Resolved At'
  ]);

  const cfg = ss.insertSheet('Config');
  cfg.appendRow(['Setting Key', 'Value', 'Description']);
  const cfgRows = [
    ['TIMEZONE', 'Asia/Kolkata', ''],
    ['WORKING_DAYS', '1,2,3,4,5,6', ''],
    ['HOLIDAYS', '2026-12-25,2027-01-26', ''],
    ['DEFAULT_MANAGER_EMAIL', 'manager.ops@alloinnoware.example', ''],
    ['LEADERSHIP_EMAILS', 'founder@alloinnoware.example,coo@alloinnoware.example', ''],
    ['DAILY_L1_GRACE_MINUTES', '30', ''],
    ['DAILY_L2_UNACK_HOURS', '16', ''],
    ['DAILY_L2_UNRESOLVED_HOURS', '19', ''],
    ['PORTAL_L1_GRACE_MINUTES', '30', ''],
    ['PORTAL_L2_UNACK_HOURS', '24', ''],
    ['PORTAL_L2_UNRESOLVED_HOURS', '48', ''],
    ['WEBHOOK_SECRET', 'ALLO-OPS-DEMO-SECRET', ''],
    ['DRY_RUN_EMAILS', 'FALSE', ''],
  ];
  cfgRows.forEach(r => cfg.appendRow(r));

  return ss;
}

function formatInTz(date, tz, fmt) {
  // Deterministic IST (+05:30) or UTC formatter for test harness
  const offsetMin = tz === 'Asia/Kolkata' ? 330 : 0;
  const shifted = new Date(date.getTime() + offsetMin * 60000);
  const y = shifted.getUTCFullYear();
  const m = String(shifted.getUTCMonth() + 1).padStart(2, '0');
  const d = String(shifted.getUTCDate()).padStart(2, '0');
  const hh = String(shifted.getUTCHours()).padStart(2, '0');
  const mm = String(shifted.getUTCMinutes()).padStart(2, '0');
  const ss = String(shifted.getUTCSeconds()).padStart(2, '0');
  if (fmt === 'yyyy-MM-dd') return `${y}-${m}-${d}`;
  if (fmt === 'yyyy-MM-dd HH:mm:ss') return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  return shifted.toISOString();
}

function loadAppsScriptContext(ss) {
  const sentEmails = [];
  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    RegExp,
    String,
    Number,
    Boolean,
    Object,
    Array,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => ({ createMenu: () => ({ addItem() { return this; }, addSeparator() { return this; }, addToUi() {} }) })
    },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
    },
    MailApp: {
      sendEmail: (opts) => { sentEmails.push(opts); }
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => 'tester@alloinnoware.example' })
    },
    Utilities: {
      formatDate: (date, tz, fmt) => formatInTz(date, tz, fmt),
      parseDate: (str, tz, _fmt) => {
        const offset = tz === 'Asia/Kolkata' ? '+05:30' : 'Z';
        return new Date(str.replace(' ', 'T') + ':00' + offset);
      }
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (txt) => ({ setMimeType: () => ({ body: txt }) })
    },
    HtmlService: {
      createHtmlOutput: (html) => ({ html })
    }
  };
  vm.createContext(sandbox);
  const code = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'Code.gs'), 'utf8');
  vm.runInContext(code, sandbox);
  return { ctx: sandbox, sentEmails };
}

// ---------------------------------------------------------------------------
// Execute & Verify All 8 Assignment Tests + Additional Coverage
// ---------------------------------------------------------------------------
function runVerification() {
  const ss = createSeededSpreadsheet();
  const { ctx, sentEmails } = loadAppsScriptContext(ss);

  const master = ss.getSheetByName('Task_Master');
  const pending = ss.getSheetByName('Employee_Pending_View');
  const mgr = ss.getSheetByName('Manager_Dashboard');
  const comp = ss.getSheetByName('Completion_Log');
  const esc = ss.getSheetByName('Escalation_Log');

  // Seed Monday 2026-12-14 10:00 IST
  const monMorning = new Date('2026-12-14T10:00:00+05:30');
  ctx.resetDemoScenario(monMorning);

  const report = [];
  function record(name, fn) {
    fn();
    report.push({ name, status: 'PASS' });
    console.log(`PASS | ${name}`);
  }

  // TEST 1 & 2: Recurring cycle (7d) & Single-point completion
  record('Test 1 & 2 — Single-point completion + 7-day cycle rollover (Employee B)', () => {
    const rowB = ctx.findPendingRowByTaskId_(pending, 'TSK-002');
    assert.ok(rowB >= 6, 'TSK-002 should appear in Employee_Pending_View');
    pending.getRange(rowB, 9).setValue('TKT-7001');
    ctx.onEditHandler(
      { range: pending.getRange(rowB, 9), value: 'TKT-7001' },
      new Date('2026-12-14T11:30:00+05:30'),
      'emp.b@alloinnoware.example'
    );

    const mRow = ctx.findMasterRowByTaskId_(master, 'TSK-002').data;
    assert.strictEqual(mRow[13], 2, 'Cycle Num should advance to 2');
    assert.strictEqual(mRow[15], 'TSK-002-C002', 'Cycle ID should advance to TSK-002-C002');
    assert.strictEqual(mRow[16], '2026-12-21', 'Next due date should be +7 days (2026-12-21)');
    assert.strictEqual(mRow[14], 'Scheduled', 'Next cycle outside 2-day window should be Scheduled');
    assert.strictEqual(mRow[19], 'TKT-7001', 'Last proof recorded');
    assert.strictEqual(ctx.findPendingRowByTaskId_(pending, 'TSK-002'), null, 'Completed task removed from Pending View');
    assert.strictEqual(comp.getLastRow(), 2, 'Completion_Log should have 1 entry');
  });

  // TEST 3: Daily task completion (1-click checkbox + WhatsApp note) AND Webhook path
  record('Test 3 — Daily task completion method (1-click checkbox + Sunday skip)', () => {
    const rowA = ctx.findPendingRowByTaskId_(pending, 'TSK-001');
    assert.ok(rowA >= 6, 'TSK-001 should appear in Employee_Pending_View');
    pending.getRange(rowA, 9).setValue('Shared daily dispatch summary in WhatsApp Ops group');
    pending.getRange(rowA, 10).setValue(true);
    ctx.onEditHandler(
      { range: pending.getRange(rowA, 10), value: 'TRUE' },
      new Date('2026-12-14T17:10:00+05:30'),
      'emp.a@alloinnoware.example'
    );
    const mRow = ctx.findMasterRowByTaskId_(master, 'TSK-001').data;
    assert.strictEqual(mRow[15], 'TSK-001-C002');
    assert.strictEqual(mRow[16], '2026-12-15', 'Daily task next due date advances to Tuesday');

    // Also verify Sunday skip (Saturday 2026-12-19 -> Monday 2026-12-21)
    master.getRange(2, 17).setValue('2026-12-19');
    ctx.syncEmployeePendingView(new Date('2026-12-19T12:00:00+05:30'));
    const webhookRes = ctx.doPost({
      postData: {
        contents: JSON.stringify({
          secret: 'ALLO-OPS-DEMO-SECRET',
          taskId: 'TSK-001',
          cycleId: 'TSK-001-C002',
          completedBy: 'Employee A (WhatsApp)',
          proof: 'WhatsApp webhook msg #9981'
        })
      }
    });
    const parsedWebhook = JSON.parse(webhookRes.body);
    assert.strictEqual(parsedWebhook.ok, true);
    assert.strictEqual(parsedWebhook.result.nextDueDate, '2026-12-21', 'Should skip Sunday Dec 20 and land on Monday Dec 21');
  });

  // TEST 7 (Boundary before grace) & TEST 4 (Same-day Manager Alert)
  record('Test 4 & 7 — Grace window respected at 17:15; Same-day L1 alert fired at 17:35', () => {
    const beforeGrace = ctx.runScheduledChecks(new Date('2026-12-14T17:15:00+05:30'));
    assert.strictEqual(beforeGrace.l1SentCount, 0, 'No L1 alert inside 30-min grace period (17:00..17:30)');
    assert.strictEqual(sentEmails.length, 0);

    const atAlertTime = ctx.runScheduledChecks(new Date('2026-12-14T17:35:00+05:30'));
    assert.strictEqual(atAlertTime.l1SentCount, 2, 'TSK-003 and TSK-004 should trigger L1 alerts on same day');
    assert.strictEqual(sentEmails.length, 1, 'Manager receives 1 batched same-day digest email');
    assert.strictEqual(sentEmails[0].to, 'manager.ops@alloinnoware.example');
    assert.ok(sentEmails[0].subject.includes('Same-Day Alert'));
    assert.strictEqual(ctx.findMasterRowByTaskId_(master, 'TSK-003').data[14], 'Manager Alerted');
    assert.strictEqual(ctx.findMasterRowByTaskId_(master, 'TSK-004').data[14], 'Manager Alerted');
  });

  // TEST 5: Manager Acknowledgement + Subsequent Completion Resolution (15-day task)
  record('Test 5 — Manager acknowledgement in Manager_Dashboard & subsequent task resolution', () => {
    const alertRowC = ctx.findManagerAlertRowByTaskId_(mgr, 'TSK-003');
    assert.ok(alertRowC >= 15, 'TSK-003 alert visible in Manager_Dashboard');
    mgr.getRange(alertRowC, 13).setValue('Called Employee C; updating portal ticket shortly');
    mgr.getRange(alertRowC, 10).setValue(true);
    ctx.onEditHandler(
      { range: mgr.getRange(alertRowC, 10), value: 'TRUE' },
      new Date('2026-12-14T18:05:00+05:30'),
      'manager.ops@alloinnoware.example'
    );

    const mRowC = ctx.findMasterRowByTaskId_(master, 'TSK-003').data;
    assert.strictEqual(mRowC[22], 'TSK-003-C001', 'Manager Ack Cycle recorded on Task_Master');

    // Employee C subsequently resolves TSK-003 -> alert auto-resolves & 15-day cycle rolls
    const rowC = ctx.findPendingRowByTaskId_(pending, 'TSK-003');
    pending.getRange(rowC, 9).setValue('TKT-1509');
    ctx.onEditHandler(
      { range: pending.getRange(rowC, 9), value: 'TKT-1509' },
      new Date('2026-12-15T10:30:00+05:30'),
      'emp.c@alloinnoware.example'
    );
    const mRowCAfter = ctx.findMasterRowByTaskId_(master, 'TSK-003').data;
    assert.strictEqual(mRowCAfter[15], 'TSK-003-C002');
    assert.strictEqual(mRowCAfter[16], '2026-12-29', '15-day cycle advances from 2026-12-14 to 2026-12-29');

    // Check Escalation_Log row for TSK-003 is Resolved + Acked
    const escData = esc.getDataRange().getValues();
    const escC = escData.find(r => r[2] === 'TSK-003');
    assert.strictEqual(escC[7], true, 'Manager Ack flag persisted in Escalation_Log');
    assert.strictEqual(escC[12], 'Resolved', 'Alert auto-resolved upon task completion');
  });

  // TEST 6a: Leadership escalation when Manager fails to acknowledge within 24h
  record('Test 6a — Leadership escalation when unacknowledged by Manager (>24h)', () => {
    // At +20h (2026-12-15 13:35), should NOT escalate yet
    const earlyCheck = ctx.runScheduledChecks(new Date('2026-12-15T13:35:00+05:30'));
    assert.strictEqual(earlyCheck.l2SentCount, 0, 'Should not escalate before 24h unacknowledged SLA');

    // At +24.5h after 17:35 L1 (2026-12-15 18:05), TSK-004 is unacknowledged -> L2 fires
    const escCheck = ctx.runScheduledChecks(new Date('2026-12-15T18:05:00+05:30'));
    assert.strictEqual(escCheck.l2SentCount, 1);
    assert.strictEqual(escCheck.l2Items[0].taskId, 'TSK-004');
    assert.ok(escCheck.l2Items[0].reason.includes('Unacknowledged'));
    assert.strictEqual(sentEmails.length, 2, 'Leadership escalation email sent');
    assert.strictEqual(sentEmails[1].to, 'founder@alloinnoware.example,coo@alloinnoware.example');
    assert.strictEqual(ctx.findMasterRowByTaskId_(master, 'TSK-004').data[14], 'Escalated');
  });

  // TEST 6b: Leadership escalation even when Manager acknowledged, if task stays unresolved past 48h hard SLA
  record('Test 6b — Leadership escalation when acknowledged but still unresolved past 48h SLA', () => {
    // Seed an extra 30-day task cycle that Manager DOES acknowledge, yet remains unresolved at +49h
    const t5Row = [
      'TSK-005', 'Portal Task D (Hard SLA Test)', 'Employee D', 'emp.d@alloinnoware.example',
      'manager.ops@alloinnoware.example', 'EVERY_N_DAYS', 30, 'DUE_DATE', 3, '17:00',
      'TICKET_ID', '^[A-Za-z0-9_-]{3,}$', true, 1, 'Due Today', 'TSK-005-C001', '2026-12-14',
      '', '', '', '', '', ''
    ];
    master.appendRow(t5Row);

    // L1 fires at 2026-12-14 17:35
    const r1 = ctx.runScheduledChecks(new Date('2026-12-14T17:35:00+05:30'));
    assert.strictEqual(r1.l1SentCount, 1);

    // Manager acknowledges TSK-005 at 2026-12-14 18:00
    const alertRow5 = ctx.findManagerAlertRowByTaskId_(mgr, 'TSK-005');
    mgr.getRange(alertRow5, 10).setValue(true);
    ctx.onEditHandler({ range: mgr.getRange(alertRow5, 10), value: 'TRUE' }, new Date('2026-12-14T18:00:00+05:30'), 'manager.ops@alloinnoware.example');

    // At +25h (2026-12-15 18:35): because Manager DID acknowledge, L2 does NOT fire early!
    const r2 = ctx.runScheduledChecks(new Date('2026-12-15T18:35:00+05:30'));
    assert.strictEqual(r2.l2SentCount, 0, 'Acknowledged item gets grace until 48h hard SLA');

    // At +48.5h after cutoff (2026-12-16 17:30): task STILL unresolved -> L2 fires!
    const r3 = ctx.runScheduledChecks(new Date('2026-12-16T17:30:00+05:30'));
    assert.strictEqual(r3.l2SentCount, 1);
    assert.strictEqual(r3.l2Items[0].taskId, 'TSK-005');
    assert.ok(r3.l2Items[0].reason.includes('Unresolved past hard 48h'));

    // Now Employee D finally completes TSK-005 (30-day task) -> rolls to +30 days (2027-01-13)
    const row5 = ctx.findPendingRowByTaskId_(pending, 'TSK-005');
    pending.getRange(row5, 9).setValue('TKT-3099');
    ctx.onEditHandler({ range: pending.getRange(row5, 9), value: 'TKT-3099' }, new Date('2026-12-16T18:00:00+05:30'), 'emp.d@alloinnoware.example');
    const m5 = ctx.findMasterRowByTaskId_(master, 'TSK-005').data;
    assert.strictEqual(m5[15], 'TSK-005-C002');
    assert.strictEqual(m5[16], '2027-01-13', '30-day cycle advances from 2026-12-14 to 2027-01-13');
  });

  // TEST 8: Idempotency — repeated scheduler runs & duplicate edits produce ZERO duplicate alerts or completions
  record('Test 8 — Idempotency: zero duplicate alerts, cycles, or completion rows', () => {
    const emailCountBefore = sentEmails.length;
    const compRowsBefore = comp.getLastRow();
    const escRowsBefore = esc.getLastRow();

    const dup1 = ctx.runScheduledChecks(new Date('2026-12-16T17:45:00+05:30'));
    const dup2 = ctx.runScheduledChecks(new Date('2026-12-16T18:00:00+05:30'));
    const dup3 = ctx.runScheduledChecks(new Date('2026-12-16T18:15:00+05:30'));

    assert.strictEqual(dup1.l1SentCount + dup1.l2SentCount, 0);
    assert.strictEqual(dup2.l1SentCount + dup2.l2SentCount, 0);
    assert.strictEqual(dup3.l1SentCount + dup3.l2SentCount, 0);
    assert.strictEqual(sentEmails.length, emailCountBefore, 'Zero duplicate emails sent');
    assert.strictEqual(esc.getLastRow(), escRowsBefore, 'Zero duplicate Escalation_Log rows');

    // Replay duplicate completion call for already-completed cycle TSK-002-C001
    const replayRes = ctx.completeTaskCycle_({
      taskId: 'TSK-002',
      expectedCycleId: 'TSK-002-C001',
      proof: 'TKT-7001',
      completedBy: 'emp.b@alloinnoware.example',
      now: new Date('2026-12-16T18:20:00+05:30')
    });
    assert.strictEqual(replayRes.status, 'ALREADY_COMPLETED');
    assert.strictEqual(comp.getLastRow(), compRowsBefore, 'Zero duplicate Completion_Log rows');
  });

  // Bonus: Employee Filter in Employee_Pending_View!B2
  record('Bonus — Employee Filter dropdown isolates tasks per employee', () => {
    pending.getRange(2, 2).setValue('Employee D');
    ctx.onEditHandler({ range: pending.getRange(2, 2), value: 'Employee D' }, new Date('2026-12-16T18:25:00+05:30'));
    const pData = pending.getDataRange().getValues().slice(5).filter(r => r[0]);
    assert.ok(pData.length >= 1);
    assert.ok(pData.every(r => r[3] === 'Employee D'), 'Filtered view only displays Employee D tasks');
  });

  // In-sheet Apps Script menu test runner (runAllTests)
  record('In-Sheet Menu Runner — Code.gs runAllTests() passes all 8 cases', () => {
    const res = ctx.runAllTests();
    assert.strictEqual(res.length, 8);
    const failed = res.filter(r => r[1] !== 'PASS');
    assert.strictEqual(failed.length, 0, 'Every row in Test_Results must PASS: ' + JSON.stringify(failed));
  });

  console.log(`\nALL ${report.length} VERIFICATION SUITES PASSED. Total emails dispatched in simulation: ${sentEmails.length}`);
}

runVerification();
