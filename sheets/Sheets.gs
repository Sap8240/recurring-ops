/**
 * Recurring Ops — Google Sheets layer (Apps Script).
 *
 * The engine (cycles, completion rules, SLA alerts, escalation, dedup) comes
 * from src/ and is bundled above this section as OpsEngine /
 * OpsSeed / OpsTests. This file only loads/saves that state from sheets,
 * renders the employee + manager views, and wires menus, edits and triggers.
 */

var E = OpsEngine;

var OPS = {
  manager: 'Manager', tasks: 'Task Master', employees: 'Employees', settings: 'Settings',
  cycles: 'Cycles', completions: 'Completions', emails: 'Email Log', runs: 'Run Log',
  tests: 'Tests', guide: 'How it works', start: 'Start here',
};
var EMP_PREFIX = 'My Tasks · ';
var FONT = 'Inter';
var COL = {
  ink: '#111111', muted: '#7a7a82', line: '#e2e2dc', soft: '#f6f6f3', white: '#ffffff', input: '#fffbea',
  bad: '#d1242f', badBg: '#fde8e8', warn: '#b26a00', warnBg: '#fdf1dc', ok: '#138a4b', okBg: '#e6f5ec',
  info: '#3b5bdb', infoBg: '#e8edfd', vio: '#7048e8', vioBg: '#efe9fd', lime: '#c6f432',
};
var DATE_FMT = 'ddd d mmm yyyy, hh:mm';

var EMP_COLS = ['Employee ID', 'Name', 'Email'];
var TASK_COLS = ['Task ID', 'Task', 'Assigned to (ID)', 'Employee', 'Frequency (days)', 'Proof', 'Cutoff (HH:MM)', 'Show days before due', 'First due date', 'Active', 'Expected completion'];
var CYC_COLS = ['Cycle ID', 'Task ID', 'Task', 'Employee ID', 'Employee', 'Proof', 'Scheduled', 'Due date', 'Opens', 'Deadline', 'Status', 'Stage',
  'Completed by', 'Completed at', 'Ticket ID', 'Update / note', 'Method', 'Late', 'Manager alerted', 'Acknowledged at', 'Ack by', 'Ack action', 'Ack note',
  'Escalated at', 'Escalation reason', 'Resolved notice sent', 'Created at',
  'Owned at', 'Owned by', 'Owner note', 'Re-escalated at'];
var CYC_DATE_COLS = [10, 14, 19, 20, 24, 26, 27, 28, 31];
var CYC_TEXT_COLS = [7, 8, 9, 15];
var COMP_COLS = ['ID', 'Cycle ID', 'Task ID', 'Employee ID', 'Completed at', 'Ticket ID', 'Update / note', 'Method', 'Late', 'Editor account'];
var MAIL_COLS = ['ID', 'Sent at', 'Type', 'To', 'Cc', 'Subject', 'Cycles', 'Delivery', 'Dedup key', 'Body'];
var RUN_COLS = ['Time', 'Trigger', 'New cycles', 'Reminders', 'Alerts', 'Escalations', 'Resolved', 'Emails'];

var SETTINGS = [
  ['Manager name', 'Ops Manager', 'Shown in emails'],
  ['Manager email', 'manager@example.com', 'Receives the same-day pending alert'],
  ['Leadership name', 'Leadership Team', ''],
  ['Leadership emails', 'leadership@example.com', 'Comma-separated. Receives escalations'],
  ['Reminder time', '10:00', 'Morning email to each employee listing their pending tasks'],
  ['Grace after cutoff (min)', 30, 'Manager alert goes out this long after a missed cutoff'],
  ['Manager ack window (h)', 4, 'Not acknowledged within this → escalate to leadership'],
  ['Resolve window (h)', 24, 'Still open this long after cutoff → escalate (even if acknowledged)'],
  ['Working days', 'Mon,Tue,Wed,Thu,Fri,Sat', 'Daily tasks skip other days; due dates roll to the next working day'],
  ['Send resolution notice', true, 'One “resolved” note when an alerted task gets done'],
  ['Email delivery', 'Simulate', 'Simulate = log only (Email Log). Send = real email from your Gmail'],
  ['Scheduler on', true, 'Automation runs every 15 minutes'],
  ['Manager away until', '', 'Manager unavailable? Enter the last away date (YYYY-MM-DD). Until then, missed tasks go straight to leadership with no 4 h wait. Clear it when the manager is back'],
  ['Cover contact', '', 'Optional extra email (e.g. a deputy) that also receives escalations'],
  ['Leadership ack window (h)', 12, 'Escalated item that nobody takes ownership of within this → one reminder to leadership'],
];
var DAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
var STATUS_LABEL = { open: 'Due', overdue: 'Overdue', done: 'Done', 'done-late': 'Done late', upcoming: 'Upcoming' };
var STAGE_LABEL = { alerted: 'Manager alerted', acknowledged: 'Acknowledged', escalated: 'Escalated', owned: 'Leadership owns it', resolved: 'Resolved', done: '' };
var TONE = {
  open: [COL.warnBg, COL.warn], overdue: [COL.badBg, COL.bad], done: [COL.okBg, COL.ok], 'done-late': [COL.okBg, COL.ok],
  upcoming: [COL.soft, COL.muted], alerted: [COL.warnBg, COL.warn], acknowledged: [COL.infoBg, COL.info],
  escalated: [COL.vioBg, COL.vio], resolved: [COL.okBg, COL.ok], owned: ['#e0f7f4', '#0f766e'],
};

/* ================================================================ menu == */

function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Recurring Ops')
    .addItem('▶ Start / restart the demo', 'menuStartDemo')
    .addItem('■ Stop background automation', 'menuStopDemo')
    .addSeparator()
    .addItem('Run automation now', 'menuRun')
    .addItem('Refresh reports', 'menuRefresh')
    .addSeparator()
    .addSubMenu(ui.createMenu('Demo clock')
      .addItem('Advance 1 hour', 'menuPlusHour')
      .addItem('Advance 1 day', 'menuPlusDay')
      .addItem('Jump to next event', 'menuNextEvent')
      .addItem('Back to real time', 'menuRealTime'))
    .addSeparator()
    .addItem('Run the test cases', 'menuTests')
    .addSeparator()
    .addItem('Set up / repair (run this first)', 'setup')
    .addItem('Reset demo data', 'menuReset')
    .addItem('Load showcase data (every status filled)', 'menuShowcase')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());
  var seeded = ensureStructure_();
  installTriggers_();
  withLock_(function () {
    if (seeded) startDemoClock_();
    var state = loadState_();
    var t = now_();
    E.runAutomation(state, t, { trigger: 'setup' });
    setLastTick_(t);
    saveState_(state, t);
  });
  renderGuide_();
  orderSheets_();
  ss.setActiveSheet(ss.getSheetByName(OPS.manager));
  ui_(function (ui) {
    ui.alert('Recurring Ops is ready',
      'Sheets, triggers and demo data are set up.\n\n' +
      '• Employees work only in their “My Tasks · …” tab: fill the Ticket ID / update and tick Done.\n' +
      '• The manager acknowledges alerts on the “Manager” tab.\n' +
      '• Automation runs every 15 minutes. Use Recurring Ops → Demo clock to fast-forward.\n\n' +
      'Emails are simulated (see Email Log) until you enter real addresses in Settings and set Email delivery to “Send”.',
      ui.ButtonSet.OK);
  });
}

function menuRun() {
  withLock_(function () {
    var state = loadState_();
    var t = now_();
    var r = E.runAutomation(state, t, { trigger: 'manual' });
    setLastTick_(t);
    saveState_(state, t);
    var did = [r.created && r.created + ' new cycle(s)', r.reminders && r.reminders + ' reminder(s)', r.alerts && r.alerts + ' alert(s)',
      r.escalations && r.escalations + ' escalation(s)', r.resolved && r.resolved + ' resolved'].filter(Boolean);
    toast_(did.length ? 'Automation ran · ' + did.join(' · ') : 'Automation ran · nothing new (no duplicates created)');
  });
}

function menuRefresh() {
  withLock_(function () {
    var s = loadState_();
    var t = now_();
    var made = E.generateCycles(s, t).length; // picks up tasks just added to the master
    saveState_(s, t);
    toast_(s._warnings.length
      ? '⚠ ' + s._warnings.join(' | ') + ' (see Task Master column L)'
      : 'Reports refreshed' + (made ? ' · ' + made + ' new cycle(s)' : '') + ' · every task is on its employee page');
  });
}
function menuPlusHour() { moveClock_('hour'); }
function menuPlusDay() { moveClock_('day'); }
function menuNextEvent() { moveClock_('next'); }
function menuRealTime() { moveClock_('real'); }

function menuTests() {
  var res = OpsTests.runAll();
  renderTests_(res);
  var passed = res.filter(function (r) { return r.pass; }).length;
  SpreadsheetApp.getActive().setActiveSheet(SpreadsheetApp.getActive().getSheetByName(OPS.tests));
  toast_(passed + '/' + res.length + ' test cases passed');
}

function menuReset() {
  var go = ui_(function (ui) {
    return ui.alert('Reset demo data?',
      'Clears Cycles, Completions, Email Log and Run Log, restores the 4 demo tasks’ due dates, and restarts the demo clock at 09:00 today. Settings, employees and any extra tasks are kept.',
      ui.ButtonSet.YES_NO) === ui.Button.YES;
  }, true);
  if (!go) return;
  withLock_(function () {
    [OPS.cycles, OPS.completions, OPS.emails, OPS.runs].forEach(function (n) { clearData_(sheet_(n)); });
    restoreDemoTasks_();
    startDemoClock_();
    var state = loadState_();
    var t = now_();
    E.runAutomation(state, t, { trigger: 'reset' });
    setLastTick_(t);
    saveState_(state, t);
  });
  toast_('Demo reset · clock at 09:00 today');
}

/**
 * Replaces the data with a scripted 4-day history from the real engine: at least two items
 * in every status and stage, and every log filled. Emails use the sheet owner's address
 * (plus-tags per role); the history emails are logged only, never sent.
 */
function menuShowcase() {
  var go = ui_(function (ui) {
    return ui.alert('Load showcase data?',
      'Replaces the tasks, cycles, completions, Email Log and Run Log with a 4-day demo history, sets the manager, leadership and employee emails to your own address (+manager, +leadership, +a…), and moves the demo clock to 12:15. History emails are logged, not sent.',
      ui.ButtonSet.YES_NO) === ui.Button.YES;
  }, true);
  if (!go) return;
  var me = '';
  try { me = Session.getEffectiveUser().getEmail(); } catch (err) { /* ignore */ }
  loadShowcase_(me);
  orderSheets_();
  SpreadsheetApp.getActive().setActiveSheet(sheet_(OPS.manager));
  toast_('Showcase loaded · clock at 12:15 · every status has data');
}

/** One click for a visitor: structure, triggers, a filled 4-day history, fake addresses, sending off. */
function menuStartDemo() {
  var emp = SpreadsheetApp.getActive().getSheetByName(OPS.employees);
  var real = emp && emp.getLastRow() > 1 && emp.getRange(2, 3, emp.getLastRow() - 1, 1).getValues()
    .some(function (r) { return r[0] && !/@example\.com$/i.test(String(r[0])); });
  if (real) {
    var go = ui_(function (ui) {
      return ui.alert('Replace everything with the demo?',
        'This Sheet has real email addresses. Starting the demo replaces the tasks, employees, cycles and logs with demo data and turns email sending off.',
        ui.ButtonSet.YES_NO) === ui.Button.YES;
    }, true);
    if (!go) return;
  }
  toast_('Setting up the demo. This can take up to a minute…');
  SpreadsheetApp.getActive().setSpreadsheetTimeZone(Session.getScriptTimeZone());
  ensureStructure_();
  setSetting_('Email delivery', 'Simulate');
  loadShowcase_('');
  renderTests_(OpsTests.runAll());
  renderGuide_();
  renderStart_();
  installTriggers_();
  orderSheets_();
  SpreadsheetApp.getActive().setActiveSheet(sheet_(OPS.start));
  toast_('✓ Demo ready. Continue with step 3 on this tab.');
}

function menuStopDemo() {
  removeTriggers_();
  toast_('Stopped. Nothing runs in the background now. “Start / restart the demo” or “Set up / repair” turns it back on.');
}

/** Fills the Sheet with the showcase history. With no owner address, everyone gets an @example.com one. */
function loadShowcase_(me) {
  withLock_(function () {
    var tag = function (t) { return me ? me.replace('@', '+' + t + '@') : t + '@example.com'; };
    setSetting_('Manager email', tag('manager'));
    setSetting_('Leadership emails', tag('leadership'));
    setSetting_('Manager away until', '');
    setSetting_('Cover contact', '');
    var emp = sheet_(OPS.employees);
    if (emp.getLastRow() > 1) emp.getRange(2, 1, emp.getLastRow() - 1, EMP_COLS.length).clearContent();
    emp.getRange(2, 1, 4, 3).setValues(['A', 'B', 'C', 'D'].map(function (id) { return [id, 'Employee ' + id, tag(id.toLowerCase())]; }));

    var probe = loadState_();
    probe.tasks = []; probe.cycles = []; probe.completions = []; probe.outbox = [];
    OpsShowcase.buildShowcase(probe, E.ymd(Date.now())); // dry run: get the task list
    var tsh = sheet_(OPS.tasks);
    if (tsh.getLastRow() > 1) tsh.getRange(2, 1, tsh.getLastRow() - 1, TASK_COLS.length).clearContent();
    ensureRows_(tsh, probe.tasks.length + 1);
    tsh.getRange(2, 1, probe.tasks.length, TASK_COLS.length).setValues(probe.tasks.map(taskRow_));
    try { tsh.getRange(2, 10, probe.tasks.length, 1).insertCheckboxes(); } catch (err) { /* typed column */ }
    tsh.getRange(2, 10, probe.tasks.length, 1).setValue(true);

    [OPS.cycles, OPS.completions, OPS.emails, OPS.runs].forEach(function (n) { clearData_(sheet_(n)); });
    SpreadsheetApp.flush();
    var state = loadState_();
    var r = OpsShowcase.buildShowcase(state, E.ymd(Date.now()));
    setOffset_(r.now - Date.now());
    setLastTick_(r.now);
    saveState_(state, r.now);
  });
}

function setSetting_(key, value) {
  var sh = sheet_(OPS.settings);
  var keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return String(r[0]).trim(); });
  var i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 1, 2).setValue(value);
}

/* ============================================================ triggers == */

/** Time-driven trigger (every 15 min). Replays every event since the last run at its exact time. */
function scheduledRun() {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) return;
  try {
    var state = loadState_();
    if (!state.settings.autoRun) return;
    var t = now_();
    var last = lastTick_() || t;
    E.advance(state, Math.min(last, t), t, 'scheduler');
    setLastTick_(t);
    saveState_(state, t);
  } finally {
    lock.releaseLock();
  }
}

/** Installable on-edit trigger: the single point where completions and acknowledgements are captured. */
function handleEdit(e) {
  if (!e || !e.range) return;
  // Setup tabs: apply changes straight away instead of waiting for the 15-minute run.
  var editedName = e.range.getSheet().getName();
  if (editedName === OPS.tasks || editedName === OPS.employees || editedName === OPS.settings) {
    try { menuRefresh(); } catch (err) { toast_('Error: ' + err.message); }
    return;
  }
  if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;
  if (String(e.value).toUpperCase() !== 'TRUE') return;
  var sh = e.range.getSheet();
  var name = sh.getName();
  var row = e.range.getRow(), col = e.range.getColumn();
  try {
    if (name.indexOf(EMP_PREFIX) === 0 && col === 8) return onDone_(sh, row, e);
    if (name === OPS.manager && col === 9) return onAck_(sh, row);
    if (name === OPS.manager && col === 11) return onOwn_(sh, row, e);
  } catch (err) {
    e.range.setValue(false);
    toast_('Error: ' + err.message);
  }
}

function onDone_(sh, row, e) {
  var empId = sh.getName().slice(EMP_PREFIX.length);
  var vals = sh.getRange(row, 1, 1, 10).getValues()[0];
  var cycleId = String(vals[9] || '');
  var input = String(vals[5] == null ? '' : vals[5]).trim();
  if (!cycleId) { sh.getRange(row, 8).setValue(false); return; }
  sh.getRange(row, 9).setValue('⏳ Saving…').setFontColor(COL.muted);
  SpreadsheetApp.flush(); // show feedback immediately; the rest runs after
  withLock_(function () {
    var state = loadState_();
    var t = now_();
    var r = E.complete(state, t, { cycleId: cycleId, by: empId, ticketId: input, note: input, method: 'check-in' });
    if (!r.ok) {
      sh.getRange(row, 8).setValue(false);
      sh.getRange(row, 9).setValue('✗ ' + r.error).setFontColor(COL.bad).setWrap(true);
      sh.autoResizeRows(row, 1);
      toast_('✗ ' + r.error);
      return;
    }
    state.completions[state.completions.length - 1].editor = editorEmail_(e);
    E.runAutomation(state, t, { trigger: 'completion' });
    setLastTick_(t);
    saveState_(state, t, { employees: [empId] });
    var task = taskOf_(state, cycleId);
    toast_('✓ ' + task + ' completed' + (r.next ? ' · next cycle due ' + r.next.dueDate : ''));
  });
}

function onAck_(sh, row) {
  var vals = sh.getRange(row, 1, 1, 12).getValues()[0];
  var cycleId = String(vals[11] || '');
  if (!cycleId) { sh.getRange(row, 9).setValue(false); return; }
  sh.getRange(row, 10).setValue('⏳ Saving…').setFontColor(COL.muted);
  SpreadsheetApp.flush();
  withLock_(function () {
    var state = loadState_();
    var t = now_();
    var r = E.acknowledge(state, t, { cycleId: cycleId, action: String(vals[6] || ''), note: String(vals[7] || '') });
    if (!r.ok) {
      sh.getRange(row, 9).setValue(false);
      sh.getRange(row, 10).setValue('✗ ' + r.error).setFontColor(COL.bad).setWrap(true);
      sh.autoResizeRows(row, 1);
      toast_('✗ ' + r.error);
      return;
    }
    var c = state.cycles.filter(function (x) { return x.id === cycleId; })[0];
    saveState_(state, t, { employees: c ? [c.assignee] : [] });
    toast_('✓ Acknowledged — recorded with time and action');
  });
}

/** Leadership ticks “Take ownership” on an escalated row: records who, when, and stops the reminder. */
function onOwn_(sh, row, e) {
  var vals = sh.getRange(row, 1, 1, 12).getValues()[0];
  var cycleId = String(vals[11] || '');
  if (!cycleId) { sh.getRange(row, 11).setValue(false); return; }
  sh.getRange(row, 10).setValue('⏳ Saving…').setFontColor(COL.muted);
  SpreadsheetApp.flush();
  withLock_(function () {
    var state = loadState_();
    var t = now_();
    var r = E.takeOwnership(state, t, { cycleId: cycleId, by: editorEmail_(e), note: String(vals[7] || '') });
    if (!r.ok) {
      sh.getRange(row, 11).setValue(false);
      sh.getRange(row, 10).setValue('✗ ' + r.error).setFontColor(COL.bad).setWrap(true);
      sh.autoResizeRows(row, 1);
      toast_('✗ ' + r.error);
      return;
    }
    var c = state.cycles.filter(function (x) { return x.id === cycleId; })[0];
    saveState_(state, t, { employees: c ? [c.assignee] : [] });
    toast_('✓ Ownership recorded — leadership is handling this');
  });
}

function removeTriggers_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (fn === 'scheduledRun' || fn === 'handleEdit') ScriptApp.deleteTrigger(t);
  });
}

function installTriggers_() {
  var ss = SpreadsheetApp.getActive();
  removeTriggers_();
  ScriptApp.newTrigger('scheduledRun').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
}

/* =============================================================== clock == */

function props_() { return PropertiesService.getScriptProperties(); }
function offset_() { return Number(props_().getProperty('CLOCK_OFFSET_MS')) || 0; }
function setOffset_(ms) { props_().setProperty('CLOCK_OFFSET_MS', String(Math.round(ms))); }
function lastTick_() { return Number(props_().getProperty('LAST_TICK')) || 0; }
function setLastTick_(ms) { props_().setProperty('LAST_TICK', String(ms)); }
function now_() { return Date.now() + offset_(); }

function startDemoClock_() {
  var probe = { settings: { workingDays: readSettings_().settings.workingDays } };
  var today = E.nextWorking(probe, E.ymd(Date.now()));
  var start = E.dateAt(today, '09:00');
  setOffset_(start - Date.now());
  setLastTick_(start);
}

function moveClock_(kind) {
  withLock_(function () {
    var state = loadState_();
    var from = now_();
    var to;
    if (kind === 'next') {
      to = E.nextEventTime(state, from);
      if (!to) { toast_('Nothing scheduled'); return; }
    } else if (kind === 'real') {
      to = Date.now();
      if (to <= from) { toast_('Already at or ahead of real time. Use Reset demo data to go back.'); return; }
    } else {
      to = from + (kind === 'hour' ? E.HOUR : E.DAY);
    }
    var runs = state.settings.autoRun ? E.advance(state, Math.min(lastTick_() || from, from), to, 'demo clock') : [];
    setOffset_(kind === 'real' ? 0 : to - Date.now());
    setLastTick_(to);
    saveState_(state, to);
    var mails = runs.reduce(function (n, r) { return n + r.emails.length; }, 0);
    toast_('Clock → ' + E.fmt(to) + (mails ? ' · ' + mails + ' email(s) ' + (state._delivery === 'Send' ? 'sent' : 'logged, see Email Log') : ''));
  });
}

/* ================================================================ load == */

function loadState_() {
  var ss = SpreadsheetApp.getActive();
  var cfg = readSettings_();
  var warnings = cfg.warnings.slice();

  var employees = dataRows_(OPS.employees, EMP_COLS.length).values
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) { return { id: String(r[0]).trim(), name: String(r[1]).trim() || String(r[0]).trim(), email: String(r[2]).trim() }; });

  var tr = dataRows_(OPS.tasks, TASK_COLS.length, { display: true });
  var tasks = [];
  var usedIds = {};
  tr.values.forEach(function (r) { if (String(r[0]).trim()) usedIds[String(r[0]).trim()] = true; });
  tr.values.forEach(function (r, i) {
    var name = String(r[1]).trim();
    var id = String(r[0]).trim();
    if (!id && !name) return;
    if (!id) { // new row typed by the user: give it an id
      var n = 1; while (usedIds['T' + n]) n++;
      id = 'T' + n; usedIds[id] = true;
      sheet_(OPS.tasks).getRange(i + 2, 1).setValue(id);
    }
    var t = {
      id: id, name: name, assignee: String(r[2]).trim(), freqDays: Number(r[4]),
      proof: /ticket/i.test(String(r[5])) ? 'ticket' : 'checkin',
      cutoff: hhmm_(r[6], tr.display[i][6]) || '18:00', leadDays: Number(r[7]) || 0,
      anchor: ymdOf_(r[8], tr.display[i][8]), active: r[9] === '' || r[9] === true || String(r[9]).toUpperCase() === 'TRUE',
      expected: String(r[10] || ''),
    };
    var problems = [];
    if (!t.assignee) problems.push('pick an employee in “Assigned to”');
    else if (!employees.some(function (e) { return e.id === t.assignee; })) problems.push('employee “' + t.assignee + '” is not on the Employees tab');
    if (!(t.freqDays >= 1 && t.freqDays <= 365 && Math.floor(t.freqDays) === t.freqDays)) problems.push('frequency must be a whole number 1–365');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(t.anchor)) problems.push('enter a first due date');
    if (t.freqDays > 1 && t.leadDays >= t.freqDays) t.leadDays = t.freqDays - 1;
    t._row = i + 2;
    t._paused = !t.active;
    t._problems = problems;
    if (problems.length) { warnings.push(id + ' ' + name + ': ' + problems.join(', ')); t.active = false; }
    tasks.push(t);
    // Housekeeping on the master row: show the employee name, give new rows an Active checkbox.
    var emp = employees.filter(function (e) { return e.id === t.assignee; })[0];
    var label = emp ? emp.name : (t.assignee ? '⚠ unknown' : '');
    var tsh = sheet_(OPS.tasks);
    if (String(r[3]) !== label) tsh.getRange(i + 2, 4).setValue(label);
    if (r[9] === '') tsh.getRange(i + 2, 10).insertCheckboxes().setValue(true);
  });

  var cycles = dataRows_(OPS.cycles, CYC_COLS.length).values.filter(function (r) { return r[0]; }).map(rowToCycle_);
  var completions = dataRows_(OPS.completions, COMP_COLS.length).values.filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), cycleId: String(r[1]), taskId: String(r[2]), by: String(r[3]), at: ms_(r[4]),
      ticketId: str_(r[5]) || null, note: str_(r[6]) || null, method: str_(r[7]), late: r[8] === 'Yes', editor: str_(r[9]) };
  });
  // Email bodies are never needed to decide what to send next; skip them (they are the bulk of the data).
  var outbox = dataRows_(OPS.emails, MAIL_COLS.length, { maxCol: MAIL_COLS.length - 1 }).values.filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), at: ms_(r[1]), kind: String(r[2]), to: list_(r[3]), cc: list_(r[4]), subject: String(r[5]),
      refs: list_(r[6]), delivery: String(r[7]), dedupKey: str_(r[8]), text: String(r[9]) };
  });

  // Assignee / proof / cutoff changes in the master apply to cycles that are still open.
  // The deadline is only moved while no alert has gone out, so sent alerts stay consistent.
  cycles.forEach(function (c) {
    if (c.completion) return;
    var t = tasks.filter(function (x) { return x.id === c.taskId; })[0];
    if (!t) return;
    c.assignee = t.assignee;
    c.proof = t.proof;
    if (!c.alert.managerAt) c.deadline = E.dateAt(c.dueDate, t.cutoff);
  });

  var url = ss.getUrl();
  var gid = function (name) { var sh = ss.getSheetByName(name); return sh ? sh.getSheetId() : 0; };
  return {
    settings: cfg.settings, people: cfg.people, employees: employees, tasks: tasks, cycles: cycles,
    completions: completions, outbox: outbox, runs: [], log: [], clockOffsetMs: offset_(),
    links: {
      me: function (id) { return url + '#gid=' + gid(EMP_PREFIX + id); },
      manager: function () { return url + '#gid=' + gid(OPS.manager); },
      ack: function () { return url + '#gid=' + gid(OPS.manager); },
    },
    _delivery: cfg.delivery, _warnings: warnings,
    _loaded: { completions: completions.length, outbox: outbox.length },
  };
}

function readSettings_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(OPS.settings);
  var map = {};
  if (sh) {
    var rg = sh.getDataRange();
    var v = rg.getValues(), d = rg.getDisplayValues();
    v.forEach(function (r, i) { if (i > 0) map[String(r[0]).trim()] = { v: r[1], d: (d[i] || [])[1] }; });
  }
  var get = function (k) { if (map[k]) return map[k]; var def = SETTINGS.filter(function (s) { return s[0] === k; })[0]; return { v: def[1], d: String(def[1]) }; };
  var num = function (k, lo, hi) { var x = Number(get(k).v); var def = SETTINGS.filter(function (s) { return s[0] === k; })[0][1]; return x >= lo && x <= hi ? x : def; };
  var bool = function (k) { var x = get(k).v; return x === true || String(x).toUpperCase() === 'TRUE'; };
  var days = String(get('Working days').v).split(/[,\s]+/).map(function (s) { return DAY_NAMES.indexOf(s.slice(0, 3).replace(/^./, function (c) { return c.toUpperCase(); })); }).filter(function (i) { return i >= 0; });
  var lead = list_(get('Leadership emails').v);
  var warn = [];
  var away = ymdOf_(get('Manager away until').v, get('Manager away until').d);
  if (away && !/^\d{4}-\d{2}-\d{2}$/.test(away)) { warn.push('Settings: “Manager away until” must be a date like 2026-12-05 (ignored)'); away = ''; }
  var cover = String(get('Cover contact').v || '').trim();
  if (cover && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cover)) { warn.push('Settings: “Cover contact” is not a valid email (ignored)'); cover = ''; }
  return {
    warnings: warn,
    settings: {
      appUrl: SpreadsheetApp.getActive().getUrl(),
      workingDays: days.length ? days : [1, 2, 3, 4, 5, 6],
      reminderTime: hhmm_(get('Reminder time').v, get('Reminder time').d) || '10:00',
      graceMinutes: num('Grace after cutoff (min)', 0, 600),
      ackHours: num('Manager ack window (h)', 0.25, 72),
      resolveHours: num('Resolve window (h)', 1, 240),
      notifyResolution: bool('Send resolution notice'),
      autoRun: bool('Scheduler on'),
      awayUntil: away,
      coverContact: cover,
      leadershipAckHours: num('Leadership ack window (h)', 1, 240),
    },
    people: {
      manager: { name: String(get('Manager name').v) || 'Manager', email: String(get('Manager email').v).trim() },
      leadership: (lead.length ? lead : ['leadership@example.com']).map(function (email) { return { name: String(get('Leadership name').v) || 'Leadership', email: email }; }),
    },
    delivery: /send/i.test(String(get('Email delivery').v)) ? 'Send' : 'Simulate',
  };
}

function rowToCycle_(r) {
  var c = {
    id: String(r[0]), taskId: String(r[1]), assignee: String(r[3]), proof: String(r[5]) === 'ticket' ? 'ticket' : 'checkin',
    nominal: ymdOf_(r[6]), dueDate: ymdOf_(r[7]), opensDate: ymdOf_(r[8]), deadline: ms_(r[9]),
    createdAt: ms_(r[26]), completion: null, alert: {},
  };
  if (ms_(r[13])) {
    c.completion = { cycleId: c.id, taskId: c.taskId, by: str_(r[12]), at: ms_(r[13]), ticketId: str_(r[14]) || null,
      note: str_(r[15]) || null, method: str_(r[16]) || 'check-in', late: r[17] === 'Yes' };
  }
  var a = c.alert;
  if (ms_(r[18])) a.managerAt = ms_(r[18]);
  if (ms_(r[19])) { a.ackAt = ms_(r[19]); a.ackBy = str_(r[20]); a.ackAction = str_(r[21]); a.ackNote = str_(r[22]) || null; }
  if (ms_(r[23])) { a.escalatedAt = ms_(r[23]); a.escalationReason = str_(r[24]); }
  if (ms_(r[25])) a.resolvedNoticeAt = ms_(r[25]);
  if (ms_(r[27])) { a.ownerAt = ms_(r[27]); a.ownerBy = str_(r[28]); a.ownerNote = str_(r[29]) || null; }
  if (ms_(r[30])) a.reEscalatedAt = ms_(r[30]);
  return c;
}

/* ================================================================ save == */

/** opts.employees: only re-render these employee tabs (default: all). The Manager tab is always refreshed. */
function saveState_(state, now, opts) {
  var only = opts && opts.employees;
  var v = E.view(state, now);
  var tName = {}, eName = {};
  state.tasks.forEach(function (t) { tName[t.id] = t.name; });
  state.employees.forEach(function (e) { eName[e.id] = e.name; });

  // Cycles: full rewrite (status is time-dependent).
  var rows = v.cycles.map(function (c) {
    var k = c.completion || {}, a = c.alert || {};
    return [c.id, c.taskId, tName[c.taskId] || '', c.assignee, eName[c.assignee] || '', c.proof, c.nominal, c.dueDate, c.opensDate,
      d_(c.deadline), STATUS_LABEL[c.status], STAGE_LABEL[c.stage] || '', k.by || '', d_(k.at), txt_(k.ticketId), txt_(k.note),
      k.method || '', c.completion ? (k.late ? 'Yes' : 'No') : '', d_(a.managerAt), d_(a.ackAt), a.ackBy || '', a.ackAction || '',
      txt_(a.ackNote), d_(a.escalatedAt), a.escalationReason || '', d_(a.resolvedNoticeAt), d_(c.createdAt),
      d_(a.ownerAt), a.ownerBy || '', txt_(a.ownerNote), d_(a.reEscalatedAt)];
  });
  var sh = sheet_(OPS.cycles);
  clearData_(sh);
  if (rows.length) {
    ensureRows_(sh, rows.length + 1);
    CYC_TEXT_COLS.forEach(function (c) { sh.getRange(2, c, rows.length, 1).setNumberFormat('@'); });
    sh.getRange(2, 1, rows.length, CYC_COLS.length).setValues(rows);
    CYC_DATE_COLS.forEach(function (c) { sh.getRange(2, c, rows.length, 1).setNumberFormat(DATE_FMT); });
    var tone = v.cycles.map(function (c) { return TONE[c.status] || [COL.white, COL.ink]; });
    sh.getRange(2, 11, rows.length, 1).setBackgrounds(tone.map(function (x) { return [x[0]]; })).setFontColors(tone.map(function (x) { return [x[1]]; }));
  }

  appendRows_(OPS.completions, state.completions.slice(state._loaded.completions).map(function (k) {
    return [k.id, k.cycleId, k.taskId, k.by, d_(k.at), txt_(k.ticketId), txt_(k.note), k.method, k.late ? 'Yes' : 'No', k.editor || ''];
  }));

  var fresh = state.outbox.slice(state._loaded.outbox);
  deliver_(state, fresh);
  appendRows_(OPS.emails, fresh.map(function (m) {
    return [m.id, d_(m.at), m.kind, m.to.join(', '), (m.cc || []).join(', '), txt_(m.subject), m.refs.join(', '), m.delivery, m.dedupKey || '', txt_(m.text)];
  }));
  appendRows_(OPS.runs, state.runs.map(function (r) {
    return [d_(r.at), r.trigger, r.created, r.reminders, r.alerts, r.escalations, r.resolved, r.emails.length];
  }));
  state._loaded = { completions: state.completions.length, outbox: state.outbox.length };
  state.runs = [];

  state.employees.forEach(function (e) { if (!only || only.indexOf(e.id) >= 0) renderEmployee_(state, now, v, e); });
  renderManager_(state, now, v);
  writeTaskStatus_(state, now, v);
}

/** Task Master column L: tells the admin exactly where each task shows, or why it doesn't. */
var STATUS_COL = TASK_COLS.length + 1;
function writeTaskStatus_(state, now, v) {
  var sh = SpreadsheetApp.getActive().getSheetByName(OPS.tasks);
  if (!sh) return;
  var last = state.tasks.reduce(function (m, t) { return Math.max(m, t._row || 0); }, 1);
  var vals = [['Shows on (auto)']], colors = [[COL.white]];
  for (var r = 2; r <= last; r++) { vals.push(['']); colors.push([COL.muted]); }
  state.tasks.forEach(function (t) {
    if (!t._row) return;
    var text, color;
    if (t._problems && t._problems.length) {
      text = '⚠ Not shown to anyone: ' + t._problems.join('; ');
      color = COL.bad;
    } else if (t._paused) {
      text = '⏸ Paused (Active unticked): hidden from ' + EMP_PREFIX + t.assignee;
      color = COL.muted;
    } else {
      var mine = v.cycles.filter(function (c) { return c.taskId === t.id && !c.completion; })
        .sort(function (a, b) { return a.deadline - b.deadline; });
      var act = mine.filter(function (c) { return c.status === 'open' || c.status === 'overdue'; })[0];
      var up = mine.filter(function (c) { return c.status === 'upcoming'; })[0];
      if (act) {
        text = '✓ ' + EMP_PREFIX + t.assignee + ' → Needs action, ' + (act.status === 'overdue' ? 'overdue since ' : 'due ') + dtLabel_(act.deadline, now);
        color = act.status === 'overdue' ? COL.bad : COL.ok;
      } else if (up) {
        text = '✓ ' + EMP_PREFIX + t.assignee + ' → Coming up, appears ' + dayLabel_(up.opensDate, now) + ' (due ' + dtLabel_(up.deadline, now) + ')';
        color = COL.ok;
      } else {
        text = '… waiting for the next refresh';
        color = COL.muted;
      }
    }
    vals[t._row - 1] = [text];
    colors[t._row - 1] = [color];
  });
  if (sh.getMaxColumns() < STATUS_COL) sh.insertColumnsAfter(sh.getMaxColumns(), STATUS_COL - sh.getMaxColumns());
  var rg = sh.getRange(1, STATUS_COL, vals.length, 1);
  rg.setValues(vals).setFontColors(colors).setFontFamily(FONT);
  // Rows below the last task (e.g. after deleting tasks) must not keep old status text.
  var stale = sh.getMaxRows() - vals.length;
  if (stale > 0) sh.getRange(vals.length + 1, STATUS_COL, stale, 1).clearContent();
  sh.getRange(1, STATUS_COL).setBackground(COL.ink).setFontWeight('bold');
}

function deliver_(state, mails) {
  mails.forEach(function (m) {
    if (m.delivery && m.delivery !== 'simulated') return; // e.g. showcase history: log only
    if (state._delivery !== 'Send') { m.delivery = 'Simulated'; return; }
    var rcpt = m.to.concat(m.cc || []);
    if (!rcpt.length || rcpt.some(function (x) { return /@example\.(com|org|net)$/i.test(x); })) { m.delivery = 'Skipped: example address'; return; }
    try {
      var opt = { to: m.to.join(','), subject: m.subject, body: m.text, name: 'Recurring Ops' };
      if (m.cc && m.cc.length) opt.cc = m.cc.join(',');
      MailApp.sendEmail(opt);
      m.delivery = 'Sent';
    } catch (err) {
      m.delivery = 'Failed: ' + err.message;
    }
  });
}

/* ============================================================== render == */

function Painter(sh, ncol) {
  this.sh = sh; this.n = ncol;
  this.v = []; this.bg = []; this.fc = []; this.fw = []; this.fs = [];
  this.heights = []; this.checks = []; this.lists = []; this.inputs = []; this.wraps = [];
}
var ROW_STYLE = {
  title: { fs: 18, fw: 'bold', h: 44 },
  sub: { fc: COL.muted, h: 22 },
  hint: { fc: COL.muted, h: 22 },
  gap: { h: 14 },
  section: { fs: 12, fw: 'bold', h: 36 },
  header: { bg: COL.ink, fc: COL.white, fw: 'bold', fs: 9, h: 30 },
  body: { h: 32 },
  empty: { fc: COL.muted, h: 32 },
  kpiLabel: { fc: COL.muted, fs: 9, h: 22 },
  kpi: { fs: 22, fw: 'bold', h: 42 },
};
Painter.prototype.row = function (cells, kind) {
  var st = ROW_STYLE[kind || 'body'] || {};
  var r = [], bg = [], fc = [], fw = [], fs = [];
  for (var i = 0; i < this.n; i++) {
    r.push(cells && cells[i] != null ? cells[i] : '');
    bg.push(st.bg || COL.white); fc.push(st.fc || COL.ink); fw.push(st.fw || 'normal'); fs.push(st.fs || 10);
  }
  this.v.push(r); this.bg.push(bg); this.fc.push(fc); this.fw.push(fw); this.fs.push(fs);
  this.heights.push(st.h || 28);
  return this.v.length;
};
Painter.prototype.tone = function (row, col, key) {
  var t = TONE[key]; if (!t) return;
  this.bg[row - 1][col - 1] = t[0]; this.fc[row - 1][col - 1] = t[1]; this.fw[row - 1][col - 1] = 'bold';
};
Painter.prototype.color = function (row, col, fc, fw) { this.fc[row - 1][col - 1] = fc; if (fw) this.fw[row - 1][col - 1] = fw; };
Painter.prototype.input = function (row, col) { this.bg[row - 1][col - 1] = COL.input; this.inputs.push([row, col]); };
Painter.prototype.check = function (row, col) { this.checks.push([row, col]); };
Painter.prototype.list = function (row, col, values) { this.lists.push([row, col, values]); this.bg[row - 1][col - 1] = COL.input; };
Painter.prototype.wrap = function (row, col) { this.wraps.push([row, col]); };
/** Groups [row, col] cells into vertical runs -> [row, col, count], so one API call covers many cells. */
function runs_(cells) {
  var sorted = cells.slice().sort(function (a, b) { return a[1] - b[1] || a[0] - b[0]; });
  var out = [];
  sorted.forEach(function (p) {
    var last = out[out.length - 1];
    if (last && last[1] === p[1] && last[0] + last[2] === p[0]) last[2]++;
    else out.push([p[0], p[1], 1]);
  });
  return out;
}
Painter.prototype.flush = function () {
  var sh = this.sh, n = this.v.length;
  if (!n) return;
  ensureRows_(sh, n + 5);
  var inputs = runs_(this.inputs), checks = runs_(this.checks);
  inputs.forEach(function (g) { sh.getRange(g[0], g[1], g[2], 1).setNumberFormat('@'); });
  // Plain numbers (counts) are written as text: a cell that earlier held a date keeps its
  // date format, which would otherwise show a count of 2 as "Mon 1 Jan".
  var vals = this.v.map(function (r) { return r.map(function (x) { return typeof x === 'number' ? "'" + x : x; }); });
  sh.getRange(1, 1, n, this.n).setValues(vals).setBackgrounds(this.bg).setFontColors(this.fc)
    .setFontWeights(this.fw).setFontSizes(this.fs).setFontFamily(FONT).setVerticalAlignment('middle').setHorizontalAlignment('left');
  var wrapped = {};
  this.wraps.forEach(function (p) { wrapped[p[0]] = true; });
  // Set heights in runs of equal height (fewer API calls); wrapped rows auto-size below.
  var hs = this.heights, start = 0;
  for (var i = 1; i <= hs.length; i++) {
    if (i === hs.length || hs[i] !== hs[start] || wrapped[i + 1] || wrapped[start + 1]) {
      if (!wrapped[start + 1]) sh.setRowHeights(start + 1, i - start, hs[start]);
      start = i;
    }
  }
  inputs.forEach(function (g) {
    sh.getRange(g[0], g[1], g[2], 1).setBorder(true, true, true, true, false, true, '#d6d3c4', SpreadsheetApp.BorderStyle.SOLID);
  });
  checks.forEach(function (g) { sh.getRange(g[0], g[1], g[2], 1).insertCheckboxes().setHorizontalAlignment('center'); });
  var listsByKey = {};
  this.lists.forEach(function (p) {
    var k = p[2].join('|');
    (listsByKey[k] = listsByKey[k] || { values: p[2], cells: [] }).cells.push([p[0], p[1]]);
  });
  Object.keys(listsByKey).forEach(function (k) {
    var rule = SpreadsheetApp.newDataValidation().requireValueInList(listsByKey[k].values, true).setAllowInvalid(false).build();
    runs_(listsByKey[k].cells).forEach(function (g) { sh.getRange(g[0], g[1], g[2], 1).setDataValidation(rule); });
  });
  this.wraps.forEach(function (p) { sh.getRange(p[0], p[1]).setWrap(true); });
  Object.keys(wrapped).forEach(function (r) { sh.autoResizeRows(Number(r), 1); });
};

function prepReport_(name, widths, tabColor) {
  var sh = sheet_(name);
  var mr = sh.getMaxRows(), mc = sh.getMaxColumns();
  sh.getRange(1, 1, mr, mc).clearDataValidations();
  sh.clear();
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(0);
  if (mc < widths.length) sh.insertColumnsAfter(mc, widths.length - mc);
  widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  if (tabColor) sh.setTabColor(tabColor);
  return sh;
}

/** Values typed but not yet submitted survive a re-render (keyed by the hidden cycle id). */
function keep_(name, idCol, cols) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  var out = {};
  if (!sh) return out;
  sh.getDataRange().getValues().forEach(function (r) {
    var id = String(r[idCol - 1] || '');
    if (!id) return;
    out[id] = {};
    cols.forEach(function (c) { out[id][c] = r[c - 1]; });
  });
  return out;
}

function renderEmployee_(state, now, v, emp) {
  var name = EMP_PREFIX + emp.id;
  var keep = keep_(name, 10, [6]);
  var sh = prepReport_(name, [180, 95, 145, 235, 135, 180, 80, 55, 230, 40], COL.lime);
  var P = new Painter(sh, 10);
  var mine = v.cycles.filter(function (c) { return c.assignee === emp.id && c.taskActive; });
  var act = mine.filter(function (c) { return c.status === 'open' || c.status === 'overdue'; }).sort(function (a, b) { return a.deadline - b.deadline; });
  var up = mine.filter(function (c) { return c.status === 'upcoming'; }).sort(function (a, b) { return a.deadline - b.deadline; });
  var done = mine.filter(function (c) { return c.completion; }).sort(function (a, b) { return b.completion.at - a.completion.at; }).slice(0, 8);
  var overdue = act.filter(function (c) { return c.status === 'overdue'; }).length;

  P.row([emp.name + ' — my pending tasks'], 'title');
  var s = P.row([(act.length ? act.length + ' need action' + (overdue ? ' · ' + overdue + ' overdue' : '') : '✓ All caught up') + '   ·   ' + clockLabel_(now)], 'sub');
  if (overdue) P.color(s, 1, COL.bad, 'bold');
  P.row(['Type the Ticket ID (or the update you posted on WhatsApp) in the yellow cell, then tick Done. That single entry closes the cycle — nothing else to update anywhere.'], 'hint');
  P.row([], 'gap');
  P.row(['Task', 'Frequency', 'Due', 'Status', 'Proof needed', 'Ticket ID / today’s update', 'WhatsApp', 'Done', 'Result', ''], 'header');
  if (!act.length) P.row(['Nothing pending right now.' + (up[0] ? ' Next: ' + up[0].taskName + ' opens ' + dayLabel_(up[0].opensDate, now) + '.' : '')], 'empty');
  act.forEach(function (c) {
    var r = P.v.length + 1;
    var stage = c.stage && STAGE_LABEL[c.stage] ? ' · ' + STAGE_LABEL[c.stage].toLowerCase() : '';
    var wa = c.proof === 'checkin' ? '=IF(LEN(F' + r + ')>0,HYPERLINK("https://wa.me/?text="&ENCODEURL(F' + r + '),"Share ↗"),"")' : '';
    P.row([c.taskName, freqLabel_(c.freqDays), dtLabel_(c.deadline, now),
      (c.status === 'overdue' ? 'Overdue ' + E.dur(now - c.deadline) : 'Due in ' + E.dur(c.deadline - now)) + stage,
      c.proof === 'ticket' ? 'Ticket ID from portal' : 'Update text you posted',
      keep[c.id] ? keep[c.id][6] : '', wa, false, '', c.id], 'body');
    P.tone(r, 4, c.status);
    P.input(r, 6);
    P.check(r, 8);
  });

  P.row([], 'gap');
  P.row(['Coming up'], 'section');
  P.row(['Task', 'Frequency', 'Due', 'Opens on report', '', '', '', '', '', ''], 'header');
  if (!up.length) P.row(['No upcoming cycles'], 'empty');
  up.forEach(function (c) { P.row([c.taskName, freqLabel_(c.freqDays), dtLabel_(c.deadline, now), dayLabel_(c.opensDate, now)], 'body'); });

  P.row([], 'gap');
  P.row(['Recently completed'], 'section');
  P.row(['Task', 'Cycle', 'Completed at', 'Status', 'Proof', '', '', '', '', ''], 'header');
  if (!done.length) P.row(['No completions yet'], 'empty');
  done.forEach(function (c) {
    var r = P.row([c.taskName, dayLabel_(c.dueDate, now), dtLabel_(c.completion.at, now), STATUS_LABEL[c.status],
      c.completion.ticketId ? 'Ticket ' + c.completion.ticketId : '“' + txt_(String(c.completion.note || '').slice(0, 120)) + '”'], 'body');
    P.tone(r, 4, c.status);
  });
  P.flush();
  sh.hideColumns(10);
}

function renderManager_(state, now, v) {
  var keep = keep_(OPS.manager, 12, [7, 8]);
  var sh = prepReport_(OPS.manager, [155, 160, 125, 105, 145, 125, 200, 100, 110, 190, 190, 40], COL.ink);
  var P = new Painter(sh, 12);
  var S = state.settings;
  var cs = v.cycles.filter(function (c) { return c.taskActive; });
  var openNow = cs.filter(function (c) { return c.status === 'open'; });
  var overdue = cs.filter(function (c) { return c.status === 'overdue'; }).sort(function (a, b) { return a.deadline - b.deadline; });
  var awaiting = cs.filter(function (c) { return !c.completion && c.alert.managerAt && !c.alert.ackAt; });
  var escalated = cs.filter(function (c) { return !c.completion && c.alert.escalatedAt; });
  var week = cs.filter(function (c) { return c.completion && c.completion.at > now - 7 * E.DAY; });
  var name = function (id) { var e = state.employees.filter(function (x) { return x.id === id; })[0]; return e ? e.name : id; };

  P.row(['Manager dashboard'], 'title');
  P.row([(overdue.length ? overdue.length + ' overdue across the team' : 'Team is on track') + '   ·   ' + clockLabel_(now)], 'sub');
  if (state._warnings.length) { var w = P.row(['⚠ ' + state._warnings.join(' | ')], 'hint'); P.color(w, 1, COL.bad, 'bold'); }
  var awayTo = E.awayUntil(state, now);
  if (awayTo) {
    var aw = P.row(['🏖 Manager away until ' + awayTo + ' — missed tasks go straight to leadership' + (S.coverContact ? ' and ' + S.coverContact : '') + ' (no 4 h wait)'], 'hint');
    P.color(aw, 1, COL.warn, 'bold');
  }
  P.row([], 'gap');
  P.row(['Due now', 'Overdue', 'Awaiting your ack', 'Escalated', 'Done · 7 days'], 'kpiLabel');
  var k = P.row([openNow.length, overdue.length, awaiting.length, escalated.length, week.length], 'kpi');
  P.color(k, 1, COL.warn); P.color(k, 2, overdue.length ? COL.bad : COL.muted); P.color(k, 3, awaiting.length ? COL.bad : COL.muted);
  P.color(k, 4, escalated.length ? COL.vio : COL.muted); P.color(k, 5, COL.ok);

  P.row([], 'gap');
  P.row(['Needs attention'], 'section');
  P.row(['Pick the action you took and tick Acknowledge. Not acknowledged within ' + S.ackHours + 'h → escalated to leadership; still open ' + S.resolveHours + 'h after cutoff → escalated anyway. Escalated items: leadership ticks “Take ownership”.'], 'hint');
  P.row(['Employee', 'Task', 'Due', 'Overdue by', 'Stage', 'Alerted at', 'Action taken', 'Note', 'Acknowledge', 'Result', 'Take ownership (leadership)', ''], 'header');
  if (!overdue.length) P.row(['No overdue tasks. Alerts appear ' + S.graceMinutes + ' min after a missed cutoff.'], 'empty');
  overdue.forEach(function (c) {
    var a = c.alert, r = P.v.length + 1;
    var stage = !a.managerAt ? 'Alert ' + dtLabel_(c.deadline + S.graceMinutes * E.MIN, now) : STAGE_LABEL[c.stage];
    var canAck = a.managerAt && !a.ackAt;
    var canOwn = a.escalatedAt && !a.ownerAt;
    P.row([name(c.assignee), c.taskName, dtLabel_(c.deadline, now), E.dur(now - c.deadline), stage, a.managerAt ? dtLabel_(a.managerAt, now) : '—',
      canAck ? (keep[c.id] ? keep[c.id][7] : '') : (a.ackAction || ''),
      canAck ? (keep[c.id] ? keep[c.id][8] : '') : (a.ackNote || ''),
      canAck ? false : (a.ackAt ? '✓ ' + dtLabel_(a.ackAt, now) : ''), '',
      canOwn ? false : (a.ownerAt ? '👤 ' + (a.ownerBy || 'Leadership') + ' · ' + dtLabel_(a.ownerAt, now) : ''),
      (canAck || canOwn) ? c.id : ''], 'body');
    P.tone(r, 5, c.stage || 'overdue');
    P.color(r, 4, COL.bad, 'bold');
    if (canAck) { P.list(r, 7, E.ACK_ACTIONS); P.input(r, 8); P.check(r, 9); }
    if (canOwn) P.check(r, 11);
  });

  P.row([], 'gap');
  P.row(['Team'], 'section');
  P.row(['Employee', 'Due now', 'Overdue', 'Oldest overdue', 'Last completion', 'Report', '', '', '', '', ''], 'header');
  var ss = SpreadsheetApp.getActive();
  v.team.forEach(function (e) {
    var tab = ss.getSheetByName(EMP_PREFIX + e.id);
    var r = P.row([e.name, e.open, e.overdue, e.oldestOverdue ? E.dur(now - e.oldestOverdue) : '—', e.lastDone ? dtLabel_(e.lastDone, now) : '—',
      tab ? '=HYPERLINK("#gid=' + tab.getSheetId() + '","Open ↗")' : ''], 'body');
    if (e.overdue) P.color(r, 3, COL.bad, 'bold');
  });

  var hist = v.cycles.filter(function (c) { return c.alert.managerAt; }).sort(function (a, b) { return b.alert.managerAt - a.alert.managerAt; });
  P.row([], 'gap');
  P.row(['Alert log — was it reviewed, and was the task then completed?'], 'section');
  P.row(['Task', 'Employee', 'Cycle due', 'Alerted', 'Manager review', 'Task outcome', 'Leadership', '', '', '', ''], 'header');
  if (!hist.length) P.row(['No alerts raised yet. Try Recurring Ops → Demo clock → Jump to next event.'], 'empty');
  hist.forEach(function (c) {
    var a = c.alert;
    var r = P.row([c.taskName, name(c.assignee), dayLabel_(c.dueDate, now), dtLabel_(a.managerAt, now),
      a.ackAt ? 'Acknowledged ' + dtLabel_(a.ackAt, now) + ' — ' + a.ackAction : (c.completion ? 'Not needed' : 'Not yet'),
      c.completion ? (c.completion.late ? 'Completed late ' : 'Completed ') + dtLabel_(c.completion.at, now) : 'Still pending',
      a.escalatedAt ? 'Escalated ' + dtLabel_(a.escalatedAt, now) + ' — ' + a.escalationReason
        + (a.ownerAt ? ' · 👤 owned by ' + (a.ownerBy || 'leadership') : (a.reEscalatedAt ? ' · reminder sent ' + dtLabel_(a.reEscalatedAt, now) : '')) : '—'], 'body');
    P.tone(r, 5, a.ackAt ? 'acknowledged' : (c.completion ? 'upcoming' : 'overdue'));
    P.tone(r, 6, c.completion ? 'done' : 'overdue');
    if (a.escalatedAt) P.tone(r, 7, a.ownerAt ? 'owned' : 'escalated');
    P.wrap(r, 5); P.wrap(r, 7);
  });
  P.flush();
  sh.hideColumns(12);
}

function renderTests_(res) {
  var sh = prepReport_(OPS.tests, [70, 230, 70, 40, 720], '#7048e8');
  var P = new Painter(sh, 5);
  var passed = res.filter(function (r) { return r.pass; }).length;
  var checks = res.reduce(function (n, t) { return n + t.steps.filter(function (s) { return s.ok !== null; }).length; }, 0);
  P.row(['Test cases · 1–8 core, 9–10 extras'], 'title');
  var s = P.row([passed + '/' + res.length + ' passed · ' + checks + ' assertions · run ' + E.fmt(Date.now()) + ' on an isolated copy with a fixed clock (Mon 23 Nov 2026) — live data untouched'], 'sub');
  P.color(s, 1, passed === res.length ? COL.ok : COL.bad, 'bold');
  P.row([], 'gap');
  res.forEach(function (t) {
    var r = P.row(['TEST ' + t.id, t.title, t.pass ? 'PASS' : 'FAIL', '', t.goal], 'header');
    P.tone(r, 3, t.pass ? 'done' : 'overdue');
    t.steps.forEach(function (st) {
      var x = P.row(['', '', '', st.ok === null ? '·' : st.ok ? '✓' : '✗', st.text], st.ok === null ? 'hint' : 'body');
      if (st.ok !== null) P.color(x, 4, st.ok ? COL.ok : COL.bad, 'bold');
      if (st.ok === false) P.color(x, 5, COL.bad);
    });
    P.row([], 'gap');
  });
  P.flush();
}

/** The visitor's tour. The steps match the showcase data exactly (clock at 12:15). */
function renderStart_() {
  var sh = prepReport_(OPS.start, [44, 860], '#138a4b');
  var P = new Painter(sh, 2);
  var step = function (n, title, lines) {
    P.row([n, title], 'section');
    lines.forEach(function (l) { P.wrap(P.row(['', l], 'body'), 2); });
  };
  P.row(['Try it yourself in 5 minutes'], 'title');
  P.row(['A Google Sheet that reminds, alerts and escalates recurring tasks by itself. Everyone in it is made up.'], 'sub');
  P.row(['Use a computer: the Google Sheets phone app does not show the menu.'], 'hint');
  P.row([], 'gap');
  step('1', 'Make your own copy', [
    'File → Make a copy. Skip this if you already have your own copy. Nothing you do in it affects anyone else.']);
  step('2', 'Start the demo', [
    'Menu: Recurring Ops → ▶ Start / restart the demo. The menu appears a few seconds after the Sheet opens, to the right of Help.',
    'Google asks for permission once. The script in your copy belongs to you, so Google calls it unverified: choose Advanced → Go to … (unsafe). If the demo does not start by itself after that, choose the menu item again.',
    'The demo never sends email. Everything it would send is written to the Email Log tab.']);
  step('3', 'Be the employee', [
    'Open My Tasks · A. Next to Daily Operations Update, type any update in the yellow cell, then tick Done. The task closes and the next one is scheduled.',
    'Open My Tasks · D. On the first Payment Reconciliation row, enter PAY-24127 and tick Done: it is rejected because that ticket was already used. On the same row, try PAY-30001 instead.']);
  step('4', 'Be the manager', [
    'Open Manager. On one row marked “Manager alerted”, pick an action and tick Acknowledge. Leave any other “Manager alerted” row alone.']);
  step('5', 'Fast-forward time', [
    'Menu: Recurring Ops → Demo clock → Jump to next event, until the message says an email was logged. The row nobody acknowledged is now Escalated, and the email is in the Email Log.']);
  step('6', 'Try to make it repeat itself', [
    'Menu: Recurring Ops → Run automation now, a few times. No alert is ever sent twice.']);
  step('7', 'Finished?', [
    'Menu: Recurring Ops → ■ Stop background automation, or just delete your copy. To use it with a real team, follow the setup guide on GitHub:']);
  P.row(['', '=HYPERLINK("https://github.com/Sap8240/recurring-ops","github.com/Sap8240/recurring-ops")'], 'body');
  P.flush();
}

function renderGuide_() {
  var sh = prepReport_(OPS.guide, [900], '#7a7a82');
  var P = new Painter(sh, 1);
  var lines = [
    ['title', 'How it works'],
    ['sub', 'Recurring task tracking, pending reports and escalation — all driven from this spreadsheet.'],
    ['gap', ''],
    ['section', '1 · Employees — one place, one update'],
    ['body', 'Open your tab “My Tasks · <your ID>”. Everything due is listed with its deadline and the proof required.'],
    ['body', 'Portal tasks: type the Ticket ID in the yellow cell and tick Done. The cycle closes and the next one is scheduled automatically.'],
    ['body', 'Daily update (no ticket): type the update once in the yellow cell, click “Share ↗” to post exactly that text to the WhatsApp group, then tick Done.'],
    ['body', 'The system records who, when and the exact text/ticket. Re-submissions, reused Ticket IDs and blanks are rejected.'],
    ['gap', ''],
    ['section', '2 · Manager — see everyone, acknowledge alerts'],
    ['body', 'The Manager tab shows due/overdue counts, a Needs-attention list, the team table and an alert log.'],
    ['body', 'When a pending-task email arrives: follow up with the employee, then on the Manager tab pick the action taken and tick Acknowledge.'],
    ['body', 'The alert log shows, per item, whether it was acknowledged and whether the task was then completed.'],
    ['gap', ''],
    ['section', '3 · SLA timeline (editable in Settings)'],
    ['body', '10:00 — reminder email to each employee with pending items (once per employee per working day).'],
    ['body', '18:00 cutoff — the task turns Overdue.'],
    ['body', 'Cutoff + 30 min — same-day digest email to the manager listing every employee/task still pending.'],
    ['body', 'Alert + 4 h — not acknowledged → escalation email to leadership (manager cc’d).'],
    ['body', 'Cutoff + 24 h — still not completed (even if acknowledged) → escalation to leadership.'],
    ['body', 'On completion — one “resolved” note to the manager (and leadership if it was escalated).'],
    ['body', 'Manager away? Enter a date in Settings → “Manager away until”: missed tasks then go straight to leadership (and the optional Cover contact) with no 4 h wait, in one email.'],
    ['body', 'Leadership takes over an escalated item by ticking “Take ownership” on the Manager tab (recorded with who and when). If nobody does within 12 h, one reminder is sent.'],
    ['body', 'Why: 30 min grace avoids punishing a 18:05 update but keeps the alert same-day; 4 h gives the manager the evening to act; 24 h is one full cycle so a daily miss never silently becomes two.'],
    ['gap', ''],
    ['section', '4 · No duplicates'],
    ['body', 'Cycle IDs are <task>@<scheduled date>, so re-running never creates a second cycle. Each cycle stores alerted / acknowledged / escalated / resolved-notice timestamps and is emailed about at most once per stage. Several items in one run share one digest email.'],
    ['gap', ''],
    ['section', '5 · Demo & tests'],
    ['body', 'Recurring Ops → Demo clock fast-forwards time (+1 hour, +1 day, next event); every scheduled run in between is replayed at its exact time.'],
    ['body', 'Recurring Ops → Run automation now — press it repeatedly: later runs report “nothing new”.'],
    ['body', 'Recurring Ops → Run the test cases — writes the results to the Tests tab.'],
    ['body', 'Recurring Ops → Reset demo data — clean day starting 09:00. “Back to real time” returns to the live clock.'],
    ['gap', ''],
    ['section', '6 · Going live'],
    ['body', 'Settings: enter real manager / leadership emails; Employees: real names and emails; then set Email delivery to “Send”. Emails come from the spreadsheet owner’s Gmail.'],
    ['body', 'Task Master: add a row (ID is filled in automatically). Changes apply from the next automation run (or Recurring Ops → Refresh reports).'],
    ['body', 'Data tabs (Cycles, Completions, Email Log, Run Log) are written by the system — read them, don’t edit them.'],
  ];
  lines.forEach(function (l) { var r = P.row([l[1]], l[0]); if (l[0] === 'body') P.wrap(r, 1); });
  P.flush();
}

/* ============================================================ structure == */

/** Creates missing sheets/headers. Seeds demo data if Task Master is empty. Returns true if seeded. */
function ensureStructure_() {
  var ss = SpreadsheetApp.getActive();
  var seeded = false;
  var today = E.ymd(Date.now());
  var demo = OpsSeed.seed(today, Date.now());

  var emp = dataSheet_(OPS.employees, EMP_COLS, [110, 200, 260]);
  if (emp.getLastRow() < 2) {
    emp.getRange(2, 1, demo.employees.length, 3).setValues(demo.employees.map(function (e) { return [e.id, e.name, e.email]; }));
  }

  var set = dataSheet_(OPS.settings, ['Setting', 'Value', 'Notes'], [220, 260, 480]);
  var have = {};
  if (set.getLastRow() > 1) set.getRange(2, 1, set.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
  SETTINGS.forEach(function (s) {
    if (have[s[0]]) return;
    var r = set.getLastRow() + 1;
    if (typeof s[1] !== 'boolean') set.getRange(r, 2).setNumberFormat('@'); // text, except real checkboxes
    set.getRange(r, 1, 1, 3).setValues([[s[0], typeof s[1] === 'boolean' ? '' : String(s[1]), s[2]]]);
    if (typeof s[1] === 'boolean') set.getRange(r, 2).insertCheckboxes().setValue(s[1]);
  });
  var rows = set.getRange(2, 1, set.getLastRow() - 1, 1).getValues();
  rows.forEach(function (r, i) {
    if (String(r[0]) === 'Email delivery') {
      set.getRange(i + 2, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Simulate', 'Send'], true).build());
    }
  });
  set.getRange(2, 3, set.getLastRow() - 1, 1).setFontColor(COL.muted);

  var tasks = dataSheet_(OPS.tasks, TASK_COLS, [70, 220, 120, 140, 120, 150, 110, 140, 130, 70, 320]);
  var maxR = tasks.getMaxRows() - 1;
  // Each rule is applied on its own: if Sheets has turned Task Master into a Table with typed
  // columns, some cell rules are refused. That must never stop setup, so failures are skipped.
  var soft = function (fn) { try { fn(); SpreadsheetApp.flush(); } catch (err) { /* refused by a Table column type */ } };
  soft(function () { tasks.getRange(2, 3, maxR, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(emp.getRange('A2:A'), true).setAllowInvalid(false).build()); });
  soft(function () { tasks.getRange(2, 6, maxR, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Ticket ID', 'Update (WhatsApp)'], true).build()); });
  soft(function () { tasks.getRange(2, 7, maxR, 1).setNumberFormat('@'); });
  soft(function () { tasks.getRange(2, 9, maxR, 1).setNumberFormat('yyyy-mm-dd'); });
  // Block bad input at the cell, with a hint, so a task can't silently fail to appear.
  var dv = function () { return SpreadsheetApp.newDataValidation().setAllowInvalid(false); };
  soft(function () { tasks.getRange(2, 5, maxR, 1).setDataValidation(dv().requireNumberBetween(1, 365).setHelpText('Repeat every N days: a whole number 1–365 (1 = daily, 7 = weekly).').build()); });
  soft(function () { tasks.getRange(2, 7, maxR, 1).setDataValidation(dv().requireFormulaSatisfied('=OR(G2="",REGEXMATCH(TO_TEXT(G2),"^([01]?[0-9]|2[0-3]):[0-5][0-9]$"))').setHelpText('Daily cutoff time as HH:MM, e.g. 18:00.').build()); });
  soft(function () { tasks.getRange(2, 8, maxR, 1).setDataValidation(dv().requireNumberBetween(0, 365).setHelpText('How many days before the due date the task appears on the employee page (0 = on the day).').build()); });
  soft(function () { tasks.getRange(2, 9, maxR, 1).setDataValidation(dv().requireDate().setHelpText('First due date, e.g. 2026-12-01.').build()); });
  soft(function () { tasks.setColumnWidth(STATUS_COL, 380); });
  soft(function () { tasks.getRange(2, 4, maxR, 1).setFontColor(COL.muted); });
  if (tasks.getLastRow() < 2) {
    seeded = true;
    var tr = demo.tasks.map(taskRow_);
    tasks.getRange(2, 1, tr.length, TASK_COLS.length).setValues(tr);
    tasks.getRange(2, 10, tr.length, 1).insertCheckboxes().setValues(tr.map(function () { return [true]; }));
  }

  dataSheet_(OPS.cycles, CYC_COLS, CYC_COLS.map(function (h, i) { return i < 6 ? 120 : 130; }));
  sheet_(OPS.cycles).setFrozenColumns(1);
  var comp = dataSheet_(OPS.completions, COMP_COLS, [60, 140, 70, 90, 160, 110, 320, 90, 60, 200]);
  comp.getRange(2, 5, comp.getMaxRows() - 1, 1).setNumberFormat(DATE_FMT);
  comp.getRange(2, 6, comp.getMaxRows() - 1, 1).setNumberFormat('@');
  var mail = dataSheet_(OPS.emails, MAIL_COLS, [60, 160, 110, 220, 200, 320, 200, 120, 180, 520]);
  mail.getRange(2, 2, mail.getMaxRows() - 1, 1).setNumberFormat(DATE_FMT);
  var runs = dataSheet_(OPS.runs, RUN_COLS, [170, 110, 90, 90, 80, 90, 80, 70]);
  runs.getRange(2, 1, runs.getMaxRows() - 1, 1).setNumberFormat(DATE_FMT);
  return seeded;
}

function taskRow_(t) {
  var p = t.anchor.split('-').map(Number);
  return [t.id, t.name, t.assignee, '', t.freqDays, t.proof === 'ticket' ? 'Ticket ID' : 'Update (WhatsApp)', t.cutoff, t.leadDays,
    new Date(p[0], p[1] - 1, p[2]), t.active, t.expected];
}

function restoreDemoTasks_() {
  var sh = sheet_(OPS.tasks);
  var probe = { settings: { workingDays: readSettings_().settings.workingDays } };
  var today = E.nextWorking(probe, E.ymd(Date.now()));
  var demo = OpsSeed.seed(today, Date.now()).tasks;
  var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  demo.forEach(function (t) {
    var row = taskRow_(t);
    var i = ids.indexOf(t.id);
    if (i >= 0) {
      sh.getRange(i + 2, 9).setValue(row[8]);
      sh.getRange(i + 2, 10).setValue(true);
    } else {
      var r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, TASK_COLS.length).setValues([row]);
      sh.getRange(r, 10).insertCheckboxes().setValue(true);
    }
  });
}

function dataSheet_(name, headers, widths) {
  var sh = sheet_(name);
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setBackground(COL.ink).setFontColor(COL.white).setFontWeight('bold').setFontFamily(FONT);
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 30);
  (widths || []).forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setFontFamily(FONT).setVerticalAlignment('middle');
  return sh;
}

function orderSheets_() {
  var ss = SpreadsheetApp.getActive();
  var emps = ss.getSheets().map(function (s) { return s.getName(); }).filter(function (n) { return n.indexOf(EMP_PREFIX) === 0; }).sort();
  var order = [OPS.start, OPS.guide, OPS.manager].concat(emps, [OPS.tasks, OPS.employees, OPS.settings, OPS.cycles, OPS.completions, OPS.emails, OPS.runs, OPS.tests]);
  var pos = 1;
  order.forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (!sh) return;
    ss.setActiveSheet(sh);
    ss.moveActiveSheet(pos++);
  });
  ['Sheet1', 'Sheet 1'].forEach(function (n) {
    var sh = ss.getSheetByName(n);
    if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
}

/* ============================================================= helpers == */

function sheet_(name) { var ss = SpreadsheetApp.getActive(); return ss.getSheetByName(name) || ss.insertSheet(name, ss.getSheets().length); }
/**
 * Data rows (below the header) padded/cut to ncol. One read per sheet; display values only when asked.
 * opt.maxCol limits the columns fetched (e.g. skip long email bodies) at the cost of one getLastRow read.
 */
function dataRows_(name, ncol, opt) {
  opt = opt || {};
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) return { values: [], display: [] };
  var rg;
  if (opt.maxCol) {
    var last = sh.getLastRow();
    if (last < 2) return { values: [], display: [] };
    rg = sh.getRange(2, 1, last - 1, opt.maxCol);
  } else {
    rg = sh.getDataRange();
  }
  var fit = function (rows) {
    return rows.map(function (r) { r = r.slice(0, ncol); while (r.length < ncol) r.push(''); return r; });
  };
  var v = rg.getValues(), d = opt.display ? rg.getDisplayValues() : null;
  if (!opt.maxCol) { v = v.slice(1); if (d) d = d.slice(1); }
  return { values: fit(v), display: d ? fit(d) : [] };
}
function clearData_(sh) { if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getMaxColumns()).clearContent().setBackground(null).setFontColor(null); }
function ensureRows_(sh, n) { var m = sh.getMaxRows(); if (m < n) sh.insertRowsAfter(m, n - m); }
function appendRows_(name, rows) {
  if (!rows.length) return;
  var sh = sheet_(name);
  var start = sh.getLastRow() + 1;
  ensureRows_(sh, start + rows.length);
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}
function withLock_(fn) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('Another update is running — try again in a moment.');
  try { return fn(); } finally { lock.releaseLock(); }
}
function toast_(msg) { SpreadsheetApp.getActive().toast(msg, 'Recurring Ops', 6); }
/** Runs fn(ui) when a UI is available (menu/editor); returns fallback when run from a trigger. */
function ui_(fn, fallback) { try { return fn(SpreadsheetApp.getUi()); } catch (err) { return fallback; } }
function editorEmail_(e) {
  try { if (e && e.user && e.user.getEmail()) return e.user.getEmail(); } catch (err) { /* ignore */ }
  try { return Session.getActiveUser().getEmail() || ''; } catch (err) { return ''; }
}
function taskOf_(state, cycleId) {
  var c = state.cycles.filter(function (x) { return x.id === cycleId; })[0];
  var t = c && state.tasks.filter(function (x) { return x.id === c.taskId; })[0];
  return t ? t.name : 'Task';
}
function ms_(v) { if (v instanceof Date) return v.getTime(); if (v === '' || v == null) return null; var n = Number(v); return isFinite(n) && n > 0 ? n : null; }
function d_(ms) { return ms ? new Date(ms) : ''; }
function str_(v) { return v == null ? '' : String(v); }
function txt_(v) { if (v == null) return ''; var s = String(v); return /^[=]/.test(s) ? "'" + s : s; }
function list_(v) { return String(v || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean); }
function ymdOf_(v, display) {
  if (v instanceof Date) return E.ymd(v.getTime());
  var s = String(display || v || '').trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : s;
}
function hhmm_(v, display) {
  var s = typeof v === 'string' ? v : String(display || '');
  var m = s.match(/(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
function freqLabel_(n) { return n === 1 ? 'Daily' : 'Every ' + n + ' days'; }
function dayLabel_(ymdStr, now) {
  var diff = Math.round((E.dateAt(ymdStr) - E.dateAt(E.ymd(now))) / E.DAY);
  if (diff === 0) return 'Today';
  if (diff === 1) return 'Tomorrow';
  if (diff === -1) return 'Yesterday';
  var d = new Date(E.dateAt(ymdStr));
  return DAY_NAMES[d.getDay()] + ' ' + d.getDate() + ' ' + ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][d.getMonth()];
}
function dtLabel_(ms, now) {
  if (!ms) return '—';
  var d = new Date(ms);
  return dayLabel_(E.ymd(ms), now) + ', ' + ('0' + d.getHours()).slice(-2) + ':' + ('0' + d.getMinutes()).slice(-2);
}
function clockLabel_(now) {
  var off = offset_();
  return (Math.abs(off) > 60000 ? '🕒 Demo clock: ' : '🕒 ') + E.fmt(now) + (Math.abs(off) > 60000 ? ' (Recurring Ops → Demo clock → Back to real time)' : '');
}
