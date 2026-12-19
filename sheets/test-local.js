'use strict';
/**
 * Runs sheets/dist/RecurringOps.gs against an in-memory mock of the Apps Script
 * services (SpreadsheetApp, ScriptApp, MailApp, …) and drives the real user
 * flows: setup, employee completion via ticking Done, manager acknowledgement,
 * demo clock, alerts/escalations, duplicate protection, real-email mode, tests.
 *
 *   node sheets/build.js && node sheets/test-local.js
 *
 * The mock is strict about range dimensions (like Sheets) and emulates
 * auto-conversion of text that looks like dates/numbers unless the cell is
 * formatted as plain text, so formatting mistakes show up here.
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');

/* ------------------------------------------------------------ mock -- */
const CALLS = { n: 0, reads: 0 };
const READS = /^get(Values|DisplayValues|Value|LastRow|LastColumn|MaxRows|MaxColumns)$/;
function chain(target = {}) {
  const p = new Proxy(target, {
    get(t, k) {
      if (typeof k === 'string' && typeof t[k] === 'function' && !k.startsWith('_')) {
        return (...a) => {
          CALLS.n++;
          if (READS.test(k)) {
            CALLS.reads++;
            if (CALLS.trace) CALLS.trace.push(`${k} < ${(new Error().stack.split('\n')[2].match(/at (\S+)/) || [])[1]}`);
          }
          return t[k](...a);
        };
      }
      if (k in t) return t[k];
      if (k !== 'then' && typeof k !== 'symbol') CALLS.n++;
      if (k === 'then' || typeof k === 'symbol') return undefined;
      return () => p;
    },
  });
  return p;
}

function makeSpreadsheet(nowRef) {
  const sheets = [];
  let nextId = 100;
  const toasts = [];
  const ss = chain({
    toasts,
    getSheetByName: (n) => sheets.find((s) => s.getName() === n) || null,
    insertSheet: (n) => { const s = makeSheet(n, nextId++); sheets.push(s); return s; },
    getSheets: () => sheets.slice(),
    getUrl: () => 'https://docs.google.com/spreadsheets/d/TEST/edit',
    toast: (m) => { toasts.push(m); },
    setActiveSheet: (s) => { ss._active = s; return s; },
    moveActiveSheet: (pos) => { const i = sheets.indexOf(ss._active); sheets.splice(i, 1); sheets.splice(pos - 1, 0, ss._active); },
    deleteSheet: (s) => { sheets.splice(sheets.indexOf(s), 1); },
  });
  sheets.push(makeSheet('Sheet1', nextId++));
  return ss;
}

function autoConvert(v, fmt) {
  if (typeof v !== 'string' || fmt === '@' || v.startsWith('=') || v.startsWith("'")) {
    return typeof v === 'string' && v.startsWith("'") ? v.slice(1) : v;
  }
  if (/^\d{4}-\d{2}-\d{2}$/.test(v)) { const [y, m, d] = v.split('-').map(Number); return new Date(y, m - 1, d); }
  if (/^\d{1,2}:\d{2}$/.test(v)) { const [h, m] = v.split(':').map(Number); return new Date(1899, 11, 30, h, m); }
  if (/^-?\d+(\.\d+)?$/.test(v)) return Number(v);
  return v;
}
function display(v) {
  if (v instanceof Date) {
    const p = (n) => String(n).padStart(2, '0');
    return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())} ${p(v.getHours())}:${p(v.getMinutes())}`;
  }
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return v == null ? '' : String(v);
}

function makeSheet(name, id) {
  const cells = new Map();
  const fmts = new Map();
  const checks = new Set();
  let maxRows = 1000, maxCols = 26;
  const key = (r, c) => `${r},${c}`;
  const lastRC = (i) => { let m = 0; for (const [k, v] of cells) if (v !== '' && v != null) m = Math.max(m, Number(k.split(',')[i])); return m; };
  const sh = chain({
    _cells: cells, _checks: checks,
    getName: () => name,
    getSheetId: () => id,
    getMaxRows: () => maxRows,
    getMaxColumns: () => maxCols,
    getLastRow: () => lastRC(0),
    getLastColumn: () => lastRC(1),
    insertRowsAfter(a, n) { maxRows += n; return sh; },
    insertColumnsAfter(a, n) { maxCols += n; return sh; },
    clear() { cells.clear(); fmts.clear(); return sh; },
    getDataRange() { return range(1, 1, Math.max(1, lastRC(0)), Math.max(1, lastRC(1))); },
    getRange(a, b, c, d) {
      if (typeof a === 'string') return range(2, 1, maxRows - 1, 1);
      if (c === undefined) c = 1;
      if (d === undefined) d = 1;
      if (!(a >= 1 && b >= 1 && c >= 1 && d >= 1)) throw new Error(`[${name}] invalid range ${a},${b},${c},${d}`);
      if (a + c - 1 > maxRows || b + d - 1 > maxCols) throw new Error(`[${name}] range ${a},${b},${c},${d} outside ${maxRows}x${maxCols}`);
      return range(a, b, c, d);
    },
  });
  function range(r, c, nr, nc) {
    const each = (fn) => { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) fn(r + i, c + j, i, j); };
    const dims = (v, what) => {
      if (!Array.isArray(v) || v.length !== nr || v.some((row) => !Array.isArray(row) || row.length !== nc)) {
        throw new Error(`[${name}] ${what}: data ${v.length}x${(v[0] || []).length} does not match range ${nr}x${nc}`);
      }
    };
    const values = () => { const out = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const v = cells.get(key(r + i, c + j)); row.push(v === undefined ? '' : v); } out.push(row); } return out; };
    const rg = chain({
      getRow: () => r, getColumn: () => c, getNumRows: () => nr, getNumColumns: () => nc, getSheet: () => sh,
      getValues() { return values(); },
      _unused() { const out = []; for (let i = 0; i < nr; i++) { const row = []; for (let j = 0; j < nc; j++) { const v = cells.get(key(r + i, c + j)); row.push(v === undefined ? '' : v); } out.push(row); } return out; },
      getDisplayValues() { return values().map((row) => row.map(display)); },
      getValue() { const v = cells.get(key(r, c)); return v === undefined ? '' : v; },
      setValues(v) { dims(v, 'setValues'); each((R, C, i, j) => cells.set(key(R, C), autoConvert(v[i][j], fmts.get(key(R, C))))); return rg; },
      setFormulas(v) { dims(v, 'setFormulas'); each((R, C, i, j) => cells.set(key(R, C), v[i][j])); return rg; },
      setValue(v) { each((R, C) => cells.set(key(R, C), autoConvert(v, fmts.get(key(R, C))))); return rg; },
      setNumberFormat(f) { each((R, C) => fmts.set(key(R, C), f)); return rg; },
      insertCheckboxes() { each((R, C) => { checks.add(key(R, C)); const v = cells.get(key(R, C)); if (v === undefined || v === '') cells.set(key(R, C), false); }); return rg; },
      clearContent() { each((R, C) => cells.delete(key(R, C))); return rg; },
      clearDataValidations() { each((R, C) => checks.delete(key(R, C))); return rg; },
      setBackgrounds(v) { dims(v, 'setBackgrounds'); return rg; },
      setFontColors(v) { dims(v, 'setFontColors'); return rg; },
      setFontWeights(v) { dims(v, 'setFontWeights'); return rg; },
      setFontSizes(v) { dims(v, 'setFontSizes'); return rg; },
    });
    return rg;
  }
  return sh;
}

function makeContext(fixedNow) {
  const props = new Map();
  const triggers = [];
  const mails = [];
  const ss = makeSpreadsheet();
  const ui = chain({
    createMenu: () => chain(),
    alert: () => 'YES',
    ButtonSet: { OK: 'OK', YES_NO: 'YES_NO' },
    Button: { YES: 'YES', NO: 'NO' },
  });
  const ctx = {
    console,
    SpreadsheetApp: { flush: () => { CALLS.n++; CALLS.reads++; }, getActive: () => ss, getUi: () => ui, newDataValidation: () => chain({ build: () => ({}) }), BorderStyle: { SOLID: 'SOLID' } },
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => (props.has(k) ? props.get(k) : null), setProperty: (k, v) => { props.set(k, String(v)); } }) },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, waitLock() {}, releaseLock() {} }) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => chain({ create: () => { const t = { getHandlerFunction: () => fn }; triggers.push(t); return t; } }),
    },
    MailApp: { sendEmail: (o) => { mails.push(o); } },
    Session: { getScriptTimeZone: () => 'Asia/Kolkata', getActiveUser: () => ({ getEmail: () => 'owner@test.dev' }), getEffectiveUser: () => ({ getEmail: () => 'owner@test.dev' }) },
  };
  // Same realm as this file so Date objects compare with instanceof, like in Apps Script.
  Object.assign(globalThis, ctx);
  Date.now = () => fixedNow;
  vm.runInThisContext(fs.readFileSync(path.join(__dirname, 'dist', 'RecurringOps.gs'), 'utf8'), { filename: 'RecurringOps.gs' });
  return { ctx: globalThis, ss, props, triggers, mails };
}

/* ----------------------------------------------------------- driver -- */
let failures = 0, passes = 0;
function check(cond, msg) {
  if (cond) { passes++; console.log(`  ✓ ${msg}`); } else { failures++; console.log(`  ✗ ${msg}`); }
}
function section(t) { console.log(`\n${t}`); }

// Real wall-clock: Thu 26 Nov 2026, 20:00 local (past cutoff — the demo clock must still start at 09:00).
const REAL = new Date(2026, 10, 26, 20, 0).getTime();
const T = makeContext(REAL);
const G = T.ctx;
const sheet = (n) => T.ss.getSheetByName(n);
const rows = (n) => { const s = sheet(n); return s.getLastRow() ? s.getRange(1, 1, s.getLastRow(), Math.max(1, s.getLastColumn())).getValues() : []; };
const dataRows = (n) => rows(n).slice(1);
const findRow = (n, pred) => rows(n).findIndex(pred) + 1;
const tick = (sheetName, row, col) => {
  const s = sheet(sheetName);
  s.getRange(row, col).setValue(true);
  G.handleEdit({ range: s.getRange(row, col), value: 'TRUE', user: { getEmail: () => 'employee@test.dev' } });
};
const mailRows = () => dataRows('Email Log');
const cycle = (id) => dataRows('Cycles').find((r) => r[0] === id);

section('Setup');
G.onOpen();
G.setup();
const names = T.ss.getSheets().map((s) => s.getName());
console.log('  tabs:', names.join(' | '));
check(['How it works', 'Manager', 'My Tasks · A', 'My Tasks · B', 'My Tasks · C', 'My Tasks · D', 'Task Master', 'Employees', 'Settings', 'Cycles', 'Completions', 'Email Log', 'Run Log'].every((n) => names.includes(n)), 'all sheets created');
check(!names.includes('Sheet1'), 'empty default Sheet1 removed');
check(T.triggers.map((t) => t.getHandlerFunction()).sort().join() === 'handleEdit,scheduledRun', 'scheduledRun + handleEdit triggers installed');
const now0 = REAL + Number(T.props.get('CLOCK_OFFSET_MS'));
check(new Date(now0).getHours() === 9 && new Date(now0).getMinutes() === 0, 'demo clock starts at 09:00 today');
check(dataRows('Cycles').length === 4, `4 cycles generated (${dataRows('Cycles').length})`);
const t1row = dataRows('Task Master')[0];
check(t1row[6] === '18:00' && t1row[8] instanceof Date, 'Task Master keeps cutoff as text and first-due as a date');

section('Setup is idempotent');
G.setup();
check(dataRows('Cycles').length === 4 && dataRows('Task Master').length === 4 && T.triggers.length === 2, 're-running setup: no duplicate cycles, tasks or triggers');

section('Employee B completes Portal Task A with a Ticket ID (single point)');
let rB = findRow('My Tasks · B', (r) => String(r[9]).startsWith('T2@'));
check(rB > 0, 'Portal Task A listed on B’s tab with hidden cycle id');
const cidB = rows('My Tasks · B')[rB - 1][9];
sheet('My Tasks · B').getRange(rB, 6).setValue('00123');
const before = { ...CALLS }; CALLS.trace = [];
tick('My Tasks · B', rB, 8);
CALLS.trace = null;
console.log(`  · one Done tick = ${CALLS.n - before.n} Sheets API calls, ${CALLS.reads - before.reads} reads (each read forces a round-trip)`);
let c = cycle(cidB);
check(c && c[12] === 'B' && c[14] === '00123' && c[13] instanceof Date, `cycle closed by B with ticket “00123” (leading zeros kept): ${c && c[14]}`);
check(dataRows('Cycles').some((r) => r[1] === 'T2' && r[10] === 'Upcoming'), 'next 7-day cycle created automatically');
check(dataRows('Completions').length === 1 && dataRows('Completions')[0][9] === 'employee@test.dev', 'one Completions row, editor account captured');
check(findRow('My Tasks · B', (r) => r[9] === cidB) === 0, 'task left B’s pending list');
check(T.ss.toasts.some((m) => /Portal Task A completed/.test(m)), 'toast confirms completion');

section('Validation on the same tab');
let rD = findRow('My Tasks · D', (r) => String(r[9]).startsWith('T4@'));
sheet('My Tasks · D').getRange(rD, 6).setValue('00123');
tick('My Tasks · D', rD, 8);
let rowD = rows('My Tasks · D')[rD - 1];
check(rowD[7] === false && /already used/.test(rowD[8]), `reused ticket rejected, Done unticked: ${rowD[8]}`);
check(dataRows('Completions').length === 1, 'no completion stored');
sheet('My Tasks · D').getRange(rD, 6).setValue('');
tick('My Tasks · D', rD, 8);
check(/Enter the Ticket ID/.test(rows('My Tasks · D')[rD - 1][8]), 'blank ticket rejected');

section('Employee A — daily update (no ticket)');
let rA = findRow('My Tasks · A', (r) => String(r[9]).startsWith('T1@'));
check(/wa\.me/.test(rows('My Tasks · A')[rA - 1][6]), 'WhatsApp share link formula next to the update cell');
sheet('My Tasks · A').getRange(rA, 6).setValue('Dispatched 42 orders; 2 escalations closed.');
G.menuRefresh(); // re-render must keep typed-but-unsubmitted text
rA = findRow('My Tasks · A', (r) => String(r[9]).startsWith('T1@'));
check(rows('My Tasks · A')[rA - 1][5] === 'Dispatched 42 orders; 2 escalations closed.', 'typed text survives a refresh before ticking Done');
tick('My Tasks · A', rA, 8);
c = dataRows('Cycles').find((r) => r[1] === 'T1' && r[13] instanceof Date);
check(c && c[15].startsWith('Dispatched') && c[16] === 'check-in', 'daily cycle closed with the posted text as proof');

section('Demo clock → reminders, same-day alert, escalation');
const seen = [];
for (let i = 0; i < 12; i++) {
  G.menuNextEvent();
  seen.push(T.ss.toasts[T.ss.toasts.length - 1]);
  if (mailRows().some((r) => r[2] === 'escalation')) break;
}
console.log('  ' + seen.join('\n  '));
const alert = mailRows().find((r) => r[2] === 'manager-alert');
check(alert && alert[3] === 'manager@example.com' && alert[7] === 'Simulated', 'manager alert logged (Simulated delivery)');
check(alert && /Employee D/.test(alert[9]) && /#gid=\d+/.test(alert[9]), 'alert names the employee and links to the Manager tab');
const alertTime = alert && alert[1];
check(alertTime instanceof Date && alertTime.getHours() === 18 && alertTime.getMinutes() === 30, `alert at 18:30 same day (${alertTime})`);
const esc = mailRows().find((r) => r[2] === 'escalation');
check(esc && /leadership@example.com/.test(esc[3]) && esc[1].getHours() === 22 && esc[1].getMinutes() === 30, 'escalated to leadership at 22:30 (no ack in 4h)');

section('Manager acknowledges on the Manager tab');
const M = 'Manager';
let rM = findRow(M, (r) => r[11] && r[8] === false);
check(rM > 0, 'Needs-attention row with Acknowledge checkbox');
const cidM = rows(M)[rM - 1][11];
tick(M, rM, 9);
check(/Pick the action/.test(rows(M)[rM - 1][9]) && rows(M)[rM - 1][8] === false, 'ack without choosing an action is rejected');
sheet(M).getRange(rM, 7).setValue('Followed up with employee');
sheet(M).getRange(rM, 8).setValue('Will post tonight');
tick(M, rM, 9);
c = cycle(cidM);
check(c && c[19] instanceof Date && c[21] === 'Followed up with employee' && c[22] === 'Will post tonight', 'acknowledgement stored with time, action and note');
check(rows(M).some((r) => /^Acknowledged /.test(String(r[4])) && r[1]), 'alert log shows the review');

section('No duplicates');
const n0 = mailRows().length, c0 = dataRows('Cycles').length;
G.menuRun(); G.menuRun(); G.scheduledRun(); G.scheduledRun();
check(mailRows().length === n0 && dataRows('Cycles').length === c0, `4 more runs: emails ${n0}→${mailRows().length}, cycles ${c0}→${dataRows('Cycles').length}`);
check(/nothing new/.test(T.ss.toasts.filter((m) => /Automation ran/.test(m)).pop()), 'menu run reports “nothing new”');
const keys = mailRows().map((r) => r[8]).filter(Boolean);
check(new Set(keys).size === keys.length, 'reminder dedup keys unique');

section('Late completion → one resolved notice');
rD = findRow('My Tasks · D', (r) => r[9] === cidM) || findRow('My Tasks · D', (r) => String(r[9]).startsWith('T4@'));
const cidLate = rows('My Tasks · D')[rD - 1][9];
sheet('My Tasks · D').getRange(rD, 6).setValue('PRT-3001');
tick('My Tasks · D', rD, 8);
check(cycle(cidLate)[10] === 'Done late', 'completed late after escalation');
G.menuRun(); G.menuRun();
check(mailRows().filter((r) => r[2] === 'resolved' && r[6].includes(cidLate)).length === 1, 'exactly one “resolved” email');
check(rows(M).some((r) => r[0] && /^Completed late/.test(String(r[5]))), 'alert log: completed after alert');

section('Real email mode');
const setRows = rows('Settings');
const setVal = (k, v) => sheet('Settings').getRange(setRows.findIndex((r) => r[0] === k) + 1, 2).setValue(v);
setVal('Email delivery', 'Send');
setVal('Manager email', 'boss@test.dev');
setVal('Leadership emails', 'ceo@test.dev, coo@test.dev');
G.menuPlusDay();
const sent = mailRows().filter((r) => r[7] === 'Sent');
const skipped = mailRows().filter((r) => /Skipped/.test(r[7]));
check(T.mails.length > 0 && sent.length === T.mails.length, `MailApp.sendEmail called for real addresses (${T.mails.length})`);
check(T.mails.some((m) => m.to === 'boss@test.dev'), 'manager alert sent to the configured manager');
check(skipped.length > 0, 'example.com recipients are skipped, not sent');

section('Task Master edits');
const tm = sheet('Task Master');
const nr = tm.getLastRow() + 1;
tm.getRange(nr, 2, 1, 10).setValues([['Vendor report', '', 'B', 7, 'Ticket ID', '17:00', 1, G.E.ymd(REAL + Number(T.props.get('CLOCK_OFFSET_MS'))), true, 'Upload weekly vendor sheet']]);
tm.getRange(nr, 8).setValue(1);
tm.getRange(nr, 3).setValue('B');
G.menuRefresh();
check(rows('Task Master')[nr - 1][0] === 'T5', `new row got id ${rows('Task Master')[nr - 1][0]}`);
check(dataRows('Cycles').some((r) => r[1] === 'T5'), 'new task generates its first cycle');
tm.getRange(nr, 3).setValue('Z');
G.menuRefresh();
check(rows(M).some((r) => /⚠ .*T5/.test(String(r[0]))), 'bad assignee shows a warning on the Manager tab');
tm.getRange(nr, 3).setValue('B');

section('Task Master edits apply immediately (no 15-min wait)');
const editTM = (col, value) => { tm.getRange(nr, col).setValue(value); G.handleEdit({ range: tm.getRange(nr, col), value }); };
const t5open = () => dataRows('Cycles').find((r) => r[1] === 'T5' && !(r[13] instanceof Date));
editTM(3, 'C');
check(t5open() && t5open()[3] === 'C', `reassign B → C: open T5 cycle now belongs to ${t5open() && t5open()[3]}`);
check(findRow('My Tasks · C', (r) => String(r[9]).startsWith('T5@')) > 0 || dataRows('Cycles').find((r) => r[1] === 'T5')[10] === 'Upcoming',
  'T5 shows on Employee C (or is upcoming there)');
check(findRow('My Tasks · B', (r) => String(r[9]).startsWith('T5@')) === 0, 'T5 no longer on Employee B’s tab');
editTM(7, '13:00');
const dl = t5open()[9];
check(dl instanceof Date && dl.getHours() === 13, `cutoff change moves the open cycle’s deadline to ${dl && dl.getHours()}:00`);
const tmRows = dataRows('Task Master').length;
tm.getRange(tmRows + 2, 2, 1, 10).setValues([['Fresh daily task', 'C', '', 1, 'Ticket ID', '18:00', 0, G.E.ymd(REAL + Number(T.props.get('CLOCK_OFFSET_MS'))), true, 'x']]);
G.handleEdit({ range: tm.getRange(tmRows + 2, 2, 1, 10), value: undefined });
check(dataRows('Cycles').some((r) => r[2] === 'Fresh daily task'), 'pasting a new task row creates its cycle immediately');
editTM(3, 'B'); editTM(7, '17:00');

section('Every assigned task reaches its employee page');
const todayStr = G.E.ymd(REAL + Number(T.props.get('CLOCK_OFFSET_MS')));
const addTask = (vals) => {
  const r = dataRows('Task Master').length + 2;
  tm.getRange(r, 2, 1, 10).setValues([vals]);
  G.handleEdit({ range: tm.getRange(r, 2, 1, 10), value: undefined });
  return r;
};
const statusOf = (r) => String(rows('Task Master')[r - 1][11] || '');
const pastWeekly = addTask(['Backdated weekly', 'D', '', 7, 'Ticket ID', '18:00', 1, G.E.addDays(todayStr, -30), true, 'x']);
const pastId = rows('Task Master')[pastWeekly - 1][0];
const pastCycles = dataRows('Cycles').filter((r) => r[1] === pastId);
check(pastCycles.filter((r) => r[10] !== 'Upcoming').length <= 1,
  `first due date 30 days ago → ${pastCycles.length} cycle(s), no backlog of overdue copies`);
const blank = addTask(['No employee yet', '', '', 7, 'Ticket ID', '18:00', 1, todayStr, true, 'x']);
check(/⚠ Not shown to anyone: pick an employee/.test(statusOf(blank)), `missing employee is flagged in column L: “${statusOf(blank)}”`);
check(T.ss.toasts.slice(-1)[0].startsWith('⚠'), 'toast warns straight away');
tm.getRange(blank, 3).setValue('A'); G.handleEdit({ range: tm.getRange(blank, 3), value: 'A' });
check(/^✓ My Tasks · A/.test(statusOf(blank)), `after picking employee A: “${statusOf(blank)}”`);
tm.getRange(blank, 10).setValue(false); G.handleEdit({ range: tm.getRange(blank, 10), value: 'FALSE' });
check(/^⏸ Paused/.test(statusOf(blank)), 'unticking Active shows “Paused” instead of silently hiding it');
tm.getRange(blank, 10).setValue(true); G.handleEdit({ range: tm.getRange(blank, 10), value: 'TRUE' });
G.menuRefresh();
const tmAll = rows('Task Master').slice(1).filter((r) => r[0]);
let ok = 0;
for (const r of tmAll) {
  const id = r[0], emp = r[2], st = String(r[11] || '');
  const live = dataRows('Cycles').filter((c) => c[1] === id && !(c[13] instanceof Date));
  const onPage = live.some((c) => c[3] === emp && (c[10] === 'Upcoming' || findRow(`My Tasks · ${emp}`, (x) => x[9] === c[0]) > 0));
  if (st.startsWith('✓') && onPage) ok++;
  else console.log('    ✗', id, emp, st);
}
check(ok === tmAll.length, `all ${tmAll.length} tasks in Task Master are on their employee’s page (${ok}/${tmAll.length})`);
check(/every task is on its employee page/.test(T.ss.toasts.slice(-1)[0]), `refresh toast: “${T.ss.toasts.slice(-1)[0]}”`);

section('Adding an employee by hand');
const empSh = sheet('Employees');
const er = empSh.getLastRow() + 1;
empSh.getRange(er, 1, 1, 3).setValues([['E', 'Employee E', 'someone+e@gmail.com']]);
G.handleEdit({ range: empSh.getRange(er, 1, 1, 3), value: undefined });
check(!!T.ss.getSheetByName('My Tasks · E'), 'new row on Employees → “My Tasks · E” tab is created automatically');
const eTask = addTask(['Task for E', 'E', '', 7, 'Ticket ID', '18:00', 1, todayStr, true, 'x']);
check(/^✓ My Tasks · E/.test(statusOf(eTask)), `task assigned to E shows on its page: “${statusOf(eTask)}”`);
check(rows(M).some((r) => r[0] === 'Employee E'), 'Employee E appears in the Manager team table');

section('Manager away + leadership ownership (Settings and Manager tab)');
const setRowsNow = rows('Settings');
const setSetting = (k, v) => {
  const rr = setRowsNow.findIndex((r) => r[0] === k) + 1;
  assertTrue(rr > 0, `Settings has a “${k}” row`);
  sheet('Settings').getRange(rr, 2).setValue(v);
  G.handleEdit({ range: sheet('Settings').getRange(rr, 2), value: v });
};
function assertTrue(c, m) { if (!c) throw new Error(m); }
check(setRowsNow.some((r) => r[0] === 'Manager away until') && setRowsNow.some((r) => r[0] === 'Leadership ack window (h)'), 'Settings tab has the three new rows');
// fresh, clean day so the checks are about this feature only
G.menuReset();
const escBefore = mailRows().filter((r) => r[2] === 'escalation').length;
const nowMs = () => REAL + Number(T.props.get('CLOCK_OFFSET_MS'));
setSetting('Manager away until', G.E.addDays(G.E.ymd(nowMs()), 2));
setSetting('Cover contact', 'deputy@test.dev');
check(rows(M).some((r) => /Manager away until/.test(String(r[0]))), 'Manager tab shows the “manager away” banner');
for (let i = 0; i < 12; i++) { G.menuNextEvent(); if (mailRows().some((r) => r[2] === 'escalation')) break; }
const away = mailRows().find((r) => r[2] === 'escalation');
check(away && /manager away/i.test(away[5]) && /deputy@test\.dev/.test(away[3]) && mailRows().filter((r) => r[2] === 'manager-alert').length === 0,
  'away: first alert goes straight to leadership + cover contact, no manager alert');
check(away && away[1].getHours() === 18 && away[1].getMinutes() === 30, 'away: sent at 18:30 (the 4 h wait is skipped)');
const ownRow = findRow(M, (r) => r[11] && r[10] === false);
check(ownRow > 0, 'escalated row shows a “Take ownership” checkbox');
const ownCid = rows(M)[ownRow - 1][11];
tick(M, ownRow, 11);
const oc = cycle(ownCid);
check(oc && oc[27] instanceof Date && /@/.test(String(oc[28])), `ownership stored with time and the Google account: “${oc && oc[28]}”`);
check(rows(M).some((r) => /^👤/.test(String(r[10]))), 'Manager tab now shows who owns it');
tick(M, ownRow, 11);
const ownedAt1 = String(cycle(ownCid)[27]);
tick(M, ownRow, 11);
check(String(cycle(ownCid)[27]) === ownedAt1, 'a second tick changes nothing (still one owner, same time)');
const emailsBefore = mailRows().length;
G.menuRun(); G.menuRun();
check(mailRows().length === emailsBefore, 'repeat runs: no extra emails');
setSetting('Manager away until', '');
check(!rows(M).some((r) => /Manager away until/.test(String(r[0]))), 'clearing the date removes the banner');
setSetting('Manager away until', 'next week');
check(rows(M).some((r) => /Manager away until/.test(String(r[0])) && /⚠/.test(String(r[0]))), 'an invalid away date is flagged, not silently ignored');
setSetting('Manager away until', '');

section('Test cases tab');
G.menuTests();
const tr = rows('Tests');
check(/^10\/10 passed/.test(tr[1][0]), `Tests tab: ${tr[1][0].slice(0, 40)}…`);

section('Reset demo + back to real time');
G.menuReset();
check(dataRows('Cycles').length >= 4 && dataRows('Completions').length === 0, 'reset cleared history and regenerated cycles');
check(new Date(REAL + Number(T.props.get('CLOCK_OFFSET_MS'))).getHours() === 9, 'clock back at 09:00');
G.menuRealTime();
check(Number(T.props.get('CLOCK_OFFSET_MS')) === 0, 'back to real time (offset 0)');
check(mailRows().some((r) => r[2] === 'manager-alert'), 'catching up to 20:00 real time produced the 18:30 alert');

section('Showcase data');
setSetting('Email delivery', 'Send');
const sentBefore = T.mails.length;
G.menuShowcase();
const cyc = dataRows('Cycles');
const count = (st, sg) => cyc.filter((r) => r[10] === st && (sg === undefined || r[11] === sg)).length;
check(count('Due') >= 2, `due: ${count('Due')}`);
check(count('Overdue', 'Manager alerted') >= 2, `overdue, awaiting ack: ${count('Overdue', 'Manager alerted')}`);
check(count('Overdue', 'Acknowledged') >= 2, `acknowledged: ${count('Overdue', 'Acknowledged')}`);
check(count('Overdue', 'Escalated') >= 2, `escalated: ${count('Overdue', 'Escalated')}`);
check(count('Overdue', 'Leadership owns it') >= 2, `owned by leadership: ${count('Overdue', 'Leadership owns it')}`);
check(count('Done') >= 2 && count('Done late', 'Resolved') >= 2 && count('Upcoming') >= 2, 'done, done late (resolved) and upcoming all ≥ 2');
const kinds = ['reminder', 'manager-alert', 'escalation', 'escalation-reminder', 'resolved'];
check(kinds.every((k) => mailRows().some((r) => r[2] === k)), 'Email Log has every email type');
check(mailRows().every((r) => r[7] === 'Demo history (not sent)') && T.mails.length === sentBefore, 'history emails are logged, none actually sent');
check(mailRows().every((r) => /^owner\+(a|b|c|d|manager|leadership)@test\.dev/.test(r[3])), 'every email goes to the owner’s address (plus-tags)');
check(dataRows('Completions').length >= 8 && dataRows('Run Log').length >= 10, 'Completions and Run Log filled');
['A', 'B', 'C', 'D'].forEach((id) => {
  const r = rows('My Tasks · ' + id).map((x) => String(x[0]));
  const at = (h) => r.findIndex((x) => x === h);
  const iUp = at('Coming up'), iDone = at('Recently completed');
  const pending = r.slice(5, iUp).filter((x) => x && x !== 'Task' && !/^Nothing/.test(x)).length;
  const up = r.slice(iUp + 2, iDone).filter((x) => x && !/^No /.test(x)).length;
  const done = r.slice(iDone + 2).filter((x) => x && !/^No /.test(x)).length;
  check(pending >= 1 && up >= 1 && done >= 2, `My Tasks · ${id}: ${pending} pending, ${up} coming up, ${done} completed`);
});
check(rows(M).some((r) => /^👤/.test(String(r[10]))) && rows(M).filter((r) => /Acknowledged/.test(String(r[4]))).length >= 2, 'Manager tab shows owners and acknowledgements');
setSetting('Email delivery', 'Simulate');

section('One-click demo for visitors');
setSetting('Email delivery', 'Send');
G.menuStartDemo();
check(T.ss.getSheets()[0].getName() === 'Start here', 'Start here is the first tab');
check(dataRows('Settings').find((r) => r[0] === 'Email delivery')[1] === 'Simulate', 'email sending is switched off');
check(!T.ss.getSheets().some((s) => rows(s.getName()).some((r) => r.some((v) => /@(?!example\.com)[\w.-]+\.\w+/.test(String(v))))), 'only @example.com addresses anywhere in the Sheet');
check(T.triggers.length === 2, 'triggers installed once');
const tourA = findRow('My Tasks · A', (r) => r[0] === 'Daily Operations Update' && r[9]);
sheet('My Tasks · A').getRange(tourA, 6).setValue('Tour update');
tick('My Tasks · A', tourA, 8);
check(dataRows('Completions').some((r) => r[6] === 'Tour update'), 'tour step 3: A’s update is recorded');
const payRow = () => findRow('My Tasks · D', (r) => r[0] === 'Payment Reconciliation' && String(r[9]).startsWith('T7@'));
sheet('My Tasks · D').getRange(payRow(), 6).setValue('PAY-24127');
tick('My Tasks · D', payRow(), 8);
check(/^✗/.test(String(rows('My Tasks · D')[payRow() - 1][8])), 'tour step 3: the used ticket is rejected: ' + rows('My Tasks · D')[payRow() - 1][8]);
const nDone = dataRows('Completions').length;
sheet('My Tasks · D').getRange(payRow(), 6).setValue('PAY-30001');
tick('My Tasks · D', payRow(), 8);
check(dataRows('Completions').length === nDone + 1, 'tour step 3: the new ticket is accepted');
const alerted = () => rows(M).map((r, i) => [r, i + 1]).filter(([r]) => r[4] === 'Manager alerted' && r[11]);
check(alerted().length === 2, `tour step 4: ${alerted().length} rows wait for the manager`);
const ackRow = alerted()[0][1];
sheet(M).getRange(ackRow, 7).setValue('Followed up with employee');
tick(M, ackRow, 9);
check(alerted().length === 1, 'tour step 4: one acknowledged, one left');
const esc0 = mailRows().filter((r) => r[2] === 'escalation').length;
let jumps = 0;
while (jumps < 5 && mailRows().filter((r) => r[2] === 'escalation').length === esc0) { G.menuNextEvent(); jumps++; }
check(mailRows().filter((r) => r[2] === 'escalation').length === esc0 + 1 && alerted().length === 0, `tour step 5: the ignored row escalated after ${jumps} jump(s)`);
const mails0 = mailRows().length;
G.menuRun(); G.menuRun();
check(mailRows().length === mails0, 'tour step 6: running again logs nothing new');
check(T.mails.length === sentBefore, 'the demo sent no email');
G.menuStopDemo();
check(T.triggers.length === 0, 'stop removes the triggers');

console.log(`\n${passes} passed, ${failures} failed`);
process.exit(failures ? 1 : 0);
