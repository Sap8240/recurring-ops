'use strict';
/**
 * Showcase data: a scripted four-working-day history that puts at least two items in
 * every state (due, overdue, manager alerted, acknowledged, escalated, owned by
 * leadership, done on time, done late, resolved, upcoming) and fills every log.
 *
 * Nothing is faked: the history is produced by running the real engine through time
 * and performing employee / manager / leadership actions at fixed moments, so every
 * email, timestamp and status is exactly what the live system would have produced.
 */
const E = require('./engine');

/** Latest day <= today whose previous three calendar days are all working days. */
function pickBaseDay(state, today) {
  for (let i = 0; i < 21; i++) {
    const d = E.addDays(today, -i);
    if ([0, 1, 2, 3].every((k) => E.isWorking(state, E.addDays(d, -k)))) return d;
  }
  return today;
}

function showcaseTasks(W) {
  return [
    { id: 'T1', name: 'Daily Operations Update', assignee: 'A', freqDays: 1, proof: 'checkin', cutoff: '18:00', leadDays: 0, anchor: W[-3],
      expected: 'Share the daily ops update in the team WhatsApp group each working day' },
    { id: 'T2', name: 'Portal Task A', assignee: 'B', freqDays: 7, proof: 'ticket', cutoff: '18:00', leadDays: 1, anchor: W[-2],
      expected: 'Complete task and update ticket' },
    { id: 'T3', name: 'Portal Task B', assignee: 'C', freqDays: 15, proof: 'ticket', cutoff: '18:00', leadDays: 2, anchor: W[-1],
      expected: 'Complete task and update ticket' },
    { id: 'T4', name: 'Portal Task C', assignee: 'D', freqDays: 30, proof: 'ticket', cutoff: '18:00', leadDays: 3, anchor: W[0],
      expected: 'Complete task and update ticket' },
    { id: 'T5', name: 'Weekly Vendor Report', assignee: 'D', freqDays: 7, proof: 'ticket', cutoff: '18:00', leadDays: 1, anchor: W[-1],
      expected: 'Send the vendor performance report and log the ticket' },
    { id: 'T6', name: 'Morning Stock Check', assignee: 'C', freqDays: 1, proof: 'checkin', cutoff: '11:00', leadDays: 0, anchor: W[-3],
      expected: 'Post the stock levels and any low-stock items before 11:00' },
    { id: 'T7', name: 'Payment Reconciliation', assignee: 'D', freqDays: 1, proof: 'ticket', cutoff: '11:00', leadDays: 0, anchor: W[-3],
      expected: 'Reconcile yesterday’s payments and log the reconciliation ticket' },
    { id: 'T8', name: 'Daily Sales Summary', assignee: 'B', freqDays: 1, proof: 'checkin', cutoff: '18:00', leadDays: 0, anchor: W[-3],
      expected: 'Share the day’s sales summary in the team group' },
    { id: 'T9', name: 'Monthly Compliance Checklist', assignee: 'A', freqDays: 30, proof: 'ticket', cutoff: '18:00', leadDays: 3, anchor: E.addDays(W[0], 5),
      expected: 'Complete the monthly compliance checklist and log the ticket' },
  ].map((t) => ({ active: true, ...t }));
}

/**
 * Rebuilds `state` in place with the showcase history. Keeps settings, people and
 * employees (A–D must exist). Returns { now } — the moment the history ends at.
 */
function buildShowcase(state, today) {
  for (const id of ['A', 'B', 'C', 'D']) {
    if (!state.employees.some((e) => e.id === id)) throw new Error(`Showcase needs employee ${id} on the Employees tab.`);
  }
  const base = pickBaseDay(state, today);
  const W = { '-3': E.addDays(base, -3), '-2': E.addDays(base, -2), '-1': E.addDays(base, -1), 0: base };
  const at = (k, hhmm) => E.dateAt(W[k], hhmm);

  // Keep any host bookkeeping (e.g. the Sheets row number) on tasks that already exist.
  const old = state.tasks || [];
  state.tasks = showcaseTasks(W).map((t) => ({ ...(old.find((o) => o.id === t.id) || {}), ...t }));
  state.cycles = []; state.completions = []; state.outbox = []; state.runs = []; state.log = [];
  state.settings.awayUntil = '';

  const cyc = (taskId, k) => {
    const c = state.cycles.find((x) => x.taskId === taskId && x.dueDate === W[k]);
    if (!c) throw new Error(`Showcase: no cycle for ${taskId} on ${W[k]}`);
    return c.id;
  };
  const emailOf = (id) => (state.employees.find((e) => e.id === id) || {}).email || '';
  const must = (r, what) => { if (!r.ok) throw new Error(`Showcase step failed (${what}): ${r.error}`); };

  const done = (taskId, k, by, proof) => (t) => {
    const r = E.complete(state, t, { cycleId: cyc(taskId, k), by, ticketId: proof, note: proof, method: 'check-in' });
    must(r, `complete ${taskId} ${W[k]}`);
    state.completions[state.completions.length - 1].editor = emailOf(by);
    return 'completion';
  };
  const ack = (taskId, k, action, note) => (t) => {
    must(E.acknowledge(state, t, { cycleId: cyc(taskId, k), action, note }), `ack ${taskId} ${W[k]}`);
    return 'acknowledge';
  };
  const own = (taskId, k, note) => (t) => {
    must(E.takeOwnership(state, t, { cycleId: cyc(taskId, k), by: (state.people.leadership[0] || {}).name, note }), `own ${taskId} ${W[k]}`);
    return 'ownership';
  };

  const steps = [
    // Day W-3
    [at(-3, '10:15'), done('T6', -3, 'C', 'Stock check done: 2 SKUs low (rice 5 kg, oil 1 L), reorder raised.')],
    [at(-3, '16:10'), own('T7', -3, 'Finance team is covering the reconciliation today')],
    [at(-3, '17:50'), done('T8', -3, 'B', 'Sales summary: 1.62 L total, 58 orders, 2 refunds issued.')],
    [at(-3, '17:20'), done('T1', -3, 'A', 'Daily ops update: 42 orders dispatched, 3 returns processed, no blockers.')],
    // Day W-2
    [at(-2, '09:40'), done('T7', -3, 'D', 'PAY-24113')],
    [at(-2, '10:30'), done('T7', -2, 'D', 'PAY-24127')],
    [at(-2, '16:45'), done('T8', -2, 'B', 'Sales summary: 1.84 L total, 63 orders, top item: combo pack.')],
    [at(-2, '17:05'), own('T6', -2, 'Asked the warehouse lead to run the check')],
    [at(-2, '19:15'), ack('T1', -2, 'Followed up with employee', 'Employee A was at the client site; will post first thing tomorrow')],
    // Day W-1
    [at(-1, '09:20'), own('T2', -2, 'Following up with the portal vendor')],
    [at(-1, '09:50'), done('T1', -2, 'A', 'Update for yesterday: 38 orders dispatched, courier delay on 4 parcels.')],
    [at(-1, '12:05'), ack('T7', -1, 'Blocked on portal / dependency', 'Bank portal is down; reconciliation once it is back')],
    [at(-1, '15:05'), done('T3', -1, 'C', 'PRT-7731')],
    [at(-1, '17:40'), done('T1', -1, 'A', 'Daily ops update: 51 orders dispatched, all returns cleared.')],
    [at(-1, '19:10'), ack('T5', -1, 'Employee on leave — covering', 'D on half-day; report will go out tomorrow')],
    [at(-1, '19:12'), ack('T8', -1, 'Followed up with employee', 'B will share the summary by noon')],
  ];

  let cur = at(-3, '09:00');
  E.runAutomation(state, cur, { trigger: 'scheduler' });
  steps.sort((a, b) => a[0] - b[0]);
  for (const [t, act] of steps) {
    E.advance(state, cur, t, 'scheduler');
    const trigger = act(t);
    E.runAutomation(state, t, { trigger });
    cur = t;
  }
  const now = at(0, '12:15');
  E.advance(state, cur, now, 'scheduler');
  for (const m of state.outbox) m.delivery = 'Demo history (not sent)';
  return { now, base };
}

module.exports = { buildShowcase, pickBaseDay, showcaseTasks };
