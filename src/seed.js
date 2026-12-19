'use strict';
const { addDays } = require('./engine');

/** Fresh demo state. Task anchors are relative to `today` so the demo is always live. */
function seed(today, now, appUrl = 'https://example.com') {
  return {
    version: 1,
    clockOffsetMs: 0,
    createdAt: now,
    settings: {
      appUrl,
      workingDays: [1, 2, 3, 4, 5, 6], // Mon–Sat
      reminderTime: '10:00',
      graceMinutes: 30,
      ackHours: 4,
      resolveHours: 24,
      notifyResolution: true,
      autoRun: true,
      awayUntil: '',          // manager-away switch: last away date, YYYY-MM-DD
      coverContact: '',       // optional extra address that receives escalations
      leadershipAckHours: 12, // escalated item with no owner after this long: one reminder
    },
    people: {
      manager: { name: 'Ops Manager', email: 'manager@example.com' },
      leadership: [{ name: 'Leadership Team', email: 'leadership@example.com' }],
    },
    employees: [
      { id: 'A', name: 'Employee A', email: 'employee.a@example.com' },
      { id: 'B', name: 'Employee B', email: 'employee.b@example.com' },
      { id: 'C', name: 'Employee C', email: 'employee.c@example.com' },
      { id: 'D', name: 'Employee D', email: 'employee.d@example.com' },
    ],
    tasks: [
      { id: 'T1', name: 'Daily Operations Update', assignee: 'A', freqDays: 1, proof: 'checkin', cutoff: '18:00', leadDays: 0, anchor: today, active: true,
        expected: 'Share the daily ops update in the team WhatsApp group each working day' },
      { id: 'T2', name: 'Portal Task A', assignee: 'B', freqDays: 7, proof: 'ticket', cutoff: '18:00', leadDays: 1, anchor: today, active: true,
        expected: 'Complete task and update ticket' },
      { id: 'T3', name: 'Portal Task B', assignee: 'C', freqDays: 15, proof: 'ticket', cutoff: '18:00', leadDays: 2, anchor: addDays(today, 2), active: true,
        expected: 'Complete task and update ticket' },
      { id: 'T4', name: 'Portal Task C', assignee: 'D', freqDays: 30, proof: 'ticket', cutoff: '18:00', leadDays: 3, anchor: addDays(today, 1), active: true,
        expected: 'Complete task and update ticket' },
    ],
    cycles: [],
    completions: [],
    outbox: [],
    runs: [],
    log: [],
  };
}

module.exports = { seed };
