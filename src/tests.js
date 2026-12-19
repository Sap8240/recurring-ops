'use strict';
/**
 * The 8 core test cases, executed against the real engine on an
 * isolated copy of the data with a fixed clock (Mon 23 Nov 2026, 09:00).
 * Run from the UI (Tests tab) or the CLI: `npm test`.
 */
const E = require('./engine');
const { seed } = require('./seed');

const DAY0 = '2026-11-23'; // a Monday

function scenario() {
  let now = E.dateAt(DAY0, '09:00');
  const st = seed(DAY0, now);
  const S = {
    st,
    get now() { return now; },
    at(day, hhmm) { now = E.dateAt(E.addDays(DAY0, day), hhmm); return S; },
    run() { return E.runAutomation(st, now, { trigger: 'test' }); },
    complete(a) { return E.complete(st, now, a); },
    ack(a) { return E.acknowledge(st, now, a); },
    own(a) { return E.takeOwnership(st, now, a); },
    cyc(id) { return st.cycles.find((c) => c.id === id); },
    pending(emp) { return E.view(st, now).cycles.filter((c) => c.assignee === emp && ['open', 'overdue'].includes(c.status)); },
    mails(kind) { return st.outbox.filter((m) => !kind || m.kind === kind); },
    when(ms) { return E.fmt(ms); },
  };
  S.run();
  return S;
}

function test(id, title, goal, fn) {
  const steps = [];
  const step = (text) => steps.push({ text, ok: null });
  const check = (cond, text) => steps.push({ text, ok: !!cond });
  try { fn({ step, check }); } catch (e) { steps.push({ text: `Exception: ${e.message}`, ok: false }); }
  return { id, title, goal, steps, pass: steps.some((s) => s.ok === true) && steps.every((s) => s.ok !== false) };
}

const T = [];

T.push(() => test(1, 'Recurring cycle', 'Completing a 7-day and a 30-day task closes the cycle and prepares the next one automatically.', ({ step, check }) => {
  const S = scenario();
  const c = S.cyc('T2@2026-11-23');
  check(c && c.dueDate === '2026-11-23' && E.status(c, S.now) === 'open', 'Portal Task A (every 7 days) cycle due Mon 23 Nov is open for Employee B');
  S.at(0, '11:00');
  const r = S.complete({ cycleId: c.id, by: 'B', ticketId: 'PRT-7001' });
  check(r.ok, 'Employee B enters Ticket ID PRT-7001 at 11:00');
  check(c.completion.by === 'B' && c.completion.ticketId === 'PRT-7001' && E.status(c, S.now) === 'done', 'Cycle closed: who = Employee B, when = 11:00, proof = PRT-7001');
  const nx = S.cyc('T2@2026-11-30');
  check(nx && E.status(nx, S.now) === 'upcoming', `Next cycle auto-created: due ${(nx || {}).dueDate}, opens ${(nx || {}).opensDate} (no manual date maths)`);
  check(S.pending('B').length === 0, 'Employee B has nothing pending until the next cycle opens');
  S.run(); S.run(); S.run();
  check(S.st.cycles.filter((x) => x.taskId === 'T2').length === 2, 'Automation re-run 3× — still exactly 2 cycles for Portal Task A');
  const t4 = S.cyc('T4@2026-11-24');
  const r4 = S.complete({ cycleId: t4.id, by: 'D', ticketId: 'PRT-3001' });
  check(r4.ok && S.cyc('T4@2026-12-24'), 'Portal Task C (every 30 days) completed → next cycle due 24 Dec created');
  S.at(6, '09:00'); S.run();
  check(S.pending('B').some((x) => x.id === 'T2@2026-11-30'), 'Sun 29 Nov: next 7-day cycle is open and back on Employee B’s report');
}));

T.push(() => test(2, 'Single-point completion', 'The employee sees and completes the task in one place; every other view updates from that single entry.', ({ step, check }) => {
  const S = scenario();
  S.at(0, '10:00'); S.run();
  const rem = S.mails('reminder').find((m) => m.to.includes('employee.b@example.com'));
  check(rem && rem.text.includes('Portal Task A') && rem.text.includes(E.link(S.st, 'me', 'B')), '10:00 reminder to Employee B links straight to their pending report');
  const p = S.pending('B');
  check(p.length === 1 && p[0].proof === 'ticket', 'Employee B’s report shows Portal Task A with a Ticket ID field');
  const r = S.complete({ cycleId: p[0].id, by: 'B', ticketId: 'PRT-8001' });
  check(r.ok, 'Ticket ID PRT-8001 entered once, on the report itself');
  const team = E.view(S.st, S.now).team.find((e) => e.id === 'B');
  check(team.open === 0 && team.overdue === 0, 'Manager dashboard reflects it instantly (B: 0 open, 0 overdue)');
  check(S.st.completions.length === 1, 'Completion ledger has exactly one entry — no second sheet to update');
  const again = S.complete({ cycleId: p[0].id, by: 'B', ticketId: 'PRT-8001' });
  check(!again.ok && again.code === 'ALREADY_DONE' && S.st.completions.length === 1, 'Re-submitting is rejected; ledger still has one entry');
  check(S.complete({ cycleId: 'T4@2026-11-24', by: 'A', ticketId: 'X-1' }).code === 'NOT_ASSIGNEE', 'Another employee cannot complete someone else’s task');
  check(S.complete({ cycleId: 'T4@2026-11-24', by: 'D', ticketId: '' }).code === 'TICKET_REQUIRED', 'Blank Ticket ID is rejected');
  check(S.complete({ cycleId: 'T4@2026-11-24', by: 'D', ticketId: 'prt-8001' }).code === 'DUPLICATE_TICKET', 'Re-using a Ticket ID from another cycle is rejected');
  check(S.complete({ cycleId: 'T4@2026-11-24', by: 'D', ticketId: 'PRT-8002' }).ok, 'A fresh Ticket ID is accepted');
}));

T.push(() => test(3, 'Daily task without a ticket', 'Daily WhatsApp update: write once in the app → one tap shares it to WhatsApp and records completion.', ({ step, check }) => {
  const S = scenario();
  const c = S.cyc('T1@2026-11-23');
  check(S.pending('A').some((x) => x.id === c.id && x.proof === 'checkin'), 'Employee A’s report shows today’s Daily Operations Update with an update box');
  check(S.complete({ cycleId: c.id, by: 'A', note: '' }).code === 'UPDATE_REQUIRED', 'Marking done without the update text is rejected');
  S.at(0, '17:10');
  const r = S.complete({ cycleId: c.id, by: 'A', note: 'Dispatched 42 orders; 2 escalations closed; stock OK.', method: 'whatsapp' });
  check(r.ok && c.completion.method === 'whatsapp' && c.completion.by === 'A' && c.completion.note.startsWith('Dispatched'),
    '“Share on WhatsApp & mark done” records who, when (17:10) and the exact text posted');
  check(S.cyc('T1@2026-11-24') && E.status(S.cyc('T1@2026-11-24'), S.now) === 'upcoming', 'Tomorrow’s cycle is prepared automatically');
  S.at(0, '18:30'); S.run();
  check(!S.mails('manager-alert').some((m) => m.refs.includes(c.id)), 'No manager alert for the completed daily task');
  S.at(1, '09:00');
  check(S.pending('A').some((x) => x.id === 'T1@2026-11-24'), 'Tue 09:00: new daily cycle is open');
  const t1 = S.st.tasks.find((t) => t.id === 'T1');
  check(E.nextNominal(S.st, t1, '2026-11-28') === '2026-11-30', 'Working-day logic: after Saturday the next daily cycle is Monday (Sunday skipped)');
}));

T.push(() => test(4, 'Same-day manager alert', 'A task missed by its 18:00 deadline triggers an email to the manager the same evening.', ({ step, check }) => {
  const S = scenario();
  step('Nobody completes today’s tasks (Daily Operations Update / Employee A, Portal Task A / Employee B).');
  S.at(0, '17:59'); S.run();
  check(S.mails('manager-alert').length === 0, '17:59 — before deadline: no alert');
  S.at(0, '18:29'); S.run();
  check(S.mails('manager-alert').length === 0, '18:29 — inside 30-min grace: no alert');
  S.at(0, '18:30'); S.run();
  const m = S.mails('manager-alert')[0];
  check(m && m.to.includes('manager@example.com'), '18:30 — email sent to the manager');
  check(m && m.text.includes('Employee A') && m.text.includes('Daily Operations Update') && m.refs.includes('T1@2026-11-23'), 'Email names the employee and the pending task');
  check(m && m.refs.includes('T2@2026-11-23') && S.mails('manager-alert').length === 1, 'Both missed tasks are in one digest email, not two');
  check(m && E.ymd(m.at) === '2026-11-23', 'Alert is on the same day as the deadline');
}));

T.push(() => test(5, 'Manager acknowledgement', 'Manager acknowledges with the action taken; the system tracks both the review and whether the task then got done.', ({ step, check }) => {
  const S = scenario();
  S.at(0, '18:30'); S.run();
  S.at(0, '19:00');
  const r = S.ack({ cycleId: 'T1@2026-11-23', action: 'Followed up with employee', note: 'Called A, posting tonight' });
  const a = S.cyc('T1@2026-11-23').alert;
  check(r.ok && a.ackAt === S.now && a.ackAction === 'Followed up with employee', '19:00 — manager acknowledges: “Followed up with employee”');
  check(S.ack({ cycleId: 'T1@2026-11-23', action: 'Other' }).code === 'ALREADY_ACKED', 'Second acknowledgement is rejected');
  check(S.ack({ cycleId: 'T3@2026-11-25', action: 'Other' }).code === 'NO_ALERT', 'Cannot acknowledge an item that was never alerted');
  const v = E.view(S.st, S.now).cycles.find((c) => c.id === 'T1@2026-11-23');
  check(v.stage === 'acknowledged' && v.status === 'overdue', 'Dashboard state: reviewed ✓, task still pending');
  S.at(0, '20:15');
  S.complete({ cycleId: 'T1@2026-11-23', by: 'A', note: 'Late update posted after manager follow-up', method: 'whatsapp' });
  const v2 = E.view(S.st, S.now).cycles.find((c) => c.id === 'T1@2026-11-23');
  check(v2.stage === 'resolved' && v2.status === 'done-late', '20:15 — Employee A completes; dashboard state: reviewed ✓, completed late ✓');
  S.run();
  check(S.mails('resolved').some((m) => m.refs.includes('T1@2026-11-23')), 'Manager gets one “resolved” confirmation');
  S.at(0, '22:30'); S.run();
  check(!S.cyc('T1@2026-11-23').alert.escalatedAt, 'Resolved item is never escalated');
}));

T.push(() => test(6, 'Leadership escalation', 'Escalate when the manager does not acknowledge in 4h, or the task is still open 24h after deadline.', ({ step, check }) => {
  const S = scenario();
  S.at(0, '18:30'); S.run();
  step('18:30 — manager alerted for Daily Operations Update (A) and Portal Task A (B).');
  S.at(0, '19:00'); S.ack({ cycleId: 'T2@2026-11-23', action: 'Blocked on portal / dependency' });
  step('19:00 — manager acknowledges Portal Task A only.');
  S.at(0, '22:29'); S.run();
  check(S.mails('escalation').length === 0, '22:29 — no escalation yet');
  S.at(0, '22:30'); S.run();
  const e1 = S.mails('escalation')[0];
  check(e1 && e1.refs.length === 1 && e1.refs[0] === 'T1@2026-11-23', '22:30 — Daily Operations Update escalated (4h without acknowledgement)');
  check(e1 && e1.to.includes('leadership@example.com') && e1.cc.includes('manager@example.com') && /did not acknowledge/.test(e1.text), 'Sent to leadership, manager cc’d, reason stated');
  check(!S.cyc('T2@2026-11-23').alert.escalatedAt, 'Acknowledged Portal Task A is not escalated yet');
  S.at(1, '17:59'); S.run();
  check(!S.cyc('T2@2026-11-23').alert.escalatedAt, 'Tue 17:59 — still within 24h resolution window');
  S.at(1, '18:00'); S.run();
  const e2 = S.mails('escalation')[1];
  check(e2 && e2.refs.join() === 'T2@2026-11-23' && /unresolved 24h/.test(e2.text), 'Tue 18:00 — Portal Task A escalated (unresolved 24h after deadline)');
  check(S.mails('escalation').filter((m) => m.refs.includes('T1@2026-11-23')).length === 1, 'Daily Operations Update (23 Nov) is not escalated a second time');
}));

T.push(() => test(7, 'Escalation timing (SLA)', 'Scheduler ticks every 15 min for 39h with no one acting; every email lands exactly on the SLA clock, once.', ({ step, check }) => {
  const S = scenario();
  const end = E.dateAt(E.addDays(DAY0, 1), '23:45');
  let ticks = 0;
  for (let t = S.now + 15 * E.MIN; t <= end; t += 15 * E.MIN, ticks++) E.runAutomation(S.st, t, { trigger: 'test' });
  const at = (kind, ref) => (S.mails(kind).find((m) => m.refs.includes(ref)) || {}).at;
  step('Policy: deadline 18:00 → alert +30 min → acknowledge within 4h → resolve within 24h of deadline.');
  check(at('manager-alert', 'T1@2026-11-23') === E.dateAt(DAY0, '18:30'), `Daily task: manager alert ${S.when(at('manager-alert', 'T1@2026-11-23'))}`);
  check(at('escalation', 'T1@2026-11-23') === E.dateAt(DAY0, '22:30'), `Daily task: leadership escalation ${S.when(at('escalation', 'T1@2026-11-23'))} (no ack in 4h)`);
  check(at('manager-alert', 'T4@2026-11-24') === E.dateAt('2026-11-24', '18:30'), `30-day task due Tue: alert ${S.when(at('manager-alert', 'T4@2026-11-24'))}`);
  check(at('escalation', 'T4@2026-11-24') === E.dateAt('2026-11-24', '22:30'), `30-day task: escalation ${S.when(at('escalation', 'T4@2026-11-24'))}`);
  const count = (kind) => { const m = {}; S.mails(kind).forEach((x) => x.refs.forEach((r) => { m[r] = (m[r] || 0) + 1; })); return Object.values(m); };
  check(count('manager-alert').every((n) => n === 1), `Each overdue cycle alerted exactly once (${count('manager-alert').length} cycles, ${S.mails('manager-alert').length} digest emails)`);
  check(count('escalation').every((n) => n === 1), `Each cycle escalated at most once (${S.mails('escalation').length} escalation emails)`);
  const rk = S.mails('reminder').map((m) => m.dedupKey);
  check(new Set(rk).size === rk.length && S.mails('reminder').every((m) => new Date(m.at).getHours() === 10), `Reminders: one per employee per day at 10:00 (${rk.length} sent over 2 days)`);
  step(`Total emails across ${ticks} scheduler runs: ${S.st.outbox.length}`);
  // The UI's time-travel uses event-driven ticks; it must produce the identical email trail.
  const S2 = scenario();
  E.advance(S2.st, S2.now, end);
  const sig = (st) => st.outbox.map((m) => `${m.kind}|${m.at}|${m.refs.join(',')}`).join('\n');
  check(sig(S2.st) === sig(S.st), 'Time-travel (event-driven) produces the exact same email trail as 15-min ticking');
}));

T.push(() => test(8, 'No duplicate alerts or work', 'Running the automation repeatedly never duplicates cycles, completions or emails.', ({ step, check }) => {
  const S = scenario();
  const n0 = S.st.cycles.length, m0 = S.st.outbox.length;
  for (let i = 0; i < 5; i++) S.run();
  check(S.st.cycles.length === n0 && S.st.outbox.length === m0, `09:00 × 5 runs: cycles ${n0} → ${S.st.cycles.length}, emails ${m0} → ${S.st.outbox.length}`);
  S.at(0, '10:00'); for (let i = 0; i < 5; i++) S.run();
  check(S.mails('reminder').length === 4, `10:00 × 5 runs: ${S.mails('reminder').length} reminders (one per employee), not 20`);
  S.at(0, '18:30'); for (let i = 0; i < 5; i++) S.run();
  check(S.mails('manager-alert').length === 1, `18:30 × 5 runs: ${S.mails('manager-alert').length} manager alert email`);
  S.at(0, '22:30'); for (let i = 0; i < 5; i++) S.run();
  check(S.mails('escalation').length === 1, `22:30 × 5 runs: ${S.mails('escalation').length} escalation email`);
  const r1 = S.complete({ cycleId: 'T1@2026-11-23', by: 'A', note: 'Late update, posted to group', method: 'check-in' });
  const r2 = S.complete({ cycleId: 'T1@2026-11-23', by: 'A', note: 'Late update, posted to group', method: 'check-in' });
  check(r1.ok && !r2.ok && S.st.completions.length === 1, 'Double-submitted completion → stored once');
  for (let i = 0; i < 5; i++) S.run();
  check(S.mails('resolved').length === 1, `Resolution notice × 5 runs: ${S.mails('resolved').length} email`);
  let made = 0; for (let i = 0; i < 10; i++) made += E.generateCycles(S.st, S.now).length;
  check(made === 0, 'Cycle generator × 10: 0 new cycles');
  const ids = S.st.cycles.map((c) => c.id);
  check(new Set(ids).size === ids.length, `All ${ids.length} cycle ids unique`);
}));

/* ---- Extras (beyond the 8 core cases): manager unavailable ---------------- */
const extra = (r) => { r.extra = true; return r; };

T.push(() => extra(test(9, 'Extra · Manager away', 'While the manager is away, a missed task goes straight to leadership: no 4 h wait, no separate manager email.', ({ step, check }) => {
  const S = scenario();
  S.st.settings.awayUntil = '2026-11-25';
  S.st.settings.coverContact = 'cover@example.com';
  const sent = () => S.mails().filter((m) => m.kind !== 'reminder');
  S.at(0, '18:29'); S.run();
  check(sent().length === 0, '18:29 — inside the grace period: nothing sent');
  S.at(0, '18:30'); S.run();
  const e = S.mails('escalation')[0];
  check(S.mails('manager-alert').length === 0, '18:30 — the (away) manager receives no alert');
  check(e && e.to.includes('leadership@example.com') && e.to.includes('cover@example.com') && e.cc.length === 0, 'One escalation goes to leadership + the cover contact; the manager is not copied');
  check(e && /away until 2026-11-25/.test(e.text) && /Take ownership/.test(e.text), 'It says why it came straight to leadership and how to take ownership');
  check(e && e.refs.length === 2, 'Both missed tasks are in that one email');
  check(S.cyc('T1@2026-11-23').alert.escalatedAt === E.dateAt(DAY0, '18:30'), 'Escalated at 18:30, not 22:30 (the 4 h wait is skipped)');
  S.at(0, '22:30'); S.run(); S.run(); S.run();
  check(sent().length === 1, '22:30 × 3 runs — still exactly one email in total (no second escalation)');
  const S2 = scenario();
  S2.st.settings.awayUntil = '2026-11-22';
  S2.at(0, '18:30'); S2.run();
  check(S2.mails('manager-alert').length === 1 && S2.mails('escalation').length === 0, 'Away date already past → the normal manager alert is used');
})));

T.push(() => extra(test(10, 'Extra · Leadership ownership', 'Leadership can take over an escalated item. Unowned items get one reminder after 12 h.', ({ step, check }) => {
  const S = scenario();
  S.at(0, '18:30'); S.run(); S.at(0, '22:30'); S.run();
  check(S.mails('escalation').length === 1, 'Both items escalated at 22:30 (manager silent)');
  S.at(0, '23:00');
  check(S.own({ cycleId: 'T3@2026-11-25', by: 'CEO' }).code === 'NOT_ESCALATED', 'Cannot take ownership of an item that was never escalated');
  const r = S.own({ cycleId: 'T1@2026-11-23', by: 'CEO', note: 'I will call Employee A' });
  check(r.ok && E.stage(S.cyc('T1@2026-11-23')) === 'owned', '23:00 — leadership takes ownership of the Daily task; stage = owned');
  check(S.own({ cycleId: 'T1@2026-11-23', by: 'COO' }).code === 'ALREADY_OWNED', 'A second claim is rejected (one owner)');
  S.at(1, '10:29'); S.run();
  check(S.mails('escalation-reminder').length === 0, 'Tue 10:29 — 12 h not reached: no reminder');
  S.at(1, '10:30'); S.run(); S.run(); S.run();
  const rem = S.mails('escalation-reminder');
  check(rem.length === 1 && rem[0].refs.join() === 'T2@2026-11-23', 'Tue 10:30 — exactly one reminder, only for the item nobody owns (Portal Task A)');
  check(rem[0] && rem[0].to.includes('leadership@example.com'), 'The reminder goes to leadership');
  S.at(1, '11:00');
  const done = S.complete({ cycleId: 'T1@2026-11-23', by: 'A', note: 'Late update posted after leadership follow-up', method: 'check-in' });
  S.run(); S.run();
  const res = S.mails('resolved');
  check(done.ok && res.length === 1 && /owned by CEO/.test(res[0].text), 'When the owned task is completed, the “resolved” email names the owner (sent once)');
  check(S.mails('escalation-reminder').length === 1, 'Still only one reminder in total');
})));

function runAll() { return T.map((f) => f()); }

if (require.main === module) {
  const res = runAll();
  for (const r of res) {
    console.log(`\n${r.pass ? 'PASS' : 'FAIL'}  Test ${r.id} — ${r.title}`);
    for (const s of r.steps) console.log(`   ${s.ok === null ? '·' : s.ok ? '✓' : '✗'} ${s.text}`);
  }
  const passed = res.filter((r) => r.pass).length;
  console.log(`\n${passed}/${res.length} tests passed`);
  process.exit(passed === res.length ? 0 : 1);
}

module.exports = { runAll };
