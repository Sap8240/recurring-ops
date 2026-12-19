'use strict';
/**
 * Recurring-task engine. Pure functions over a plain `state` object and an
 * explicit `now` (ms). The Sheet, its trigger and the test suite all use
 * the same functions, so what the tests prove is what the live Sheet does.
 */

const MIN = 60 * 1000;
const HOUR = 60 * MIN;
const DAY = 24 * HOUR;

/* ---------------------------------------------------------------- dates -- */
const pad = (n) => String(n).padStart(2, '0');
function ymd(ms) {
  const d = new Date(ms);
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}
function dateAt(day, hhmm = '00:00') {
  const [y, m, d] = day.split('-').map(Number);
  const [h, mi] = String(hhmm).split(':').map(Number);
  return new Date(y, m - 1, d, h || 0, mi || 0, 0, 0).getTime();
}
function addDays(day, n) {
  const [y, m, d] = day.split('-').map(Number);
  return ymd(new Date(y, m - 1, d + n).getTime());
}
function dow(day) {
  const [y, m, d] = day.split('-').map(Number);
  return new Date(y, m - 1, d).getDay();
}
const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
function fmt(ms) {
  const d = new Date(ms);
  return `${DOW[d.getDay()]} ${ymd(ms)} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
function dur(ms) {
  const m = Math.round(Math.abs(ms) / MIN);
  const d = Math.floor(m / 1440), h = Math.floor((m % 1440) / 60), mm = m % 60;
  return [d && `${d}d`, h && `${h}h`, (!d && mm) && `${mm}m`].filter(Boolean).join(' ') || '0m';
}

/* ------------------------------------------------------------- schedule -- */
const isWorking = (state, day) => state.settings.workingDays.includes(dow(day));
function nextWorking(state, day) {
  let d = day, guard = 0;
  while (!isWorking(state, d) && guard++ < 14) d = addDays(d, 1);
  return d;
}
const taskById = (state, id) => state.tasks.find((t) => t.id === id);
const empById = (state, id) => state.employees.find((e) => e.id === id);

/** First nominal due date of a task. */
function firstNominal(state, task) {
  return task.freqDays === 1 ? nextWorking(state, task.anchor) : task.anchor;
}
/**
 * Next nominal due date. Daily tasks step to the next working day. Other tasks
 * step by exactly `freqDays` from the previous *nominal* date, so the schedule
 * never drifts even when a due date is pushed off a weekend/holiday.
 */
function nextNominal(state, task, nominal) {
  if (task.freqDays === 1) return nextWorking(state, addDays(nominal, 1));
  return addDays(nominal, task.freqDays);
}

function makeCycle(state, task, nominal, now) {
  const dueDate = nextWorking(state, nominal);
  return {
    id: `${task.id}@${nominal}`,
    taskId: task.id,
    assignee: task.assignee,
    proof: task.proof,
    nominal,
    dueDate,
    opensDate: addDays(dueDate, -(task.freqDays === 1 ? 0 : task.leadDays || 0)),
    deadline: dateAt(dueDate, task.cutoff || '18:00'),
    createdAt: now,
    completion: null,
    alert: {},
  };
}

/**
 * Idempotently materialise cycles. For every active task it guarantees:
 *  - a cycle exists for every scheduled due date up to today (catch-up), and
 *  - once the latest cycle is completed, the next cycle is prepared.
 * Cycle ids are `<taskId>@<nominalDate>`, so re-running never duplicates.
 */
function generateCycles(state, now) {
  const today = ymd(now);
  const created = [];
  const ids = new Set(state.cycles.map((c) => c.id));
  for (const task of state.tasks) {
    if (!task.active) continue;
    let last = null;
    for (const c of state.cycles) if (c.taskId === task.id && (!last || c.nominal > last.nominal)) last = c;
    const add = (nominal) => {
      const c = makeCycle(state, task, nominal, now);
      if (ids.has(c.id)) return state.cycles.find((x) => x.id === c.id);
      ids.add(c.id);
      state.cycles.push(c);
      created.push(c);
      return c;
    };
    if (!last) {
      // New task: start at its latest scheduled date that is not after today, so a first due
      // date in the past gives one current cycle instead of a backlog of overdue copies.
      let nominal = firstNominal(state, task), g = 0;
      while (g++ < 1000) {
        const nx = nextNominal(state, task, nominal);
        if (nextWorking(state, nx) > today) break;
        nominal = nx;
      }
      last = add(nominal);
    }
    let guard = 0;
    while (guard++ < 90 && (last.dueDate < today || last.completion)) {
      last = add(nextNominal(state, task, last.nominal));
    }
  }
  return created;
}

/* --------------------------------------------------------------- status -- */
function status(c, now) {
  if (c.completion) return c.completion.late ? 'done-late' : 'done';
  if (now < dateAt(c.opensDate)) return 'upcoming';
  if (now < c.deadline) return 'open';
  return 'overdue';
}
function stage(c) {
  const a = c.alert || {};
  if (c.completion && a.managerAt) return 'resolved';
  if (c.completion) return 'done';
  if (a.ownerAt) return 'owned';
  if (a.escalatedAt) return 'escalated';
  if (a.ackAt) return 'acknowledged';
  if (a.managerAt) return 'alerted';
  return null;
}
const isActionable = (c, now) => ['open', 'overdue'].includes(status(c, now));

/* -------------------------------------------------------------- actions -- */
const TICKET_RE = /^[A-Za-z0-9][A-Za-z0-9\-_/#.]{2,39}$/;

function fail(code, error) { return { ok: false, code, error }; }

function log(state, now, actor, msg) {
  state.log.push({ at: now, actor, msg });
  if (state.log.length > 500) state.log.splice(0, state.log.length - 500);
}

/** The single point of completion: the employee's pending report calls this. */
function complete(state, now, { cycleId, by, ticketId, note, method }) {
  const c = state.cycles.find((x) => x.id === cycleId);
  if (!c) return fail('NOT_FOUND', 'Unknown task cycle.');
  const task = taskById(state, c.taskId);
  if (c.completion) {
    const who = (empById(state, c.completion.by) || {}).name || c.completion.by;
    return fail('ALREADY_DONE', `Already completed by ${who} on ${fmt(c.completion.at)}. Nothing to update.`);
  }
  if (by !== c.assignee) return fail('NOT_ASSIGNEE', 'Only the assigned employee can complete this task.');
  if (status(c, now) === 'upcoming') return fail('NOT_OPEN', `This cycle opens on ${c.opensDate}.`);

  let proof = {};
  if (c.proof === 'ticket') {
    const tid = String(ticketId || '').trim();
    if (!tid) return fail('TICKET_REQUIRED', 'Enter the Ticket ID from the portal.');
    if (!TICKET_RE.test(tid)) return fail('TICKET_FORMAT', 'Ticket ID should be 3–40 letters, digits or - _ / # .');
    const dup = state.completions.find((x) => x.ticketId && x.ticketId.toLowerCase() === tid.toLowerCase());
    if (dup) return fail('DUPLICATE_TICKET', `Ticket ${tid} was already used for ${dup.cycleId}. Each cycle needs its own ticket.`);
    proof = { ticketId: tid, note: (note || '').trim() || null, method: 'ticket' };
  } else {
    const text = String(note || '').trim();
    if (text.length < 10) return fail('UPDATE_REQUIRED', 'Paste the update you shared (at least 10 characters).');
    proof = { ticketId: null, note: text, method: method === 'whatsapp' ? 'whatsapp' : 'check-in' };
  }

  const completion = { cycleId, taskId: c.taskId, by, at: now, late: now >= c.deadline, ...proof };
  c.completion = completion;
  state.completions.push({ id: `C${state.completions.length + 1}`, ...completion });
  log(state, now, (empById(state, by) || {}).name || by,
    `Completed ${(task || {}).name || c.taskId} (${c.dueDate})${proof.ticketId ? ` · ticket ${proof.ticketId}` : ''}${completion.late ? ' · late' : ''}`);
  const created = generateCycles(state, now);
  return { ok: true, completion, next: created.find((x) => x.taskId === c.taskId) || null };
}

const ACK_ACTIONS = ['Followed up with employee', 'Employee on leave — covering', 'Blocked on portal / dependency', 'Other'];

function acknowledge(state, now, { cycleId, action, note, by }) {
  const c = state.cycles.find((x) => x.id === cycleId);
  if (!c) return fail('NOT_FOUND', 'Unknown task cycle.');
  if (!c.alert.managerAt) return fail('NO_ALERT', 'No manager alert has been raised for this cycle.');
  if (c.alert.ackAt) return fail('ALREADY_ACKED', `Already acknowledged on ${fmt(c.alert.ackAt)}.`);
  if (!ACK_ACTIONS.includes(action)) return fail('ACTION_REQUIRED', 'Pick the action you took.');
  c.alert.ackAt = now;
  c.alert.ackBy = by || state.people.manager.name;
  c.alert.ackAction = action;
  c.alert.ackNote = (note || '').trim() || null;
  log(state, now, state.people.manager.name, `Acknowledged ${c.id} — ${action}`);
  return { ok: true, cycle: c };
}

/** Leadership takes over an escalated item, so it has a named owner and stops being chased. */
function takeOwnership(state, now, { cycleId, by, note }) {
  const c = state.cycles.find((x) => x.id === cycleId);
  if (!c) return fail('NOT_FOUND', 'Unknown task cycle.');
  if (c.completion) return fail('ALREADY_DONE', 'This task is already completed.');
  if (!c.alert.escalatedAt) return fail('NOT_ESCALATED', 'Only escalated items can be taken over by leadership.');
  if (c.alert.ownerAt) return fail('ALREADY_OWNED', `Already owned by ${c.alert.ownerBy} since ${fmt(c.alert.ownerAt)}.`);
  c.alert.ownerAt = now;
  c.alert.ownerBy = (by || '').trim() || (state.people.leadership[0] || {}).name || 'Leadership';
  c.alert.ownerNote = (note || '').trim() || null;
  log(state, now, c.alert.ownerBy, `Took ownership of ${c.id}`);
  return { ok: true, cycle: c };
}

/** Manager-away switch: returns the last away date (YYYY-MM-DD) while it is active, else null. */
function awayUntil(state, now) {
  const u = state.settings.awayUntil;
  return u && /^\d{4}-\d{2}-\d{2}$/.test(u) && ymd(now) <= u ? u : null;
}
/** Leadership recipients plus the optional cover contact (no duplicates). */
function leadershipTo(state) {
  const l = state.people.leadership.map((p) => p.email);
  const c = String(state.settings.coverContact || '').trim();
  return c && !l.includes(c) ? l.concat(c) : l;
}

/* ----------------------------------------------------------- automation -- */
/** Links in emails. The Sheet sets state.links; the fallback URLs are for tests. */
function link(state, kind, id) {
  if (state.links && state.links[kind]) return state.links[kind](id);
  const url = state.settings.appUrl.replace(/\/$/, '');
  if (kind === 'me') return `${url}/#/me/${id}`;
  if (kind === 'ack') return `${url}/#/ack/${encodeURIComponent(id)}`;
  return `${url}/#/manager`;
}

function queueEmail(state, now, mail) {
  const e = { id: `E${state.outbox.length + 1}`, at: now, cc: [], delivery: 'simulated', ...mail };
  state.outbox.push(e);
  return e;
}

function lineFor(state, c, now) {
  const t = taskById(state, c.taskId), e = empById(state, c.assignee);
  const late = now - c.deadline;
  return `• ${(e || {}).name} — ${(t || {}).name} (${(t || {}).freqDays === 1 ? 'Daily' : `every ${(t || {}).freqDays} days`}), due ${fmt(c.deadline)}${late > 0 ? `, overdue ${dur(late)}` : ''}`;
}

/**
 * One scheduler tick. Safe to run any number of times: every email is guarded
 * by a per-cycle timestamp or a per-day dedup key, and cycles are id-keyed.
 */
function runAutomation(state, now, { trigger = 'scheduler' } = {}) {
  const s = state.settings;
  const today = ymd(now);
    const sum = { at: now, trigger, created: 0, reminders: 0, alerts: 0, escalations: 0, resolved: 0, emails: [] };
  const active = (c) => (taskById(state, c.taskId) || {}).active;

  sum.created = generateCycles(state, now).length;

  // 1 · Morning reminder to each employee (max one per employee per day).
  if (isWorking(state, today) && now >= dateAt(today, s.reminderTime)) {
    for (const emp of state.employees) {
      const key = `reminder|${emp.id}|${today}`;
      if (state.outbox.some((m) => m.dedupKey === key)) continue;
      const items = state.cycles.filter((c) => c.assignee === emp.id && active(c) && isActionable(c, now));
      if (!items.length) continue;
      const m = queueEmail(state, now, {
        kind: 'reminder', to: [emp.email], dedupKey: key, refs: items.map((c) => c.id),
        subject: `Your pending tasks today (${items.length})`,
        text: `Hi ${emp.name},\n\nThese recurring tasks need action:\n\n${items.map((c) => lineFor(state, c, now)).join('\n')}\n\nComplete them from your page (one place, one update):\n${link(state, 'me', emp.id)}\n`,
      });
      sum.reminders++; sum.emails.push(m.id);
    }
  }

  // 2 · Same-day manager alert: one digest for every cycle newly past deadline + grace.
  const toAlert = state.cycles.filter((c) => active(c) && !c.completion && !c.alert.managerAt && now >= c.deadline + s.graceMinutes * MIN);
  const away = awayUntil(state, now);
  if (toAlert.length && away) {
    // Manager is away: skip the manager and the 4 h wait; this one email IS the escalation.
    const m = queueEmail(state, now, {
      kind: 'escalation', to: leadershipTo(state), cc: [], refs: toAlert.map((c) => c.id),
      subject: `Escalation (manager away): ${toAlert.length} recurring task${toAlert.length > 1 ? 's' : ''} missed the deadline`,
      text: `Leadership team,\n\nThe manager is away until ${away}, so these missed tasks come straight to you:\n\n${toAlert.map((c) => lineFor(state, c, now)).join('\n')}\n\nPlease take ownership (tick “Take ownership” on the Manager dashboard) so it is clear who is handling each one:\n${link(state, 'manager')}\n\nIf nobody takes ownership within ${s.leadershipAckHours == null ? 12 : s.leadershipAckHours}h you will get one reminder.\n`,
    });
    for (const c of toAlert) {
      c.alert.managerAt = now; c.alert.alertEmail = m.id; c.alert.escalatedAt = now;
      c.alert.escalationReason = `manager away until ${away}`; c.alert.escalationEmail = m.id; c.alert.routedAway = true;
    }
    sum.alerts = toAlert.length; sum.escalations += toAlert.length; sum.emails.push(m.id);
  } else if (toAlert.length) {
    const m = queueEmail(state, now, {
      kind: 'manager-alert', to: [state.people.manager.email], refs: toAlert.map((c) => c.id),
      subject: `Pending: ${toAlert.length} recurring task${toAlert.length > 1 ? 's' : ''} missed today's deadline`,
      text: `Hi ${state.people.manager.name},\n\nThe following tasks were not completed by their deadline:\n\n${toAlert.map((c) => `${lineFor(state, c, now)}\n   Acknowledge: ${link(state, 'ack', c.id)}`).join('\n')}\n\nWhat to do (within ${s.ackHours}h):\n1. Follow up with the employee.\n2. Acknowledge each item (links above, or the manager dashboard), choosing the action you took:\n${link(state, 'manager')}\n\nIf an item is not acknowledged within ${s.ackHours}h, or is still open ${s.resolveHours}h after its deadline, it is escalated to leadership automatically.\n`,
    });
    for (const c of toAlert) { c.alert.managerAt = now; c.alert.alertEmail = m.id; }
    sum.alerts = toAlert.length; sum.emails.push(m.id);
  }

  // 3 · Leadership escalation: once per cycle, for the first SLA breached.
  const toEsc = [];
  for (const c of state.cycles) {
    if (!active(c) || c.completion || !c.alert.managerAt || c.alert.escalatedAt) continue;
    const reasons = [];
    if (!c.alert.ackAt && away) reasons.push(`manager away until ${away}`);
    else if (!c.alert.ackAt && now >= c.alert.managerAt + s.ackHours * HOUR) reasons.push(`manager did not acknowledge within ${s.ackHours}h`);
    if (now >= c.deadline + s.resolveHours * HOUR) reasons.push(`still unresolved ${s.resolveHours}h after deadline`);
    if (reasons.length) toEsc.push({ c, reasons });
  }
  if (toEsc.length) {
    const m = queueEmail(state, now, {
      kind: 'escalation', to: leadershipTo(state), cc: away ? [] : [state.people.manager.email],
      refs: toEsc.map((x) => x.c.id),
      subject: `Escalation: ${toEsc.length} recurring task${toEsc.length > 1 ? 's' : ''} unresolved`,
      text: `Leadership team,\n\nThese items breached the escalation SLA:\n\n${toEsc.map(({ c, reasons }) => `${lineFor(state, c, now)}\n   Reason: ${reasons.join('; ')}\n   Manager: ${c.alert.ackAt ? `acknowledged ${fmt(c.alert.ackAt)} — ${c.alert.ackAction}` : 'not acknowledged'}`).join('\n\n')}\n\nPlease take ownership (tick “Take ownership” on the Manager dashboard) so it is clear who is handling each one:\n${link(state, 'manager')}\n\nIf nobody takes ownership within ${s.leadershipAckHours == null ? 12 : s.leadershipAckHours}h you will get one reminder.\n`,
    });
    for (const { c, reasons } of toEsc) { c.alert.escalatedAt = now; c.alert.escalationReason = reasons.join('; '); c.alert.escalationEmail = m.id; }
    sum.escalations += toEsc.length; sum.emails.push(m.id);
  }

  // 3b · Nobody on the leadership side took ownership: one reminder, once per cycle.
  const lh = s.leadershipAckHours == null ? 12 : s.leadershipAckHours;
  const toRe = lh > 0 ? state.cycles.filter((c) => active(c) && !c.completion && c.alert.escalatedAt && !c.alert.ownerAt
    && !c.alert.reEscalatedAt && now >= c.alert.escalatedAt + lh * HOUR) : [];
  if (toRe.length) {
    const m = queueEmail(state, now, {
      kind: 'escalation-reminder', to: leadershipTo(state), cc: away ? [] : [state.people.manager.email],
      refs: toRe.map((c) => c.id),
      subject: `Reminder: ${toRe.length} escalated task${toRe.length > 1 ? 's have' : ' has'} no owner`,
      text: `Leadership team,\n\nThese escalated items still have nobody handling them after ${lh}h:\n\n${toRe.map((c) => `${lineFor(state, c, now)}\n   Escalated ${fmt(c.alert.escalatedAt)}: ${c.alert.escalationReason}`).join('\n\n')}\n\nTake ownership on the Manager dashboard:\n${link(state, 'manager')}\n\nThis is the only reminder for each item.\n`,
    });
    for (const c of toRe) c.alert.reEscalatedAt = now;
    sum.escalations += toRe.length; sum.emails.push(m.id);
  }

  // 4 · Close the loop once: tell whoever was alerted that the item is now done.
  if (s.notifyResolution) {
    const done = state.cycles.filter((c) => c.completion && c.alert.managerAt && !c.alert.resolvedNoticeAt);
    if (done.length) {
      const escalated = done.some((c) => c.alert.escalatedAt);
      const m = queueEmail(state, now, {
        kind: 'resolved', to: away ? leadershipTo(state) : [state.people.manager.email],
        cc: !away && escalated ? state.people.leadership.map((p) => p.email) : [],
        refs: done.map((c) => c.id),
        subject: `Resolved: ${done.length} previously pending task${done.length > 1 ? 's' : ''}`,
        text: `Closed after alert:\n\n${done.map((c) => `• ${(empById(state, c.assignee) || {}).name} — ${(taskById(state, c.taskId) || {}).name} (due ${c.dueDate}) completed ${fmt(c.completion.at)}${c.completion.ticketId ? `, ticket ${c.completion.ticketId}` : ''}${c.alert.ownerAt ? ` · owned by ${c.alert.ownerBy}` : ''}`).join('\n')}\n`,
      });
      for (const c of done) c.alert.resolvedNoticeAt = now;
      sum.resolved = done.length; sum.emails.push(m.id);
    }
  }

  // Record manual runs always (proves idempotency); automatic ticks only when they did something.
  if (trigger === 'manual' || sum.created || sum.emails.length) state.runs.push(sum);
  if (state.runs.length > 300) state.runs.splice(0, state.runs.length - 300);
  return sum;
}

/** Earliest future moment at which the automation would do something new. */
function nextEventTime(state, now) {
  const s = state.settings;
  const t = [];
  const today = ymd(now);
  for (let i = 0; i < 8; i++) {
    const d = addDays(today, i);
    if (isWorking(state, d)) t.push(dateAt(d, s.reminderTime));
  }
  for (const c of state.cycles) {
    if (c.completion || !(taskById(state, c.taskId) || {}).active) continue;
    const a = c.alert;
    t.push(dateAt(c.opensDate), c.deadline);
    if (!a.managerAt) t.push(c.deadline + s.graceMinutes * MIN);
    if (!a.escalatedAt) {
      if (a.managerAt && !a.ackAt) t.push(a.managerAt + s.ackHours * HOUR);
      t.push(c.deadline + s.resolveHours * HOUR);
    } else if (!a.ownerAt && !a.reEscalatedAt) {
      const lh = s.leadershipAckHours == null ? 12 : s.leadershipAckHours;
      if (lh > 0) t.push(a.escalatedAt + lh * HOUR);
    }
  }
  const fut = t.filter((x) => x > now);
  return fut.length ? Math.min(...fut) : null;
}

/** Advance simulated time, running the scheduler at every event in between. */
function advance(state, from, to, trigger = 'time-travel') {
  let t = from, guard = 0;
  const runs = [];
  while (guard++ < 1000) {
    const ev = nextEventTime(state, t);
    if (ev == null || ev > to) break;
    t = ev;
    runs.push(runAutomation(state, t, { trigger }));
  }
  runs.push(runAutomation(state, to, { trigger }));
  return runs;
}

/* ---------------------------------------------------------------- views -- */
function view(state, now) {
  const cycles = state.cycles.map((c) => {
    const t = taskById(state, c.taskId);
    return { ...c, status: status(c, now), stage: stage(c), taskName: (t || {}).name, freqDays: (t || {}).freqDays, taskActive: !!(t || {}).active, expected: (t || {}).expected };
  });
  const team = state.employees.map((e) => {
    const mine = cycles.filter((c) => c.assignee === e.id && c.taskActive);
    const overdue = mine.filter((c) => c.status === 'overdue');
    const last = mine.filter((c) => c.completion).sort((a, b) => b.completion.at - a.completion.at)[0];
    return {
      ...e,
      open: mine.filter((c) => c.status === 'open').length,
      overdue: overdue.length,
      oldestOverdue: overdue.length ? Math.min(...overdue.map((c) => c.deadline)) : null,
      lastDone: last ? last.completion.at : null,
    };
  });
  return { cycles, team, nextEvent: nextEventTime(state, now) };
}

module.exports = {
  MIN, HOUR, DAY, ymd, dateAt, addDays, dow, fmt, dur, isWorking, nextWorking,
  firstNominal, nextNominal, generateCycles, status, stage, complete, acknowledge,
  runAutomation, nextEventTime, advance, view, link, takeOwnership, awayUntil, leadershipTo, ACK_ACTIONS, TICKET_RE,
};
