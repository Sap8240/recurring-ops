# Recurring Ops: Google Sheets automation

**A Google Sheet that tracks recurring tasks, emails reminders and escalates missed deadlines by itself.** Nobody has to chase anyone manually.

![Google Sheets](https://img.shields.io/badge/Google%20Sheets-automation-34A853?logo=googlesheets&logoColor=white)
![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-V8-4285F4?logo=google&logoColor=white)
![Tests](https://img.shields.io/badge/tests-10%2F10%20%C2%B7%2098%20Sheet%20checks-brightgreen)
![License](https://img.shields.io/badge/license-MIT-blue)

Teams run on recurring work: daily updates, weekly reports, monthly portal tasks. The hard part is noticing what *didn't* happen. This Sheet covers the whole loop:

> task becomes due → employee completes it in one place → the cycle closes and the next one is scheduled → missed deadlines are detected → the manager gets one alert → unresolved items escalate to leadership → leadership takes ownership → everyone is told when it's resolved.

There is no server to run and no app to install. You need a Google account and one pasted script.

## Try the demo (5 minutes)

**[Make your own copy of the demo Sheet](https://docs.google.com/spreadsheets/d/1RU87GrbiXHU2WjaIId1Ze4XsTPfXqlm1dvfiliuEWJg/copy)** on a computer, then follow its **Start here** tab. You complete a task as an employee, acknowledge an alert as the manager, and fast-forward time to watch a missed task escalate.

- Just looking, or on a phone? **[View the demo](https://docs.google.com/spreadsheets/d/1RU87GrbiXHU2WjaIId1Ze4XsTPfXqlm1dvfiliuEWJg/edit)**. The menu that runs it only appears on a computer.
- Everyone in the demo is made up, and it never sends email: it does not ask for that permission. Messages go to its **Email Log** tab instead.
- Google shows an "unverified" warning because the script in your copy belongs to you. It asks to work with that one Sheet, show its menus and run in the background.

## Set it up (about 5 minutes)

1. Create a new Google Sheet and open **Extensions → Apps Script**.
2. Replace the default code with the whole of [`sheets/dist/RecurringOps.gs`](sheets/dist/RecurringOps.gs) and save.
3. Reload the Sheet and choose **Recurring Ops → Set up / repair (run this first)**. Authorize it when Google asks, then run it again.
4. Optional: choose **Recurring Ops → ▶ Start / restart the demo** to fill every tab with a 4-day demo history and a guided tour.

The [full guide](sheets/README.md) covers the authorization screen, time zone, going live with real emails, and a walkthrough of the tests.

## What runs automatically

A time trigger checks the Sheet every 15 minutes. All times can be changed in **Settings**.

| When | What happens |
|---|---|
| 10:00 | One reminder email per employee per working day, listing their open items. |
| Cutoff (18:00) | The item becomes overdue. |
| Cutoff + 30 min | One digest email to the manager. |
| Alert + 4 h | If the manager has not acknowledged, it **escalates to leadership**. |
| Cutoff + 24 h | If the task is still open, even after acknowledgement, it **escalates to leadership** with the manager in cc. |
| Escalated + 12 h | If nobody in leadership has taken ownership, one reminder is sent. |
| On completion | The next cycle is scheduled. If the item had been alerted, one "resolved" note is sent. |
| Manager away | Missed tasks go straight to leadership, plus an optional cover contact. |

## The tabs

| Tab | Purpose |
|---|---|
| **My Tasks** (one per employee) | Type a Ticket ID or a short update, tick **Done**. This is the only place an employee works. |
| **Manager** | Counts, a *Needs attention* list with **Acknowledge**, the team table and the alert log. |
| **Task Master** | The recurring tasks: assignee, frequency, proof type, cutoff and first due date. |
| **Employees / Settings** | People, emails, SLA times, working days and email delivery mode. |
| **Cycles / Completions / Email Log / Run Log** | A full record of every cycle, completion, email and automation run. |
| **Tests** | Results of the test cases, run inside the Sheet. |

## How it works

- **No duplicate emails.** Every cycle has a fixed ID (`<task>@<scheduled date>`) and stores when each alert was sent. Running the automation again never repeats one.
- **One entry updates everything.** Ticking Done updates the cycle, the completion log, the manager view and the task list. Blank, invalid or reused Ticket IDs are rejected.
- **Schedules don't drift.** Due dates that land on a non-working day move to the next working day, while the underlying schedule stays fixed.
- **Demo clock.** Jump forward by hours, days or to the next event to watch the whole flow in a minute.

**Built with:** JavaScript, Google Apps Script (SpreadsheetApp, MailApp, time and on-edit triggers, LockService, PropertiesService).

## For developers

The rules live in plain JavaScript files, which are bundled into one Apps Script file. Node.js 18+ is only needed if you want to change the code or run the tests. There are no packages to install.

```
npm test               # 10 test cases against the engine
npm run test:sheets    # rebuild, then 98 checks against a mock of Apps Script
npm run build:sheets   # rebuild sheets/dist/RecurringOps.gs
```

```
sheets/dist/RecurringOps.gs   the file you paste into Apps Script (generated)
sheets/Sheets.gs              tabs, menus, triggers and email
sheets/build.js               bundler
sheets/test-local.js          tests against a mock of Apps Script
src/engine.js                 cycles, completion, SLA and escalation rules
src/seed.js, src/showcase.js  demo data
src/tests.js                  the test cases
```

## License

[MIT](LICENSE) © Saptarshi Kayal
