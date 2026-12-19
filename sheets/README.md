# Setup guide

How to install, demo and go live with the Recurring Ops Google Sheet. `build.js` bundles the rules in `src/` and the Sheets layer in `Sheets.gs` into the one file you paste.

## Install (about 5 minutes)

1. Create a new Google Sheet, e.g. *Recurring Task Tracker*.
2. Go to **Extensions → Apps Script**.
3. Open the default `Code.gs`, delete what's in it, and paste the **entire** contents of [`dist/RecurringOps.gs`](dist/RecurringOps.gs). Save (Ctrl+S).
4. Optional: in Apps Script, go to **Project Settings** and tick *Show "appsscript.json"*. Replace its contents with [`dist/appsscript.json`](dist/appsscript.json). This sets the time zone to Asia/Kolkata. Without this step, the script uses your account's time zone.
5. Go back to the Sheet and reload it. A **Recurring Ops** menu appears after a few seconds.
6. Choose **Recurring Ops → Set up / repair (run this first)**.
   - Google asks you to authorize the script. It needs to edit this spreadsheet, send email as you, and run triggers.
   - Because the script is your own and unverified, the warning screen needs **Advanced → Go to … (unsafe)**.
   - Run the menu item again after authorizing.

Setup does the following:
- creates all tabs and fills in the demo tasks (Daily, 7, 15 and 30 days for Employees A–D)
- installs two triggers: one runs every 15 minutes, the other captures edits
- starts a **demo clock at 09:00 today**

## Tabs

| Tab | Who | Purpose |
|---|---|---|
| **How it works** | Everyone | A written explanation of the process, the SLA and the reasoning behind it. |
| **Manager** | Manager | Counts at the top, then the *Needs attention* list: pick the **Action taken** and tick **Acknowledge**. Below that are the team table and an alert log showing whether each item was reviewed and then completed. |
| **My Tasks · A/B/C/D** | Each employee | The pending report. Type the **Ticket ID**, or the update you posted, into the yellow cell and tick **Done**. This is the only place an employee needs to update. |
| **Task Master** | Admin | Recurring tasks: assignee, frequency, proof type, cutoff and first due date. To add a task, add a row; the ID is filled in automatically. |
| **Employees / Settings** | Admin | People, emails, SLA times, working days, email delivery mode. |
| **Cycles / Completions / Email Log / Run Log** | System | Written by the script. They hold every cycle, completion, email and automation run. |
| **Tests** | Reviewer | Results of **Recurring Ops → Run the test cases**. |

## Demo the 8 test cases in the Sheet

| Test | What to do in the Sheet |
|---|---|
| 1 · Recurring cycle | In **My Tasks · B**, enter a Ticket ID and tick Done. In **Cycles**, the cycle shows *Done* and the next cycle (+7 days) appears as *Upcoming*. |
| 2 · Single-point completion | That single tick updates Cycles, Completions, the Manager tab and Task Master. Entering the same Ticket ID on D's tab is rejected and the error appears next to it. |
| 3 · Daily task | In **My Tasks · A**, type the update, click **Share ↗** (WhatsApp opens with the text), then tick Done. The proof is the text, the time and the person. |
| 4 · Same-day manager alert | Click **Demo clock → Jump to next event** until 18:30. The **Email Log** then contains a *manager-alert* naming the employee and the task. |
| 5 · Manager acknowledgement | On **Manager**, pick an action and tick Acknowledge. The alert log shows *Acknowledged*, and later *Completed* once the employee finishes. |
| 6 · Leadership escalation | Jump to the next event at 22:30. Any alert not acknowledged within 4 h is emailed to leadership. An acknowledged item that is still open 24 h after cutoff is escalated too. |
| 7 · SLA timing | Shown on the **How it works** tab. Times can be changed in **Settings**. |
| 8 · No duplicates | Run **Run automation now** several times. The toast says "nothing new" and the Email Log and Cycles don't grow. |

**Recurring Ops → Run the test cases** runs all the tests automatically (these 8 plus 2 extra) and writes 78 checks to the **Tests** tab. They run on a separate copy of the data, so your live data isn't touched.

## Demo mode

**Recurring Ops → ▶ Start / restart the demo** fills the Sheet with made-up people and a 4-day history, sets email to `Simulate`, and adds a **Start here** tab with a guided tour. **■ Stop background automation** removes the triggers.

If you share a demo copy with other people, use [`dist/appsscript.demo.json`](dist/appsscript.demo.json) as its manifest. It leaves out the permission to send email and limits the script to its own Sheet.

## Going live / real emails

1. In **Settings**, enter real manager and leadership emails. In **Employees**, enter real names and emails.
2. Set **Email delivery** to `Send`. Emails are sent from the spreadsheet owner's Gmail (consumer accounts have a limit of about 100 per day). Any `@example.com` address is skipped.
3. **Recurring Ops → Demo clock → Back to real time** returns to the live clock. From then on, the 15-minute trigger handles reminders, alerts and escalation by itself.
4. To share it: use **Share** and give **Editor** access to whoever needs to test it.

## Developer notes

```powershell
npm run build:sheets
```

This rebuilds `dist/RecurringOps.gs` after you edit `src/engine.js`, `src/seed.js`, `src/tests.js`, `src/showcase.js` or `sheets/Sheets.gs`.

```powershell
npm run test:sheets
```

This rebuilds the file and runs it against an in-memory mock of the Apps Script services. The mock covers setup, ticking Done, acknowledging, the demo clock, alerts and escalation, duplicate protection, real-email mode, Task Master edits and reset and the visitor demo: 98 checks in total.

The mock is strict about range sizes. It also converts text that looks like a date or number into a date or number unless the cell is formatted as plain text, the way Sheets does. Even so, it is a stand-in: the first run in a real Sheet is the final check.
