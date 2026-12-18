# Allo Innoware — AI Operations / Founder's Office

## Recurring Task Tracking, Pending Reports & Escalation Automation

A working Google Sheets + Google Apps Script prototype. Google Sheets is the
only operating interface — there is no website and no paid API.

**Live prototype:** https://docs.google.com/spreadsheets/d/1v9-lBoQBefWnIrwRxU6A028ghe8gVqj9sIW6vmhl614/edit

**Verified:** all 8 assignment tests demonstrated live on 2026-12-18
(final self-test run 12:34 IST: 8 PASS). See `test-cases/Test_Cases.md`
and the workbook `Test_Log` sheet. To try it, use the **AI Operations**
menu in the sheet (demo helpers, Run daily check now, Run self-tests).

**Deliverable in this package**

| File | What it is |
|---|---|
| `apps-script/Code.gs` | Complete copy-paste-ready Apps Script. Running `setupPrototype` builds every sheet, the dummy tasks, formulas, formatting and validations. |
| `README.md` | This guide: architecture, exact columns, setup, authorisation, demo script for all 8 tests, design decisions and viva notes. |

---

## 1. Architecture

```text
                         ┌──────────────────┐
                         │      Config      │  manager / leadership email,
                         │                  │  SLA days, alert hour
                         └────────┬─────────┘
                                  │ read by script
┌──────────────┐   generates   ┌──▼───────────────┐   tick + Ticket ID
│ Task_Master  │ ────────────► │ Employee_Report  │ ◄──────── Employee
│ (source of   │               │ (single place to │
│  truth)      │ ◄──────────── │  complete work)  │
└──────┬───────┘  next cycle   └──────────────────┘
       │                              │
       │                              ▼ appends once per Cycle ID
       │                       ┌──────────────────┐
       │                       │  Completion_Log  │
       │                       └──────────────────┘
       │ due / overdue
       ▼
┌──────────────┐   one alert   ┌──────────────────┐   tick to acknowledge
│ Escalation_  │ ────────────► │ Manager_Dashboard│ ◄──────── Manager
│ Log          │ ◄──────────── │ KPIs + summary + │
└──────┬───────┘  ack stored   │ alerts           │
       │ unresolved past SLA   └──────────────────┘
       ▼
 Leadership email (once per cycle)        Manager email (once per cycle)
```

**Core idea — Cycle ID is the idempotency key.** Every recurring occurrence
gets a unique ID such as `TASK-002-20261213` (Task ID + cycle start date).
Completion, manager alert and leadership escalation are each allowed
**once per Cycle ID**, which is what makes the whole automation safe to
re-run without duplicates.

### Operating rules (the decisions behind the prototype)

1. **Due Date = Current Cycle Start + Frequency − 1** (inclusive cycle).
   A 1-day task starting today is due today; a 7-day task starting
   1 Jan is due 7 Jan; a 30-day task starting 1 Jan is due 30 Jan.
2. **Completion opens the next cycle the day after completion**, so a daily
   task completed today is next due tomorrow and a 7-day task completed
   today is next due in 7 days. No drift, no backlog of missed cycles.
3. **Employees work from one place only: `Employee_Report`.** It is a
   generated view of `Task_Master`, so entries are never duplicated.
   The only editable columns are the yellow ones: *Ticket ID / Completion
   Update* and *Mark Complete*.
4. **Portal tasks** require a Ticket ID as proof; a blank Ticket ID is
   rejected with an on-sheet message.
5. **Daily task** needs no Ticket ID. Ticking the checkbox records the
   timestamp and who ticked it (signed-in email, falling back to the
   assigned employee) as the proof. An optional short update can be typed
   in the same yellow column. This was chosen over a Google Form because a
   form would create a second place to update and a second list to
   reconcile; the checkbox keeps single-point completion.
6. **Manager alert:** the daily check (default 6 PM) emails the manager
   **once per cycle** when a task is due that day or overdue — i.e. a
   same-day alert on the due date itself, not days later. Multiple tasks
   are combined into one email.
7. **Manager acknowledgement:** the manager ticks a checkbox on
   `Manager_Dashboard`; the timestamp is stored in `Escalation_Log`.
   Acknowledgement is tracked, but it does **not** cancel escalation —
   only completing the task resolves it. (An acknowledged-but-unfinished
   task is exactly what leadership should still hear about.)
8. **Leadership escalation:** if a task is still unresolved
   `ESCALATION_SLA_DAYS` (default **2**) after its due date, leadership
   gets **one** escalation email per cycle.
9. **Idempotency:** `Completion_Log` and `Escalation_Log` are checked by
   Cycle ID before anything is written or emailed, a script lock prevents
   overlapping runs, and alert/escalation "sent" flags are only set after
   the email actually sends. Running any function twice changes nothing
   the second time.

---

## 2. Exact sheet structures

`setupPrototype` creates all of these automatically. Columns marked
**(formula)** or **(script)** should not be typed over.

### Config
| Column | Notes |
|---|---|
| Setting | `COMPANY_NAME`, `MANAGER_EMAIL`, `LEADERSHIP_EMAIL`, `ESCALATION_SLA_DAYS`, `ALERT_HOUR`, `SEND_EMAILS` |
| Value | Yellow — fill in the two emails. For the demo, your own email works for both. |
| Notes | Explanation of each setting. |

### Task_Master (source of truth)
| # | Column | Notes |
|---|---|---|
| A | Task ID | e.g. `TASK-001` |
| B | Task Name | |
| C | Assigned Employee | |
| D | Employee Email | Replace the `example.com` placeholders with real emails. |
| E | Frequency (Days) | 1, 7, 15, 30 … |
| F | Task Type | Dropdown: `Daily Update` / `Portal` |
| G | Required Completion Proof | Dropdown: `Checkbox confirmation` / `Ticket ID` |
| H | Current Cycle Start | Date the current cycle began. |
| I | Due Date | **(formula)** `=H+E-1` |
| J | Status | **(formula)** Upcoming / Pending / Due Today / Overdue / Inactive |
| K | Active | Checkbox. Untick to pause a task. |
| L | Cycle ID | **(formula)** `Task ID + cycle start date` |
| M | Last Completed At | **(script)** timestamp of the last completion. |

### Employee_Report (the employees' single operating location)
| # | Column | Notes |
|---|---|---|
| A | Employee | Sorted employee-wise, then by due date. |
| B | Task ID | |
| C | Task Name | |
| D | Cycle ID | |
| E | Due Date | |
| F | Task Status | Overdue = red, Due Today = amber. |
| G | Required Completion Proof | Tells the employee what to provide. |
| H | Ticket ID / Completion Update | **Yellow input.** Ticket ID for portal tasks; optional note for the daily task. |
| I | Mark Complete | **Yellow checkbox.** Ticking it completes the cycle. |
| J | Completion Action / Result | Script feedback, e.g. "Enter the Ticket ID, then tick again." |
| K | Employee Email | Identification. |

### Completion_Log (append-only audit trail)
Task ID · Cycle ID · Employee · Completion Date and Time ·
Ticket ID or Proof · Completion Status · Completed By · Task Name

### Manager_Dashboard
- KPI block (live formulas over `Task_Master` / `Escalation_Log`):
  Total Active Tasks, Pending Tasks, Overdue Tasks, Due Today,
  Manager Alert Status, Escalation Status.
- Employee-wise Pending Summary: Employee · Pending · Overdue · Total Open
  (one formula row per employee).
- Manager Alerts, Acknowledgement & Escalation table:
  Task ID · Employee · Due Date · Manager Alert Status ·
  **Manager Acknowledgement (yellow checkbox)** · Acknowledged At ·
  Escalation Status · Cycle ID.

### Escalation_Log
Task ID · Cycle ID · Employee · Due Date · First Alert Date ·
Manager Acknowledgement · Manager Acknowledged At · Escalation Date ·
Leadership Notification Status · Resolution Status ·
Last Manager Alert Date · Task Name

### Test_Log
Written by *Run self-tests*: Test # · Test Case · Expected Result ·
Actual / Evidence · Result (PASS / READY / BLOCKED) · Checked At ·
How to Demonstrate.

### Instructions
Plain-language operating instructions inside the sheet itself.

### Dummy data created by setup
| Task | Employee | Frequency | Proof | Due |
|---|---|---|---|---|
| Daily Operations Update | Employee A | 1 day | Checkbox confirmation | Today |
| Portal Task A | Employee B | 7 days | Ticket ID | Tomorrow |
| Portal Task B | Employee C | 15 days | Ticket ID | In 5 days |
| Portal Task C | Employee D | 30 days | Ticket ID | In 10 days |

Starts are staggered relative to the setup date so the demo opens cleanly.

---

## 3. Setup (about 5 minutes)

1. Create a blank Google Sheet. Name it, for example,
   **Allo Innoware — AI Operations Manager**.
2. **File → Settings → Time zone:** set to **(GMT+05:30) India Time – Kolkata**
   (or your local zone). This makes "due today" and the 6 PM check correct.
3. **Extensions → Apps Script.** Delete the placeholder code, paste the
   whole of `Code.gs`, and save (Ctrl/Cmd + S). Name the project
   `AI Operations Automation`.
4. In the function dropdown choose **`setupPrototype`** and click **Run**.
5. **Authorise:** Google asks for permission to edit the spreadsheet, send
   email as you, and run triggers. Choose your account → *Advanced* →
   *Go to AI Operations Automation (unsafe)* → *Allow*. The "unsafe"
   wording is Google's standard warning for your own unverified script;
   it is your code running on your sheet.
6. Back in the sheet, an **AI Operations** menu has appeared. All sheets,
   dummy tasks and formatting are already built.
7. On **Config**, set:
   - `MANAGER_EMAIL` → your email (demo) or the real manager's.
   - `LEADERSHIP_EMAIL` → your email (demo; subject line distinguishes it)
     or leadership's.
   - `ESCALATION_SLA_DAYS` → `2` (default).
8. **AI Operations → Install automatic triggers.** Approve permissions
   again if asked. This installs:
   - an edit trigger (completion ticks + acknowledgements),
   - a 9 AM refresh of the report and dashboard,
   - a daily alert/escalation check at `ALERT_HOUR` (default 6 PM).
9. Optional but recommended for a real rollout: share `Employee_Report`
   with employees and protect the other sheets
   (**Data → Protected sheets and ranges**), and replace the placeholder
   employee emails in `Task_Master`.

> Re-running `setupPrototype` is safe: it repairs headers/formulas and
> never overwrites existing tasks, logs or config values.

### Adding a real task later
Add a row in `Task_Master` (Task ID, name, employee, email, frequency,
type, proof, cycle start, tick **Active**), then
**AI Operations → Refresh employee report + dashboard**. Due Date, Status
and Cycle ID fill themselves in.

---

## 4. Daily workflow

**Employee (30 seconds):** open `Employee_Report`, find your name.
Portal task → type the Ticket ID, tick *Mark Complete*.
Daily task → optionally type a short update, tick *Mark Complete*.
The row immediately becomes the next cycle with its new due date.

**Manager:** open `Manager_Dashboard` for counts and the employee-wise
summary. When an alert email arrives, tick *Manager Acknowledgement*
against that task.

**Leadership:** only receives an email when a task is still unresolved
after the SLA. Nothing to do in the sheet.

**Automation:** 9 AM refresh; 6 PM same-day manager alerts + SLA
escalations; every completion, alert, acknowledgement and escalation is
logged with a timestamp.

---

## 5. Demonstrating the 8 assignment tests

Run them in this order; it tells a clean story. Before starting:
**AI Operations → Demo helpers → Reset demo data**, confirm both Config
emails point at an inbox you can show, then
**AI Operations → Run self-tests** and open `Test_Log` (logic tests show
PASS; email tests show READY until demonstrated).

### Test 1 — Recurring cycle logic
Note Portal Task A's due date in `Task_Master`. On `Employee_Report`,
enter a Ticket ID (e.g. `TKT-1001`) and tick *Mark Complete*.
**Expected:** `Completion_Log` gains one row; `Task_Master` shows a new
Cycle ID, cycle start = tomorrow, due date = 7 days after completion;
`Employee_Report` shows the new cycle as Upcoming.
Repeat with the 15-day and 30-day tasks if asked — same logic, different
frequency.

### Test 2 — Single-point completion
Show that `Employee_Report` lists every active task exactly once,
employee-wise, and that the two yellow columns are the only inputs.
Point out that `Task_Master`, logs and dashboard update themselves —
the employee never edits them, so nothing is duplicated.

### Test 3 — Daily task completion without Ticket ID
Leave the Ticket ID column blank for *Daily Operations Update* and tick
*Mark Complete*.
**Expected:** accepted. `Completion_Log` proof reads
"Daily update confirmed (checkbox) by …" with timestamp and identity;
next cycle is due tomorrow.
**Negative check:** tick a portal task with a blank Ticket ID — it is
rejected with an on-sheet message and nothing is logged.

### Test 4 — Same-day manager alert
**AI Operations → Demo helpers → Make Portal Task A overdue**, then
**Run daily check now**.
**Expected:** one manager email arrives listing Portal Task A;
`Escalation_Log` gains a row with today's First Alert Date;
`Manager_Dashboard` shows the open alert.
(In production this runs automatically at 6 PM on the due date itself.)

### Test 5 — Manager acknowledgement
On `Manager_Dashboard`, tick *Manager Acknowledgement* for Portal Task A.
**Expected:** `Escalation_Log` shows Acknowledgement = Yes with a
timestamp; the dashboard shows Acknowledged At. Explain that
acknowledgement is recorded but does not cancel escalation.

### Test 6 — Leadership escalation
**AI Operations → Demo helpers → Make Portal Task A escalation-ready**
(this simulates the SLA having elapsed), then **Run daily check now**.
**Expected:** a leadership escalation email arrives;
`Escalation_Log` shows Escalation Date = today and Leadership
Notification Status = Sent; dashboard Escalation Status updates.

### Test 7 — Escalation timing and SLA
Show `ESCALATION_SLA_DAYS = 2` on Config and the `Test_Log` row proving:
due 5 Jan → no escalation on 6 Jan → escalation on 7 Jan.
Optionally change the SLA to `0`, reset, and show escalation becomes
immediate; then restore `2`. Also show that completing the task before
the SLA marks the escalation **Resolved / Not Required** and no
leadership email is sent.

### Test 8 — No duplicate cycles or alerts
Run **Run daily check now** twice more.
**Expected:** both runs report "Manager alerts sent: 0. Leadership
escalations sent: 0." No new rows in either log, no new emails.
Ticking *Mark Complete* for an already-completed cycle is likewise
refused. Finish with **Run self-tests** — all 8 rows should now read PASS.

**Screenshots worth capturing for submission:** `Employee_Report` before/
after completion, `Completion_Log`, the manager alert email,
`Manager_Dashboard` with acknowledgement ticked, the leadership
escalation email, `Escalation_Log`, and `Test_Log` with 8 × PASS.

---

## 6. Design decisions & limitations (viva-ready)

- **Why formulas for Due Date / Status / Cycle ID?** They can never go
  stale or disagree with the cycle start, even after manual edits.
  The script handles events (completion, email, escalation); formulas
  handle state.
- **Why one consolidated email?** One alert per cycle, listing all
  affected tasks, prevents inbox spam and makes "no duplicates"
  demonstrable.
- **Why doesn't acknowledgement stop escalation?** Acknowledgement proves
  the manager saw it; escalation is about the work still being undone
  after the SLA. Conflating the two would let a tick hide a stuck task.
- **Identity:** `Completed By` uses the signed-in Google account when
  available. In a shared-sheet demo where one account does everything, it
  falls back to the assigned employee — say this out loud rather than
  letting an evaluator discover it.
- **Ticket ID validation** checks presence, not existence in the portal.
  Verifying against the real portal would need its API; the Cycle ID +
  Ticket ID pair in `Completion_Log` is the audit hook for that later.
- **Email limits:** Gmail/Apps Script daily quotas (100–1,500/day
  depending on account) are far above this prototype's volume because
  alerts are once per cycle and consolidated.
- **Scale:** one row per recurring task and generated views work well to
  hundreds of tasks. Beyond that, the same Cycle ID design ports cleanly
  to a database; the sheet remains the interface.
- **Security:** protect all sheets except the yellow input columns,
  share `Employee_Report` only with employees and the dashboard only
  with managers, and keep Config emails under admin control.

## 7. Troubleshooting

| Symptom | Fix |
|---|---|
| No "AI Operations" menu | Reload the sheet after pasting the script; run `setupPrototype` once from the editor. |
| "This app isn't verified" | Normal for your own script: Advanced → Go to project → Allow. |
| Daily check sends nothing | Check `MANAGER_EMAIL` / `LEADERSHIP_EMAIL` on Config and `SEND_EMAILS = TRUE`. The toast tells you what is missing. |
| Alert already sent, want to demo again | Demo helpers → Reset demo data, then repeat the test. |
| Dates look off by a day | Set the spreadsheet time zone (File → Settings) and re-run setup. |
| Ticking a checkbox does nothing | Run *Install automatic triggers*; meanwhile *Process completions now* in the menu does the same job manually. |
