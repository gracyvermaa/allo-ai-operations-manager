# System Design

Google Sheets is the primary operating interface. There is no website
and no paid API — only Google Sheets, Apps Script, sheet formulas and
Gmail automation.

## Sheets

- `Config` — company name, manager/leadership email, escalation SLA
  days, daily alert hour, email on/off.
- `Task_Master` — single source of truth for recurring tasks. Due
  Date, Status and Cycle ID are formulas.
- `Employee_Report` — generated employee-wise pending report and the
  employees' single operating location. Only two inputs: Ticket ID /
  completion update, and the Mark Complete checkbox.
- `Completion_Log` — one audit row per completed cycle: who, when,
  and the proof (Ticket ID, or checkbox identity + timestamp).
- `Manager_Dashboard` — KPIs, employee-wise pending summary, manager
  alerts with acknowledgement checkbox and escalation status.
- `Escalation_Log` — one row per alerted cycle: first alert,
  acknowledgement, escalation date, leadership status, resolution.
- `Test_Log` — the 8 assignment tests with expected/actual evidence.
- `Instructions` — in-sheet operating guide.

## Key decisions

- **Inclusive due date:** Due Date = Current Cycle Start + Frequency
  − 1, so a 7-day cycle starting 1 Jan is due 7 Jan.
- **Cycle ID idempotency:** Cycle ID = Task ID + cycle start date.
  Completion, manager alert and leadership escalation are each
  allowed once per Cycle ID, so re-running automation creates no
  duplicate cycles, log rows or emails.
- **Proof:** portal tasks require a Ticket ID (blank is rejected,
  nothing logged); the daily task uses a timestamped checkbox with
  the signed-in user's identity instead of a form, preserving
  single-point completion.
- **Alerts:** the daily check (default 18:00) sends one consolidated
  manager email per cycle for due-today/overdue tasks. Alert and
  escalation "sent" flags are set only after the email actually sends.
- **Acknowledgement** records that the manager saw the alert; it does
  not cancel escalation. Only completion resolves a cycle.
- **Escalation:** unresolved tasks escalate to leadership once per
  cycle after the configurable SLA (default 2 days after due date).
- **Safety:** a script lock prevents overlapping runs; trigger
  installation replaces existing triggers for the same handlers;
  placeholder `example.com` addresses are never emailed.

## Triggers

- `handleEdit` — installable On edit trigger (completions and
  acknowledgements).
- `refreshAll` — daily time-based report/dashboard refresh.
- `runDailyCheck` — daily time-based alert/escalation check at the
  configured alert hour.

## Limitations

- Ticket ID presence is validated, not its existence in a real
  portal; the Cycle ID + Ticket ID pair is the audit hook for a
  future portal API check.
- Completed By falls back to the assigned employee if the signed-in
  email is unavailable.
- Gmail quotas and Sheets scale suit a small operations team;
  the Cycle ID design ports to a database behind the same interface.
