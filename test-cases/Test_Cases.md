# Test Cases — Verified Results (2026-12-18)

All eight assignment tests were demonstrated live in the workbook.
Final self-test run: 2026-12-18 12:34 IST — **8 PASS / 0 READY / 0 FAIL**
(see the workbook's `Test_Log` sheet).

| # | Test | Live evidence |
|---|---|---|
| 1 | Recurring cycle logic | Portal Task A completed 12:19 IST; next cycle `TASK-002-20261219` due 2026-12-25 (7-day cycle, inclusive due date). |
| 2 | Single-point completion | Completion done entirely from `Employee_Report` (Ticket ID column + Mark Complete checkbox); `Completion_Log` recorded it once. |
| 3 | Daily task without Ticket ID | Blank-Ticket-ID portal tick rejected with on-sheet message, nothing logged. Daily task completed checkbox-only 12:21 IST; proof records identity + timestamp; next cycle due 2026-12-19. |
| 4 | Same-day manager alert | Portal Task A made overdue (due 2026-12-17) via demo helper; daily check sent one manager alert email, received 12:23 IST; `Escalation_Log` row created. |
| 5 | Manager acknowledgement | Acknowledgement ticked on `Manager_Dashboard` 12:26 IST; timestamp stored in `Escalation_Log`; escalation remained possible. |
| 6 | Leadership escalation | One leadership escalation email received 12:28 IST; `Escalation_Log` marked Sent, acknowledgement intact. |
| 7 | Escalation timing / SLA | With SLA = 2 days and due date 2026-12-17, no escalation fired on 2026-12-18 (SLA date 2026-12-19). Elapsed time was then simulated by temporarily shortening the SLA to 1 day on the same cycle, escalation fired immediately, and the SLA was restored to 2. The escalation email body therefore says "1-day SLA". |
| 8 | No duplicates | Two extra daily-check runs sent 0 alerts / 0 escalations; logs unchanged (2 completions, 1 escalation row, all Cycle IDs unique). |

Notes:

- Manager and leadership emails in `Config` point to the author's own
  Gmail for the demo, so evaluator demo runs email the author, not
  real leadership.
- Employee emails in `Task_Master` are `example.com` placeholders.
- The workbook state is intentionally left as test evidence; demo
  data was not reset after verification.
