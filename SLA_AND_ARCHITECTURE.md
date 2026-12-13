# System Architecture, Daily Completion Method & Escalation SLA Design

## 1. Google Sheet Structure (6 Tabs)

| Tab | Audience | Purpose | Key Design Choice |
| :--- | :--- | :--- | :--- |
| **`Employee_Pending_View`** | Employees (`A–D`) | **Single operating interface.** Lists currently actionable tasks (`Due Soon`, `Due Today`, `Overdue`, `Manager Alerted`, `Escalated`) with inline completion columns (`Ticket ID / Proof`, `Daily Done?`, `Notes`). | Materialized/synced by Apps Script rather than dynamic `FILTER()` formulas so inline user inputs never misalign when rows shift. Includes an Employee Filter dropdown in `B2`. |
| **`Manager_Dashboard`** | Operations Manager | **Single-pane visibility & acknowledgement.** Live `COUNTIFS` KPI cards, per-employee workload table, and active alerts table with `Manager Ack?` checkboxes (`Col J`) and action notes (`Col M`). | Manager never needs to inspect individual employees or dig through raw logs; acknowledging updates both `Escalation_Log` and `Task_Master`. |
| **`Task_Master`** | Ops Admin / System | Source of truth for all recurring tasks: frequency (`DAILY`, `EVERY_N_DAYS`), interval (`1, 7, 15, 30`), schedule anchor (`WORKING_DAY`, `DUE_DATE`, `COMPLETION_DATE`), action window days, cutoff time, proof validation regex, and idempotency guards. | Stores `L1 Alert Sent Cycle`, `L2 Escalated Cycle`, and `Manager Ack Cycle` directly on each task row for O(1) duplicate prevention. |
| **`Completion_Log`** | Audit / System | Immutable append-only ledger of every completed cycle (`CMP-0001+`), recording `Completed At`, `Completed By`, `Ticket ID / Proof`, `Completion Channel`, `SLA Result`, and rolled-over `Next Cycle ID` + `Next Due Date`. | Prevents double-completion via `hasCompletionForCycle_()` check + `LockService.getScriptLock()`. |
| **`Escalation_Log`** | Audit / System | Stateful ledger of all L1 Manager Alerts and L2 Leadership Escalations keyed by `Idempotency Key` (`TaskID|CycleID|Level`), tracking `Manager Ack`, `Ack By/At`, and `Resolution Status` (`Open` → `Resolved`). | Automatically flips to `Resolved` with `Resolved At` timestamp the moment the underlying task is completed. |
| **`Config`** | Ops Admin | Centralized settings: `TIMEZONE` (`Asia/Kolkata`), `WORKING_DAYS`, `HOLIDAYS`, `DEFAULT_MANAGER_EMAIL`, `LEADERSHIP_EMAILS`, SLA timing thresholds, `WEBHOOK_SECRET`, and `DRY_RUN_EMAILS`. | Zero hardcoded thresholds or emails in code. |

---

## 2. Single-Point Updating & Recurrence Logic

### Why Single-Point Updating Never Breaks
- Employees open **only `Employee_Pending_View`**.
- Entering a `Ticket ID` in **Column I** (or checking **Column J** for daily tasks) triggers an installable `onEditHandler(e)` protected by `LockService.getScriptLock()`.
- In one atomic transaction, `completeTaskCycle_()` validates the proof, writes to `Completion_Log`, auto-resolves open alerts in `Escalation_Log`, increments `Current Cycle Num` (`C001 → C002`), calculates `Next Due Date` in `Task_Master`, and refreshes `Employee_Pending_View` so the completed task disappears until its next cycle enters `Window Days`.

### Recurrence Calculation Rules
- **Daily (`WORKING_DAY`)**: Advances to the next configured working day (`Mon–Sat` by default, skipping Sundays and `HOLIDAYS` in `Config`). If a past-due daily cycle is cleared late on a subsequent day, it advances cleanly to the next working day after `max(dueDate, today)` so the employee does not get trapped in stale backlog loops.
- **7 / 15 / 30 Days (`DUE_DATE` anchor by default)**: Adds `Interval Days` to the scheduled `Current Due Date` (rolling forward if that date lands on a Sunday/holiday) so weekly/bi-weekly/monthly cadences do not drift when someone completes a task 1 day late. Optional `COMPLETION_DATE` anchor is supported per task for maintenance workflows.

---

## 3. Proposed Daily Task Completion Method (Test 3)

Daily operational updates (e.g., posting EOD status in a WhatsApp group) do **not** generate a portal Ticket ID. Requiring employees to take screenshots and upload files to Drive creates friction that leads to skipped updates.

### Recommended Hybrid Method (Zero-Dependency Day 1 + Mobile-Ready Upgrade)
1. **Primary Method (1-Click In-Sheet Confirmation + Optional Snippet):**
   - Employee posts the daily update in the WhatsApp group.
   - In `Employee_Pending_View`, Employee A clicks the **`Daily Done?` checkbox (Column J)** and optionally pastes a 1-line summary or WhatsApp message link in **Column I**.
   - `onEditHandler` automatically records `Completed By` (Google Workspace account / assignee), exact `Completed At` timestamp, and advances the cycle to the next working day.
2. **Optional Zero-Sheet-Visit Mobile Upgrade (Built into `Code.gs` via `doPost(e)`):**
   - Because WhatsApp updates happen on mobile, `Code.gs` exposes a `doPost(e)` JSON webhook authenticated by `WEBHOOK_SECRET`.
   - A lightweight Google Form (1 question: *"Posted WhatsApp Update?"* pre-filled for Employee A) or a WhatsApp automation bridge (e.g., Make/Zapier/WATI triggered by `#daily-update` in the group) POSTs `{ secret, taskId: "TSK-001" }` to the Apps Script Web App URL—closing the cycle and clearing `Employee_Pending_View` with **zero manual sheet opening**.

---

## 4. Escalation Timing / SLA Matrix & Reasoning (Test 7)

All timings operate in **`Asia/Kolkata` (IST)** and are configurable in `Config`:

| Task Category | Due Cutoff | Same-Day L1 Manager Alert | Manager Ack SLA | L2 Leadership Escalation (Unacknowledged) | L2 Leadership Escalation (Acknowledged, Still Unresolved) |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **Daily Tasks** | `18:00` same working day | **`18:30` same day** (`+30m` grace) | By **`10:30` next day** (`+16h` from L1) | **`10:30` next day** (`+16h` after L1) | **`13:00` next day** (`+19h` after cutoff) |
| **Portal Tasks (7d / 15d / 30d)** | `17:00` on due date | **`17:30` same day** (`+30m` grace) | Within **`24h`** of L1 (`17:30` Day+1) | **`+24h` after L1** (`17:30` Day+1) | **`+48h` after cutoff** (`17:00` Day+2) |

### Operational Reasoning Behind These Timings
1. **30-Minute Grace Buffer (`17:00 → 17:30`, `18:00 → 18:30`):** Prevents noisy false-positive manager alerts when an employee finishes at `17:08`, while guaranteeing the manager still receives the alert **on the same working day** before evening wrap-up.
2. **Dual-Path L2 Leadership Escalation (Unacknowledged vs. Unresolved):**
   - **Why unacknowledged escalates faster (`+16h` / `+24h`):** If the manager has not even acknowledged the L1 alert by the next morning standup (daily) or within 24 hours (portal), ownership has stalled and leadership needs visibility immediately.
   - **Why acknowledgement does NOT silence escalation indefinitely (`+19h` / `+48h`):** Manager acknowledgement confirms the manager saw the issue and is following up (buying an extra grace window), but if the underlying task still remains uncompleted past the hard SLA (`13:00` next day for daily; `48h` for portal), leadership is escalated so chronic blockers cannot be hidden behind repeated acknowledgements.
3. **Consolidated Digest Batching:** Scheduled checks run every 15 minutes (`runScheduledChecks`) and group all L1 items for a manager (or L2 items for leadership) in that run into **one digest email**, keeping inboxes clean.

---

## 5. Duplicate Alert & Duplicate Cycle Prevention (Test 8)

1. **Cycle-Scoped Idempotency Keys:** Every alert is keyed by `TaskID|CycleID|Level` (e.g., `TSK-004|TSK-004-C001|L1`). Before sending, `runScheduledChecks()` checks both `Task_Master` (`L1 Alert Sent Cycle` / `L2 Escalated Cycle`) and `Escalation_Log` (`Idempotency Key`). Repeated 15-minute trigger runs emit **0 duplicate emails** and **0 duplicate log rows**.
2. **Atomic Cycle Rollover + Completion Deduplication:** `completeTaskCycle_()` verifies `expectedCycleId === currentCycleId` and checks `Completion_Log` for an existing `Cycle ID` under `LockService.getScriptLock()`. Replaying an edit or webhook for an already-closed cycle returns `ALREADY_COMPLETED` with **0 duplicate completions** and **0 double-incremented cycles**.

---

## 6. Verification Summary (All 8 Required Test Cases)

Executed via `node tests/run_tests.js` against the live `apps-script/Code.gs` implementation:

- **Test 1 — Recurring cycle:** Completed `TSK-002` (7-day) → closed `TSK-002-C001`, rolled to `TSK-002-C002` due `+7` days (`2026-12-21`). Verified 15-day (`2026-12-29`) and 30-day (`2027-01-13`) rollovers too.
- **Test 2 — Single-point completion:** Single edit on `Employee_Pending_View` Col I (`TKT-7001`) logged `Completion_Log`, updated `Task_Master`, and cleared the pending row.
- **Test 3 — Daily task:** Completed `TSK-001` via 1-click checkbox + WhatsApp note AND via `doPost()` webhook; verified Sunday skip (`Sat Dec 19 → Mon Dec 21`).
- **Test 4 — Same-day manager alert:** Verified 0 alerts inside grace window (`17:15`), then same-day batched L1 digest email fired at `17:35` for `TSK-003` & `TSK-004`.
- **Test 5 — Manager acknowledgement:** Checked `Manager Ack?` + note in `Manager_Dashboard` for `TSK-003`; verified `Escalation_Log` & `Task_Master` recorded Ack, and subsequent `TKT-1509` completion auto-resolved the alert.
- **Test 6 — Leadership escalation:** Verified both L2 paths: unacknowledged `TSK-004` escalated at `+24h`, and manager-acknowledged-but-unresolved `TSK-005` escalated at `+48h`.
- **Test 7 — Escalation timing SLA:** Verified exact boundary enforcement (`17:15` = no alert; `17:35` = L1; `+20h` = no L2; `+24.5h` unacked = L2; `+25h` acked = no L2; `+48.5h` acked unresolved = L2).
- **Test 8 — No duplicate alerts or work:** Re-ran `runScheduledChecks()` 3 consecutive times and replayed `completeTaskCycle_()` on a closed cycle → 0 duplicate emails, 0 duplicate alerts, 0 duplicate completions.
