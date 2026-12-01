# Allo Innoware – AI Operations Manager

A simple, beginner-friendly Google Sheets + Google Apps Script prototype for recurring operational task tracking, single-point employee task completion, same-day manager alerts, manager acknowledgement, and next-working-day leadership escalations.

---

## 1. Project Files

```text
gas/
├── appsscript.json      # Apps Script manifest (Asia/Kolkata timezone, V8 runtime)
├── Code.gs              # Config, spreadsheet setup, custom menu, triggers, date/working-day helpers
├── TaskManager.gs       # Recurring cycle rollover, status updates, single-point completion, UI data
├── Notification.gs      # Manager alerts, manager acknowledgement, leadership escalations, email logging
├── Tests.gs             # Automated test suite for all 8 assignment test cases
├── Dashboard.html       # Simple Web App UI (Employee, Pending, Complete, Manager, Escalation)
├── Styles.html          # Clean, lightweight CSS styling
└── JavaScript.html      # Plain JavaScript frontend interactions via google.script.run

tests/
└── run_local_tests.js   # Local Node.js runner that verifies all .gs files and all 8 tests
```

---

## 2. Google Sheets Structure

When you run **Setup / Initialize Sheets** (or `setupSpreadsheet()`), the script creates and formats 7 tabs:

1. **`Task Master`**: Master configuration of all recurring tasks (ID, name, employee, email, frequency, completion type, due date/time, status, last completed date, next due date, active status, current cycle, cycle ID). Pre-populated with the 4 dummy tasks (`TASK-001` to `TASK-004`).
2. **`Employee Pending Tasks`**: Single-point employee operating interface. Employees see their assigned tasks sorted with `Overdue` first, enter either a **Ticket ID** (portal tasks) or **Daily Update** (WhatsApp confirmation), and tick **Submit Completion**.
3. **`Completion History`**: Immutable audit log (`COMP-0001`, etc.) automatically populated when a task is completed. Records who completed it, timestamp, Ticket ID or update proof, cycle number, previous/next due dates, and `Completed On Time` / `Completed Late`.
4. **`Manager Dashboard`**: Live KPI summary using standard Google Sheets formulas (`COUNTIF`, `COUNTIFS`, `UNIQUE`, `FILTER`) showing Active, Pending, Completed, Overdue, Awaiting Acknowledgement, Escalated counts, Employee-wise breakdown, and a live table of pending/overdue tasks.
5. **`Escalation Log`**: Tracks every alerted task cycle (`Cycle ID`), manager alert date, acknowledgement status/timestamp, leadership escalation date, escalation status (`Alert Sent - Awaiting Acknowledgement`, `Acknowledged - Task Still Pending`, `Escalated to Leadership`, `Task Completed After Alert`), notification count, and an **Acknowledge Alert** checkbox.
6. **`Settings`**: Key-value configuration table for Manager Email, Leadership Email, Working Days Mode (`MON-FRI` or `MON-SAT`), SLA timings, Web App URL, and `Send Real Emails` (`TRUE`/`FALSE`).
7. **`Email Log`**: Audit trail of every alert/escalation email attempt (including `SENT`, `LOGGED ONLY`, or `FAILED` errors).

---

## 3. Recurring Task & Escalation Logic

### Recurring Task Cycles
- **Daily tasks (`Daily`)**: Recur every **working day** (skipping weekends based on `Working Days Mode`: `MON-FRI` skips Sat/Sun; `MON-SAT` skips Sun only).
- **Interval tasks (`7 Days`, `15 Days`, `30 Days`)**: Recur strictly by **calendar days** (`+7`, `+15`, `+30`) from the cycle's due date (advancing by cycle steps if completed very late so the next due date is always in the future).
- **Cycle Lifecycle**:
  - Completing a task marks the current cycle `Completed`, writes one entry to `Completion History`, updates `Escalation Log` if alerted, and calculates `Next Due Date`.
  - Completed cycles cannot be submitted twice (enforced via status check, `Completion History` Cycle ID check, and `LockService`).
  - When `Next Due Date` arrives, `processRecurringTasks()` opens Cycle `N + 1` (`Pending`) once and only once.

### Daily Task Completion Method (No Ticket ID)
- For `Daily Operations Update`, employees do **not** enter a Ticket ID.
- In `Employee Pending Tasks` (or the Web UI **Complete Task** tab), they enter a short confirmation note (e.g., *"Shared daily ops update in the WhatsApp group"*) and tick **Submit Completion**.
- `Completion History` logs `N/A (Daily Update)` as the Ticket ID and saves their confirmation text + timestamp.

### SLA & Escalation Sequence (Configurable in `Settings`)
1. **Before Due Time**: Task is `Pending`.
2. **Same Day After Due Time** (`Due Time + Manager Alert Grace Minutes`, default `0` min):
   - Status flips to `Overdue`.
   - Manager receives **1 email alert** with task details, employee details, and an acknowledgement link/instruction.
   - `Escalation Log` records `Alert Sent - Awaiting Acknowledgement` (`Notification Count = 1`).
3. **Manager Acknowledgement**:
   - Manager acknowledges via the email link (if Web App is deployed), the Web Dashboard **Acknowledge** button, or by ticking **Acknowledge Alert** in `Escalation Log`.
   - Status updates to `Acknowledged - Task Still Pending` with timestamp.
4. **Next Working Day Escalation** (`Leadership Escalation Working Days = 1` at `10:00`):
   - If the task is still unresolved (not `Completed`) at or after the escalation threshold on the next working day, Leadership receives **1 escalation email** containing employee name, task name, original due date, manager alert date, manager acknowledgement status, days overdue, and current task status.
   - `Escalation Log` updates to `Escalated to Leadership` (`Notification Count = 2`).
   - Subsequent runs never send duplicate alerts or duplicate escalations for the same `Cycle ID`.

---

## 4. Setup Instructions (Google Sheets & Apps Script)

1. Create a new Google Sheet at [sheets.new](https://sheets.new).
2. Go to **Extensions → Apps Script**.
3. Copy the files from the `gas/` folder into your Apps Script project:
   - Replace `Code.gs` with `gas/Code.gs`.
   - Create script files (`+` → **Script**) for `TaskManager` (`gas/TaskManager.gs`), `Notification` (`gas/Notification.gs`), and `Tests` (`gas/Tests.gs`).
   - Create HTML files (`+` → **HTML**) for `Dashboard` (`gas/Dashboard.html`), `Styles` (`gas/Styles.html`), and `JavaScript` (`gas/JavaScript.html`).
   - In **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, and replace its contents with `gas/appsscript.json`.
4. Save all files (`Ctrl+S`), return to the Google Sheet, and refresh the browser tab.
5. Wait a few seconds for the **Allo Operations** menu to appear in the toolbar:
   - Click **Allo Operations → 1. Setup / Initialize Sheets**.
   - Grant Google authorization when prompted (click *Advanced → Go to ... (unsafe)* if using an unverified personal project, then *Allow*).
6. Click **Allo Operations → 2. Install Automation Triggers** (installs a 15-minute time trigger and an instant `onEdit` trigger without duplicates).
7. **(Optional) Deploy Web App UI**:
   - In Apps Script, click **Deploy → New deployment → Select type: Web app**.
   - Execute as: **Me**; Who has access: **Anyone with Google account** (or **Anyone** for easy demo testing).
   - Copy the deployed Web App URL and paste it into the `Settings` sheet (`Web App URL`, cell `B10`) so Manager Alert emails include a clickable acknowledgement link.

---

## 5. Configuring Emails & SLA

- **Employee Emails**: Edit Column D (`Employee Email`) in the **`Task Master`** sheet.
- **Manager & Leadership Emails**: Edit `Manager Email` (`B3`) and `Leadership Email` (`B5`) in the **`Settings`** sheet.
- **SLA Values**: Edit `Working Days Mode` (`B6`), `Manager Alert Grace Minutes` (`B7`), `Leadership Escalation Working Days` (`B8`), and `Leadership Escalation Time` (`B9`) in the **`Settings`** sheet.

---

## 6. Running the 8 Tests

### Option A: Inside Google Sheets (Apps Script)
1. Click **Allo Operations → Run All 8 Assignment Tests** (or run `runAllTests()` in the Apps Script editor and inspect **Execution log**).
2. All 8 tests run on isolated `TEST-*` tasks with simulated timestamps and automatically clean up `TEST-*` rows afterward without touching your real tasks or `Completion History`.
3. To manually inspect an overdue alert on the dummy tasks, click **Allo Operations → Simulate Overdue Task (Demo)**, and later click **Allo Operations → Reset Demo Data (Safe)**.

### Option B: Locally via Node.js
Run the local verification suite (which executes the actual `.gs` files against an in-memory Apps Script mock):

```bash
node tests/run_local_tests.js
```
