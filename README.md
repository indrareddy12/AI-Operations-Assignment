# Allo Innoware — Recurring Task Tracking, Pending Reports & Escalation Automation

A Google Sheets + Google Apps Script operational system designed to track recurring daily, 7-day, 15-day, and 30-day tasks across a 3–4 member operations team with single-point completion, manager visibility/acknowledgement, same-day alerts, and leadership escalation.

**Live Working Google Sheet:** https://docs.google.com/spreadsheets/d/13taYWrG0c3a9NtGH39QEopvQC4_9dNyJAgdAjtPWWiY/edit?usp=sharing  
*(All 8 verification test cases passed live inside the `Test_Results` tab.)*

---

## Repository Contents

- [`Allo_Innoware_Recurring_Task_Tracker.xlsx`](Allo_Innoware_Recurring_Task_Tracker.xlsx) — Pre-built 6-tab workbook with formulas, data validations, conditional formatting, and seed scenario data ready to import into Google Sheets.
- [`apps-script/Code.gs`](apps-script/Code.gs) — Complete Google Apps Script automation (`onOpen`, `installTriggers`, `onEditHandler`, `runScheduledChecks`, `doPost` webhook, `doGet` 1-click Ack, and built-in `runAllTests()` verification menu).
- [`apps-script/appsscript.json`](apps-script/appsscript.json) — Apps Script manifest (`Asia/Kolkata` timezone + required OAuth scopes).
- [`workbook/generate_workbook.py`](workbook/generate_workbook.py) — Reproducible Python (`openpyxl`) generator for the `.xlsx` workbook.
- [`tests/run_tests.js`](tests/run_tests.js) — Automated Node.js test harness executing `apps-script/Code.gs` directly across all 8 required assignment test cases + edge cases.
- [`SLA_AND_ARCHITECTURE.md`](SLA_AND_ARCHITECTURE.md) — Detailed architectural design, Daily Task Completion Method proposal, SLA timing logic & reasoning, and duplicate-prevention guarantees.

---

## Quick Setup in Google Sheets (5 Minutes)

1. **Import Workbook into Google Sheets**
   - Upload `Allo_Innoware_Recurring_Task_Tracker.xlsx` to Google Drive.
   - Open it and choose **File → Save as Google Sheets**.
2. **Attach Google Apps Script**
   - Open **Extensions → Apps Script**.
   - Replace the default `Code.gs` contents with [`apps-script/Code.gs`](apps-script/Code.gs).
   - Enable **Project Settings → Show "appsscript.json" manifest file in editor** and paste [`apps-script/appsscript.json`](apps-script/appsscript.json).
   - Click **Save**.
3. **Configure Emails in `Config` Tab**
   - Update `DEFAULT_MANAGER_EMAIL` and `LEADERSHIP_EMAILS` in the `Config` tab (and employee/manager emails in `Task_Master`).
4. **Install Triggers & Verify Inside Google Sheets**
   - Reload the Google Sheet. A custom menu **Allo Ops Automation** will appear.
   - Click **Allo Ops Automation → 1. Install Automation Triggers** and authorize permissions (`Sheets`, `MailApp`, `ScriptApp`, `UserInfo`).
   - Run **Allo Ops Automation → Run Full 8-Case Verification Suite (Safe Sandbox)** to populate the `Test_Results` tab and confirm all 8 tests pass live inside your Google Sheet (`DRY_RUN_EMAILS` is toggled safely during the test run).
5. **Share for Submission**
   - Grant **Editor** access on the Google Sheet to `hr.ops.allo@gmail.com` as requested.

---

## Local Verification (Already Executed)

```bash
python workbook/generate_workbook.py
node tests/run_tests.js
```

All 9 verification suites (including all 8 assignment test cases and the in-sheet `runAllTests()` runner) pass with exit code `0`.
