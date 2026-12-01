# Allo Innoware — Google Sheet Setup & 8-Test Verification Guide

## 1. Create the Google Sheet (5 mins)

1. Go to [sheets.new](https://sheets.new) and rename the spreadsheet to **`Allo_Innoware_Recurring_Tasks`**.
2. Create **4 tabs** with these exact names:
   - `Task_Master`
   - `Active_Tasks`
   - `Completion_Log`
   - `Manager_Dashboard`
3. Import the 3 CSV templates from `templates/`:
   - Open `Task_Master` → **File → Import → Upload** `templates/Task_Master.csv` → Choose **Replace current sheet**.
   - Repeat for `Active_Tasks` (`templates/Active_Tasks.csv`) and `Completion_Log` (`templates/Completion_Log.csv`).
4. **Update the emails** in `Task_Master` (`Employee_Email`, `Manager_Email`, `Leadership_Email`) to your own test email(s) so you can receive and screenshot the real alert emails.
5. **Set up `Manager_Dashboard`:**
   - Cell `A1`: `Pending & Overdue Tasks`
   - Cell `A2`:
     ```excel
     =IFERROR(FILTER(Active_Tasks!A2:N, Active_Tasks!F2:F<>"Completed"), "All tasks completed!")
     ```
   - Cell `A15`: `Awaiting Manager Acknowledgement`
   - Cell `A16`:
     ```excel
     =IFERROR(FILTER(Active_Tasks!A2:N, Active_Tasks!K2:K<>"", Active_Tasks!L2:L=FALSE), "No alerts awaiting acknowledgement")
     ```

---

## 2. Install the Apps Script (`Code.gs`) (3 mins)

1. In your Google Sheet, click **Extensions → Apps Script**.
2. Delete any default code in `Code.gs` and paste the entire contents of `Code.gs` from this folder.
3. Click **Save** (`Ctrl+S`), then reload the Google Sheet tab.
4. You will see a new menu: **Allo Ops Automation**.
5. Click **Allo Ops Automation → Setup Automatic Triggers** and authorize the permissions when prompted.
   - This installs:
     - `handleEdit` (On edit)
     - `generateDueTasks` (Daily at 9:00 AM)
     - `checkAlertsAndEscalations` (Hourly)

---

## 3. Daily Task Tracking Method (For Test 3 & Submission)

- **Problem:** `Daily Operations Update` happens in a WhatsApp group and has no Ticket ID.
- **Solution:** Employee A opens `Active_Tasks` (single workspace) and enters a short confirmation in `Completion_Proof` (e.g., `Posted in WhatsApp - 10:15 AM`).
- **Why it works:** Zero extra tools, single-point entry, `handleEdit` automatically stamps `Completed_By` (email), `Completed_At` (timestamp), logs to `Completion_Log`, and advances `Next_Due_Date` to the next working day (skipping weekends).

---

## 4. SLA & Escalation Timing Logic (For Test 7 & Submission)

| Stage | Timing | Condition | Anti-Spam Mechanism |
| :--- | :--- | :--- | :--- |
| **Cycle Generation** | 9:00 AM on Due Date | `Today >= Next_Due_Date` | Deterministic `Cycle_ID` (`TSK-01_2026-12-01`) prevents duplicate cycles. |
| **Same-Day Manager Alert** | 6:00 PM on Due Date (`Cutoff_Hour = 18`) | `Status != Completed` | Sends once; stamps `Manager_Alert_Sent_At` immediately. |
| **Manager Ack Window** | 6:00 PM Day 0 → 12:00 PM Day +1 (`18 hours`) | Manager reviews & checks `Manager_Ack` | `handleEdit` stamps `Manager_Ack_At`. |
| **Leadership Escalation** | 12:00 PM Day +1 (18h after Manager Alert) | Still `Status != Completed` | Sends once (CC Manager); stamps `Leadership_Escalated_At` immediately. |

---

## 5. Run & Verify All 8 Test Cases

1. **Test 1 — Recurring Cycle:**
   - Click **Allo Ops Automation → 1. Generate Due Tasks Now**.
   - In `Active_Tasks`, enter `TKT-101` in `Completion_Proof` for `Portal Task A` (`TSK-02`).
   - **Verify:** Status becomes `Completed`, row is added to `Completion_Log`, and `Task_Master.Next_Due_Date` for `TSK-02` jumps `+7` days.
2. **Test 2 — Single-Point Completion:**
   - Confirm that typing `TKT-101` once in `Active_Tasks` updated `Active_Tasks`, `Completion_Log`, and `Task_Master` without touching any other tab.
3. **Test 3 — Daily Task:**
   - In `Active_Tasks`, enter `Posted in WhatsApp - 10:15 AM` for `Daily Operations Update` (`TSK-01`).
   - **Verify:** Marks `Completed`, logs proof + timestamp, and advances `Next_Due_Date` to the next working day.
4. **Test 4 — Same-Day Manager Alert:**
   - For `Portal Task B` (`TSK-03`), set `Cutoff_Hour` in `Task_Master` to a past hour today (e.g., `10`).
   - Click **Allo Ops Automation → 2. Check Alerts & Escalations Now**.
   - **Verify:** Manager receives `[Pending Task Alert]` email; `Status` becomes `Overdue`; `Manager_Alert_Sent_At` is stamped.
5. **Test 5 — Manager Acknowledgement:**
   - In `Active_Tasks`, check the `Manager_Ack` checkbox on the `TSK-03` row.
   - **Verify:** `Manager_Ack_At` auto-populates and the row clears from the "Awaiting Manager Acknowledgement" section of `Manager_Dashboard`.
6. **Test 6 — Leadership Escalation:**
   - On `Portal Task C` (`TSK-04`), after triggering its manager alert, manually backdate `Manager_Alert_Sent_At` in `Active_Tasks` by 20 hours.
   - Click **Allo Ops Automation → 2. Check Alerts & Escalations Now**.
   - **Verify:** Leadership receives `[ESCALATION]` email and `Leadership_Escalated_At` is stamped.
7. **Test 7 — Escalation Timing Logic:**
   - Copy the SLA table from Section 4 above into a `README_&_SLA` tab in your Google Sheet.
8. **Test 8 — No Duplicate Alerts or Work:**
   - Click **1. Generate Due Tasks Now** and **2. Check Alerts & Escalations Now** **3 times in a row**.
   - **Verify:** No duplicate `Cycle_ID` rows in `Active_Tasks`, no duplicate rows in `Completion_Log`, and no duplicate emails sent.

---

## 6. Submission Checklist
- Share the Google Sheet with **Editor access** to `hr.ops.allo@gmail.com`.
- Include your work portfolio and contact details in the submission email.
