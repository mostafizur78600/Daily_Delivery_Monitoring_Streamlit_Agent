# Employee Delivery Monitoring Agent

## Updated for the 3 December 2026 task export
This version detects the task table header below the report metadata automatically. It reads `Started`, `Completed`, `Time Taken`, `Status`, `Employee`, `Title`, `Customer` and task address/check-in fields.

## What it provides
- Management dashboard: delivery counts, completed vs not completed, possible double punches, unmatched records, and master-list completion.
- Employee-wise page: each task with start time, end time, duration, customer, status, master-match result and duplicate flag. It also lists each employee's master-list assignments not found in the daily report, including employees with no daily punches.
- Daily, monthly and all-date views.
- Excel report with delivery log, master reconciliation, duplicate review and employee summary.
- CSV export for each employee.
- Optional employee mapping CSV if names differ between daily report and master list.

## Matching logic
1. Employee + task ID (`Title`) exact match.
2. If task ID is not an exact match, employee + customer name is used as a fallback.
3. Repeated same employee + customer on the same date, or repeated employee + task ID, is marked **Possible Double Punch** for manual review.

## Run on Windows
```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```
Upload the daily report and Master List from the sidebar.

## Note
Duplicate flags are alerts for verification, not proof of misconduct. The master list remains the source of assigned tasks; unmatched records should be checked rather than silently counted as delivered.


## Data Accuracy
The app reads the existing `Accuracy %` column from the daily Excel report. It preserves the original source values and does not calculate or overwrite them. It displays each delivery's recorded accuracy, the overall average on the management dashboard, and the selected employee's average on the employee-wise page. Blank or non-numeric values display as N/A and are excluded from averages. Employee-wise PDF and Excel exports include the accuracy information.
