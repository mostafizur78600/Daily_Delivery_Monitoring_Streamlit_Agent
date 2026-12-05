# Daily Delivery Monitoring Agent (Streamlit)

A local Python + Streamlit app that compares a daily task Excel export with a master customer list. It includes only **BHOLE URANG** and **MINHAJUL ISLAM**, based on the master list's `Owner` column.

## Features
- Dashboard with master tasks, delivered/matched, missing, double punches and completion percentage.
- Employee-wise delivery table with start time, end time, duration, task ID, customer details and the source `Accuracy %` value.
- Dashboard shows average data accuracy overall and per employee.
- Employee dashboard summary includes first task start time and last task end time for each employee.
- Delivery durations under 20 seconds are highlighted yellow; durations over 7 minutes are highlighted red in the employee-wise report and exports.
- Missing master-list customers are explicitly listed.
- Repeated customer entries for the same employee are flagged as `DOUBLE PUNCH`.
- Daily entries that do not match a master-list row are shown separately for audit.
- Excel and PDF report downloads.
- Detects the task report header even if the Excel export has title/metadata rows above it.

## Run locally (Windows)
1. Install Python 3.10 or newer.
2. Extract this ZIP.
3. Open PowerShell in the extracted folder.
4. Create and activate a virtual environment (recommended):
   ```powershell
   py -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```
5. Install dependencies:
   ```powershell
   pip install -r requirements.txt
   ```
6. Start the app:
   ```powershell
   streamlit run app.py
   ```
7. Open the local URL printed by Streamlit, usually http://localhost:8501.
8. Upload the daily task Excel and master-list Excel in the sidebar.

## Matching logic
- Employee scope is fixed to the two requested employees.
- Customer names are normalized (case, punctuation and extra spaces removed) before exact matching.
- A high-similarity fuzzy match can be marked `Review match`; it is not silently treated as an exact match.
- Matching is one-to-one: one daily row can satisfy only one master-list row.
- Duplicate punches are detected when the same employee has multiple daily rows for the same normalized customer.
- Durations under 20 seconds are normal; durations over 7 minutes are highlighted red.
- The app uses `Time Taken` when present; otherwise it calculates duration from `Started` and `Completed`.
- Data accuracy is read from the daily export `Accuracy %` column and shown per delivery and as an employee/overall average. Missing values are shown as N/A and excluded from averages.
- Duration alert thresholds: less than 20 seconds = yellow; more than 7 minutes = red. Exactly 20 seconds and exactly 7 minutes are treated as normal. Duration is read from `Time Taken` or calculated from `Started` and `Completed` if missing.

## Notes
- The daily task export does not include master customer IDs, so reconciliation is based on customer names.
- Check `Review match` entries manually before treating them as confirmed deliveries.
- This app processes files locally on the machine running Streamlit. It does not upload the Excel contents to a hosted service.
