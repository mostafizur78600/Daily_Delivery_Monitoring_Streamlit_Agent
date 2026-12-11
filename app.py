import io
import re
import unicodedata
from collections import defaultdict
from difflib import SequenceMatcher
from datetime import datetime

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Daily Delivery Monitoring Agent", page_icon="📦", layout="wide")

EMPLOYEE_NAMES = ["BHOLE URANG", "MINHAJUL ISLAM"]

def normalize(value):
    if pd.isna(value):
        return ""
    value = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode().lower()
    value = re.sub(r"[^a-z0-9]+", " ", value)
    return " ".join(value.split())

def find_header_row(raw):
    for i in range(min(len(raw), 30)):
        vals = {normalize(v) for v in raw.iloc[i].tolist()}
        if "employee" in vals and "customer" in vals and ("started" in vals or "completed" in vals):
            return i
    raise ValueError("Could not locate the task report header. Expected columns such as Employee, Customer, Started and Completed.")

def read_daily(uploaded_file):
    raw = pd.read_excel(uploaded_file, header=None)
    header_row = find_header_row(raw)
    df = pd.read_excel(uploaded_file, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]
    required = ["Employee", "Customer"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Daily task file is missing required columns: {', '.join(missing)}")
    for col in ["Started", "Completed", "Time Taken", "Status", "Title", "Task Address", "Accuracy %"]:
        if col not in df.columns:
            df[col] = pd.NA
    df["Employee"] = df["Employee"].astype(str).str.strip().str.upper()
    df["Accuracy %"] = pd.to_numeric(df["Accuracy %"], errors="coerce")
    df["Customer_norm"] = df["Customer"].map(normalize)
    df["Started_dt"] = pd.to_datetime(df["Started"], errors="coerce")
    df["Completed_dt"] = pd.to_datetime(df["Completed"], errors="coerce")
    return df

def read_master(uploaded_file):
    df = pd.read_excel(uploaded_file)
    required = ["Name", "Owner"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Master list is missing required columns: {', '.join(missing)}")
    if "Id" not in df.columns:
        df["Id"] = ""
    df["Employee"] = ""
    owner_norm = df["Owner"].astype(str).str.upper()
    for emp in EMPLOYEE_NAMES:
        df.loc[owner_norm.str.contains(emp, na=False), "Employee"] = emp
    df["Name_norm"] = df["Name"].map(normalize)
    df = df[df["Employee"].isin(EMPLOYEE_NAMES)].copy()
    if df.empty:
        raise ValueError("No master-list records were found for BHOLE URANG or MINHAJUL ISLAM in the Owner column.")
    return df

def duration_text(row):
    value = row.get("Time Taken")
    if pd.notna(value):
        if isinstance(value, pd.Timedelta):
            seconds = int(value.total_seconds())
            return f"{seconds//3600:02d}:{(seconds%3600)//60:02d}:{seconds%60:02d}"
        if isinstance(value, datetime):
            return value.strftime("%H:%M:%S")
        return str(value)
    start, end = row.get("Started_dt"), row.get("Completed_dt")
    if pd.notna(start) and pd.notna(end):
        seconds = max(0, int((end-start).total_seconds()))
        return f"{seconds//3600:02d}:{(seconds%3600)//60:02d}:{seconds%60:02d}"
    return ""

def duration_seconds(value):
    """Convert exported duration values such as HH:MM:SS to seconds."""
    if value is None or pd.isna(value):
        return None
    if isinstance(value, pd.Timedelta):
        return max(0, int(value.total_seconds()))
    if hasattr(value, "hour") and hasattr(value, "minute") and hasattr(value, "second"):
        return int(value.hour) * 3600 + int(value.minute) * 60 + int(value.second)
    text = str(value).strip()
    if not text:
        return None
    try:
        parts = text.split(":")
        if len(parts) == 3:
            return max(0, int(parts[0]) * 3600 + int(parts[1]) * 60 + int(float(parts[2])))
        if len(parts) == 2:
            return max(0, int(parts[0]) * 60 + int(float(parts[1])))
        return max(0, int(float(text)))
    except (TypeError, ValueError):
        return None

def duration_alert(value):
    """Under 20 seconds is short/yellow; 20 seconds through 7 minutes is normal; over 7 minutes is red."""
    seconds = duration_seconds(value)
    if seconds is None:
        return "N/A"
    if seconds < 20:
        return "SHORT (<20 sec)"
    if seconds > 7 * 60:
        return "LONG (>7 min)"
    return "Normal"

def style_duration_alert(dataframe):
    def color_alert(value):
        if value == "SHORT (<20 sec)":
            return "background-color: #FFF2CC; color: #7F6000; font-weight: 600"
        if value == "LONG (>7 min)":
            return "background-color: #F4CCCC; color: #990000; font-weight: 600"
        return ""
    if "Duration Alert" not in dataframe.columns:
        return dataframe
    return dataframe.style.map(color_alert, subset=["Duration Alert"])

def build_report(daily, master, fuzzy_threshold=0.88):
    records = []
    focus_daily = daily[daily["Employee"].isin(EMPLOYEE_NAMES)].copy()
    punch_counts = focus_daily.groupby(["Employee", "Customer_norm"]).size().to_dict()

    for emp in EMPLOYEE_NAMES:
        emp_master = master[master["Employee"] == emp]
        emp_daily = focus_daily[focus_daily["Employee"] == emp]
        daily_rows = [(idx, row) for idx, row in emp_daily.iterrows() if row["Customer_norm"]]

        # Match by employee + normalized customer name. A daily name may be reused
        # for duplicate master rows, and repeated daily punches remain visible as duplicates.
        for _, mrow in emp_master.iterrows():
            exact = [(idx, row) for idx, row in daily_rows
                     if row["Customer_norm"] == mrow["Name_norm"]]
            chosen = exact[0] if exact else None
            match_type = "Exact normalized name"

            if chosen is None:
                best = None
                for idx, row in daily_rows:
                    score = SequenceMatcher(None, mrow["Name_norm"], row["Customer_norm"]).ratio()
                    if best is None or score > best[0]:
                        best = (score, idx, row)
                if best and best[0] >= fuzzy_threshold:
                    chosen = (best[1], best[2])
                    match_type = f"Possible name match ({best[0]:.0%})"

            if chosen:
                _, drow = chosen
                duplicate_count = punch_counts.get((emp, drow["Customer_norm"]), 0)
                status = "Delivered" if match_type == "Exact normalized name" else "Review match"
                punch_status = f"DOUBLE PUNCH ({duplicate_count} entries)" if duplicate_count > 1 else "No"
                records.append({
                    "Employee": emp, "Master Customer": mrow["Name"], "Master ID": mrow["Id"],
                    "Daily Customer": drow["Customer"], "Task ID": drow["Title"],
                    "Delivery Status": status, "Match Type": match_type,
                    "Start Time": drow["Started_dt"], "End Time": drow["Completed_dt"],
                    "Duration": duration_text(drow), "Duration Alert": duration_alert(duration_text(drow)),
                    "Data Accuracy (%)": drow["Accuracy %"], "Double Punch": punch_status,
                    "Daily Task Status": drow["Status"], "Address": drow["Task Address"]
                })
            else:
                records.append({
                    "Employee": emp, "Master Customer": mrow["Name"], "Master ID": mrow["Id"],
                    "Daily Customer": "", "Task ID": "", "Delivery Status": "Not found in daily report",
                    "Match Type": "No matching daily customer", "Start Time": pd.NaT, "End Time": pd.NaT,
                    "Duration": "", "Duration Alert": "N/A", "Data Accuracy (%)": pd.NA,
                    "Double Punch": "N/A", "Daily Task Status": "", "Address": ""
                })

    details = pd.DataFrame(records)

    # Only show a daily entry as "not found in master" when its normalized name
    # truly does not exist in that employee's master list. Repeated punches for
    # valid master names are excluded from this table and shown in the double-punch table.
    extras = []
    for emp in EMPLOYEE_NAMES:
        emp_master_names = set(master.loc[master["Employee"] == emp, "Name_norm"].dropna())
        emp_daily = focus_daily[focus_daily["Employee"] == emp]
        for _, row in emp_daily.iterrows():
            if not row["Customer_norm"] or row["Customer_norm"] in emp_master_names:
                continue
            extras.append({
                "Employee": row["Employee"], "Master Customer": "", "Master ID": "",
                "Daily Customer": row["Customer"], "Task ID": row["Title"],
                "Delivery Status": "Daily entry not in master list", "Match Type": "No master-list name match",
                "Start Time": row["Started_dt"], "End Time": row["Completed_dt"],
                "Duration": duration_text(row), "Duration Alert": duration_alert(duration_text(row)),
                "Data Accuracy (%)": row["Accuracy %"], "Double Punch": "No",
                "Daily Task Status": row["Status"], "Address": row["Task Address"]
            })
    if extras:
        details = pd.concat([details, pd.DataFrame(extras)], ignore_index=True)
    return details, focus_daily

def to_excel(details, daily, master):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        # Dashboard summary
        summary = []
        for emp in EMPLOYEE_NAMES:
            m = master[master["Employee"] == emp]
            d = details[(details["Employee"] == emp) & (details["Master ID"].astype(str) != "")]
            total = len(m)
            delivered = int(d["Delivery Status"].isin(["Delivered", "Review match"]).sum())
            missing = int((d["Delivery Status"] == "Not found in daily report").sum())
            doubles = int(d["Double Punch"].astype(str).str.startswith("DOUBLE PUNCH").sum())
            emp_daily = daily[daily["Employee"] == emp]
            daily_count = len(emp_daily)
            avg_accuracy = emp_daily["Accuracy %"].mean()
            first_start = emp_daily["Started_dt"].min()
            last_end = emp_daily["Completed_dt"].max()
            emp_seconds = emp_daily["Time Taken"].map(duration_seconds)
            short_count = int((emp_seconds < 20).sum())
            normal_count = int(((emp_seconds >= 20) & (emp_seconds <= 420)).sum())
            long_count = int((emp_seconds > 420).sum())
            summary.append({"Employee": emp, "Master Tasks": total, "Delivered/Matched": delivered,
                            "Not Found": missing, "Daily Entries": daily_count,
                            "First Task Start": first_start, "Last Task End": last_end,
                            "Below 20 sec (SHORT)": short_count,
                            "20 sec to 7 min (NORMAL)": normal_count,
                            "More than 7 min (LONG)": long_count,
                            "Double Punches": doubles, "Completion %": delivered / total if total else 0,
                            "Average Data Accuracy (%)": avg_accuracy})
        pd.DataFrame(summary).to_excel(writer, index=False, sheet_name="Dashboard")
        details.to_excel(writer, index=False, sheet_name="Employee-wise List")
        from openpyxl.styles import PatternFill, Font
        ws = writer.sheets["Employee-wise List"]
        headers = {cell.value: cell.column for cell in ws[1]}
        alert_col = headers.get("Duration Alert")
        if alert_col:
            yellow = PatternFill(fill_type="solid", fgColor="FFF2CC")
            red = PatternFill(fill_type="solid", fgColor="F4CCCC")
            for row_num in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_num, column=alert_col)
                if cell.value == "SHORT (<20 sec)":
                    cell.fill = yellow
                    cell.font = Font(color="7F6000", bold=True)
                elif cell.value == "LONG (>7 min)":
                    cell.fill = red
                    cell.font = Font(color="990000", bold=True)
    output.seek(0)
    return output.getvalue()

def to_pdf(details, master, daily):
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
        from reportlab.lib.units import mm
    except ImportError:
        return None
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), rightMargin=12*mm, leftMargin=12*mm,
                            topMargin=12*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()
    story = [Paragraph("Daily Delivery Monitoring Report", styles["Title"]),
             Paragraph(f"Daily entries for selected employees: {len(daily)}", styles["Normal"]),
             Paragraph("Duration rules: below 20 seconds = SHORT (yellow); 20 seconds to 7 minutes = NORMAL; over 7 minutes = LONG (red).", styles["Normal"]), Spacer(1, 8)]
    data = [["Employee", "Master", "Delivered", "Not found", "First task start", "Last task end", "Double punches", "Avg. accuracy"]]
    for emp in EMPLOYEE_NAMES:
        m = master[master["Employee"] == emp]
        d = details[(details["Employee"] == emp) & (details["Master ID"].astype(str) != "")]
        emp_daily = daily[daily["Employee"] == emp]
        avg_accuracy = emp_daily["Accuracy %"].mean()
        first_start = emp_daily["Started_dt"].min()
        last_end = emp_daily["Completed_dt"].max()
        data.append([emp, len(m), int(d["Delivery Status"].isin(["Delivered","Review match"]).sum()),
                     int((d["Delivery Status"] == "Not found in daily report").sum()),
                     first_start.strftime("%d-%b %H:%M") if pd.notna(first_start) else "N/A",
                     last_end.strftime("%d-%b %H:%M") if pd.notna(last_end) else "N/A",
                     int(d["Double Punch"].astype(str).str.startswith("DOUBLE PUNCH").sum()),
                     f"{avg_accuracy:.2f}%" if pd.notna(avg_accuracy) else "N/A"])
    table = Table(data, repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17365D")),
                               ("TEXTCOLOR",(0,0),(-1,0),colors.white),
                               ("GRID",(0,0),(-1,-1),0.4,colors.grey),
                               ("PADDING",(0,0),(-1,-1),6)]))
    story += [table, Spacer(1, 10), Paragraph("Employee-wise delivery details", styles["Heading2"])]
    rows = [["Employee","Master customer","Daily customer","Status","Start","End","Duration","Duration alert","Accuracy %","Punch"]]
    for _, r in details.iterrows():
        rows.append([str(r.get("Employee","")), str(r.get("Master Customer",""))[:28],
                     str(r.get("Daily Customer",""))[:28], str(r.get("Delivery Status",""))[:22],
                     str(r.get("Start Time",""))[:16], str(r.get("End Time",""))[:16],
                     str(r.get("Duration","")), str(r.get("Duration Alert","")),
                     (f"{r.get('Data Accuracy (%)'):.2f}%" if pd.notna(r.get("Data Accuracy (%)")) else "N/A"),
                     str(r.get("Double Punch",""))[:18]])
    table2 = Table(rows, repeatRows=1, colWidths=[19*mm,28*mm,28*mm,30*mm,20*mm,20*mm,16*mm,24*mm,17*mm,25*mm])
    table2.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#1F4E78")),
                                ("TEXTCOLOR",(0,0),(-1,0),colors.white),
                                ("GRID",(0,0),(-1,-1),0.25,colors.grey),
                                ("FONTSIZE",(0,0),(-1,-1),7),
                                ("VALIGN",(0,0),(-1,-1),"TOP"),
                                ("PADDING",(0,0),(-1,-1),4)] +
                               [("BACKGROUND", (7, i), (7, i), colors.HexColor("#FFF2CC"))
                                for i, record in enumerate(details.to_dict("records"), start=1)
                                if record.get("Duration Alert") == "SHORT (<20 sec)"] +
                               [("BACKGROUND", (7, i), (7, i), colors.HexColor("#F4CCCC"))
                                for i, record in enumerate(details.to_dict("records"), start=1)
                                if record.get("Duration Alert") == "LONG (>7 min)"]))
    story.append(table2)
    doc.build(story)
    buf.seek(0)
    return buf.getvalue()

st.title("📦 Daily Delivery Monitoring Agent")
st.caption("Upload the daily task export and the master customer list. The agent automatically scopes the report to BHOLE URANG and MINHAJUL ISLAM.")
with st.sidebar:
    st.header("Upload files")
    daily_file = st.file_uploader("Daily task Excel", type=["xlsx", "xls"], key="daily")
    master_file = st.file_uploader("Master list Excel", type=["xlsx", "xls"], key="master")
    st.divider()
    st.caption("Employee scope is fixed to the two names found in your master-list workflow.")
    fuzzy = st.slider("Possible name-match threshold", 0.70, 1.00, 0.88, 0.01,
                      help="Fuzzy matches are marked Review match, not automatically counted as exact delivery.")

if daily_file and master_file:
    try:
        daily = read_daily(daily_file)
        master = read_master(master_file)
        report, focus_daily = build_report(daily, master, fuzzy)
        master_records = report[report["Master ID"].astype(str) != ""]
        delivered = int(master_records["Delivery Status"].isin(["Delivered", "Review match"]).sum())
        missing = int((master_records["Delivery Status"] == "Not found in daily report").sum())
        doubles = int(master_records["Double Punch"].astype(str).str.startswith("DOUBLE PUNCH").sum())
        total = len(master_records)
        completion = delivered / total if total else 0

        tab1, tab2 = st.tabs(["📊 Dashboard", "👤 Employee-wise List"])
        with tab1:
            st.subheader("Overall performance")
            avg_accuracy = focus_daily["Accuracy %"].mean()
            c1,c2,c3,c4,c5,c6 = st.columns(6)
            c1.metric("Master tasks", total)
            c2.metric("Delivered / matched", delivered)
            c3.metric("Not found", missing)
            c4.metric("Double punches", doubles)
            c5.metric("Completion", f"{completion:.1%}")
            c6.metric("Avg. data accuracy", f"{avg_accuracy:.2f}%" if pd.notna(avg_accuracy) else "N/A")

            daily_duration_seconds = focus_daily["Time Taken"].map(duration_seconds)
            short_count = int((daily_duration_seconds < 20).sum())
            normal_count = int(((daily_duration_seconds >= 20) & (daily_duration_seconds <= 420)).sum())
            long_count = int((daily_duration_seconds > 420).sum())
            st.subheader("Delivery duration overview")
            d1, d2, d3 = st.columns(3)
            d1.metric("Below 20 seconds · SHORT", short_count)
            d2.metric("20 seconds to 7 minutes · NORMAL", normal_count)
            d3.metric("More than 7 minutes · LONG", long_count)
            st.caption("The employee summary below also shows each person's SHORT, NORMAL and LONG counts. SHORT deliveries are highlighted yellow. NORMAL deliveries have no warning. LONG deliveries are highlighted red.")

            summary_rows=[]
            for emp in EMPLOYEE_NAMES:
                m = master[master["Employee"] == emp]
                d = master_records[master_records["Employee"] == emp]
                done = int(d["Delivery Status"].isin(["Delivered","Review match"]).sum())
                emp_daily = focus_daily[focus_daily["Employee"] == emp]
                first_start = emp_daily["Started_dt"].min()
                last_end = emp_daily["Completed_dt"].max()
                emp_seconds = emp_daily["Time Taken"].map(duration_seconds)
                short_count = int((emp_seconds < 20).sum())
                normal_count = int(((emp_seconds >= 20) & (emp_seconds <= 420)).sum())
                long_count = int((emp_seconds > 420).sum())
                summary_rows.append({"Employee":emp, "Master tasks":len(m), "Delivered":done,
                                     "Not found":int((d["Delivery Status"]=="Not found in daily report").sum()),
                                     "Daily entries":len(emp_daily),
                                     "First task start":first_start.strftime("%d-%b-%Y %H:%M:%S") if pd.notna(first_start) else "N/A",
                                     "Last task end":last_end.strftime("%d-%b-%Y %H:%M:%S") if pd.notna(last_end) else "N/A",
                                     "Below 20 sec (SHORT)":short_count,
                                     "20 sec to 7 min (NORMAL)":normal_count,
                                     "More than 7 min (LONG)":long_count,
                                     "Double punches":int(d["Double Punch"].astype(str).str.startswith("DOUBLE PUNCH").sum()),
                                     "Completion":f"{done/len(m):.1%}" if len(m) else "0%",
                                     "Average data accuracy": (f"{emp_daily['Accuracy %'].mean():.2f}%"
                                                               if pd.notna(emp_daily['Accuracy %'].mean()) else "N/A")})
            st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, hide_index=True)
            st.markdown("**Delivery duration rules:** Below 20 seconds = 🟨 SHORT · 20 seconds to 7 minutes = NORMAL · More than 7 minutes = 🟥 LONG")
            st.subheader("Missing deliveries")
            missing_df = master_records[master_records["Delivery Status"]=="Not found in daily report"][["Employee","Master Customer","Master ID","Delivery Status"]]
            if missing_df.empty:
                st.success("All master-list customers have a matching daily entry.")
            else:
                st.dataframe(missing_df, use_container_width=True, hide_index=True)
            extras = report[report["Delivery Status"]=="Daily entry not in master list"]
            if not extras.empty:
                st.subheader("Daily entries not found in master list")
                st.dataframe(extras[["Employee","Daily Customer","Task ID","Start Time","End Time","Duration","Duration Alert","Data Accuracy (%)","Double Punch"]], use_container_width=True, hide_index=True)

            st.subheader("Double punch records")
            duplicate_groups = focus_daily[focus_daily["Customer_norm"].ne("")].groupby(
                ["Employee", "Customer_norm"], dropna=False
            ).filter(lambda group: len(group) > 1)
            if duplicate_groups.empty:
                st.success("No double punches detected.")
            else:
                double_punch_table = duplicate_groups[[
                    "Employee", "Customer", "Title", "Started_dt", "Completed_dt", "Time Taken", "Accuracy %"
                ]].copy()
                double_punch_table = double_punch_table.rename(columns={
                    "Customer": "Customer", "Title": "Task ID", "Started_dt": "Start Time",
                    "Completed_dt": "End Time", "Time Taken": "Duration", "Accuracy %": "Data Accuracy (%)"
                })
                duplicate_counts = duplicate_groups.groupby(["Employee", "Customer_norm"]).size().rename("Punch Count")
                double_punch_table["Punch Count"] = [
                    int(duplicate_counts.loc[(row["Employee"], normalize(row["Customer"]))])
                    for _, row in double_punch_table.iterrows()
                ]
                st.dataframe(double_punch_table, use_container_width=True, hide_index=True)

        with tab2:
            st.subheader("Employee-wise delivery records")
            selected_emp = st.selectbox("Select employee", EMPLOYEE_NAMES)
            emp_df = report[report["Employee"]==selected_emp].copy()
            status_filter = st.multiselect("Filter delivery status", sorted(emp_df["Delivery Status"].dropna().unique()),
                                           default=sorted(emp_df["Delivery Status"].dropna().unique()))
            emp_df = emp_df[emp_df["Delivery Status"].isin(status_filter)]
            st.dataframe(style_duration_alert(emp_df), use_container_width=True, hide_index=True)
            st.caption("🟨 SHORT: below 20 seconds. NORMAL: 20 seconds through 7 minutes. 🟥 LONG: more than 7 minutes. Duration uses Time Taken when supplied, otherwise it is calculated from Started and Completed.")
        st.divider()
        colx, colp = st.columns(2)
        with colx:
            st.download_button("⬇️ Download Excel report", data=to_excel(report, focus_daily, master),
                               file_name="Daily_Delivery_Monitoring_Report.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True)
        with colp:
            pdf_data = to_pdf(report, master, focus_daily)
            if pdf_data:
                st.download_button("⬇️ Download PDF report", data=pdf_data,
                                   file_name="Daily_Delivery_Monitoring_Report.pdf",
                                   mime="application/pdf", use_container_width=True)
            else:
                st.info("Install reportlab to enable PDF export.")
    except Exception as e:
        st.error(f"Could not process the uploaded files: {e}")
else:
    st.info("Upload both Excel files from the sidebar to generate the dashboard.")
    st.markdown("""
    **Expected inputs**
    - Daily task export with columns including `Employee`, `Customer`, `Started`, `Completed`, `Time Taken`, and `Status`. The app detects the header row even when the report has title rows above it.
    - Master list with `Name`, `Owner`, and optionally `Id`.
    """)
