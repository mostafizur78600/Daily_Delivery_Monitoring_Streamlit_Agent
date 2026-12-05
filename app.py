
import io, re
import pandas as pd
import streamlit as st
import plotly.express as px

st.set_page_config(page_title="Delivery Monitoring Agent", page_icon="📦", layout="wide")

def norm(x):
    if pd.isna(x): return ""
    return re.sub(r"[^a-z0-9]+", " ", str(x).lower()).strip()

def load_daily(file):
    raw = pd.read_excel(file, header=None)
    header_idx = None
    for i, row in raw.iterrows():
        vals = {str(v).strip().lower() for v in row.tolist() if pd.notna(v)}
        if {"type", "employee", "title", "started", "completed", "status", "customer"}.issubset(vals):
            header_idx = i
            break
    if header_idx is None:
        raise ValueError("Could not locate the task table header in the daily report.")
    df = pd.read_excel(file, header=header_idx)
    df.columns = [str(c).strip() for c in df.columns]
    return df

def analyse(d, m, mapping):
    d, m = d.copy(), m.copy()
    for col in ["Employee","Title","Status","Started","Completed","Customer"]:
        if col not in d: raise ValueError(f"Daily report is missing {col}")
    for col in ["Employee","Title","Customer","Task Address"]:
        if col not in m: raise ValueError(f"Master list is missing {col}")
    d["Employee"] = d["Employee"].fillna("").astype(str).str.strip()
    m["Employee"] = m["Employee"].fillna("").astype(str).str.strip()
    d["Employee Match"] = d["Employee"].map(lambda x: mapping.get(norm(x), x))
    d["Started"] = pd.to_datetime(d["Started"], errors="coerce")
    d["Completed"] = pd.to_datetime(d["Completed"], errors="coerce")
    d["Delivery Date"] = d["Started"].dt.date
    d["Start Time"] = d["Started"].dt.strftime("%H:%M:%S").fillna("Missing")
    d["End Time"] = d["Completed"].dt.strftime("%H:%M:%S").fillna("Missing")
    if "Time Taken" in d:
        d["Duration"] = d["Time Taken"].fillna("").astype(str)
        d["Duration Seconds"] = pd.to_timedelta(d["Time Taken"], errors="coerce").dt.total_seconds()
    else:
        d["Duration Seconds"] = (d["Completed"]-d["Started"]).dt.total_seconds()
        d["Duration"] = d["Duration Seconds"].apply(lambda x: "Missing" if pd.isna(x) else str(pd.to_timedelta(x, unit="s")))
    # Keep the source Accuracy % values unchanged. Use a separate numeric helper
    # only for averages; blank or non-numeric values are excluded.
    if "Accuracy %" in d.columns:
        d["Accuracy Numeric"] = pd.to_numeric(
            d["Accuracy %"].astype(str).str.replace("%", "", regex=False).str.strip(),
            errors="coerce"
        )
        d["Accuracy Display"] = d["Accuracy Numeric"].apply(
            lambda x: "N/A" if pd.isna(x) else f"{x:g}%"
        )
    else:
        d["Accuracy Numeric"] = float("nan")
        d["Accuracy Display"] = "N/A"

    d["_emp"] = d["Employee Match"].map(norm)
    d["_task"] = d["Title"].map(norm)
    d["_customer"] = d["Customer"].map(norm)
    m["_emp"] = m["Employee"].map(norm)
    m["_task"] = m["Title"].map(norm)
    m["_customer"] = m["Customer"].map(norm)

    master_task_keys = set(zip(m["_emp"], m["_task"]))
    master_customer_keys = set(zip(m["_emp"], m["_customer"]))
    def match_row(r):
        if (r["_emp"], r["_task"]) in master_task_keys: return "Matched by Task ID"
        if (r["_emp"], r["_customer"]) in master_customer_keys: return "Matched by Customer"
        return "Not in Master List"
    d["Master Match"] = d.apply(match_row, axis=1)
    matched_task = set(zip(d.loc[d["Master Match"].str.startswith("Matched"), "_emp"],
                           d.loc[d["Master Match"].str.startswith("Matched"), "_task"]))
    matched_customer = set(zip(d.loc[d["Master Match"].str.startswith("Matched"), "_emp"],
                               d.loc[d["Master Match"].str.startswith("Matched"), "_customer"]))
    def master_status(r):
        if (r["_emp"], r["_task"]) in matched_task or (r["_emp"], r["_customer"]) in matched_customer:
            return "Delivered"
        return "Not found in daily report"
    m["Delivery Status"] = m.apply(master_status, axis=1)

    # Duplicate check: same employee + same customer on the same day, or repeated task ID.
    d["_dup_key"] = d["_emp"] + "|" + d["_customer"] + "|" + d["Delivery Date"].astype(str)
    d["_task_dup_key"] = d["_emp"] + "|" + d["_task"]
    d["Punch Check"] = "Normal"
    d["Punch Note"] = ""
    dup_customer = set(d[d["_customer"].ne("")].groupby("_dup_key").size().loc[lambda s:s>1].index)
    dup_task = set(d[d["_task"].ne("")].groupby("_task_dup_key").size().loc[lambda s:s>1].index)
    for idx, r in d.iterrows():
        if r["_dup_key"] in dup_customer or r["_task_dup_key"] in dup_task:
            d.loc[idx, "Punch Check"] = "Possible Double Punch"
            d.loc[idx, "Punch Note"] = "Same employee/customer/day or repeated task ID. Verify manually."
    d["Status"] = d["Status"].fillna("Unknown").astype(str)
    return d, m

def export_xlsx(d, m):
    b=io.BytesIO()
    clean=lambda x:x.drop(columns=[c for c in x.columns if c.startswith("_")], errors="ignore")
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        clean(d).to_excel(w,index=False,sheet_name="Delivery Log")
        clean(m).to_excel(w,index=False,sheet_name="Master Reconciliation")
        clean(d[d["Punch Check"].ne("Normal")]).to_excel(w,index=False,sheet_name="Double Punch Review")
        d.groupby("Employee").agg(Punches=("Title","count"), Completed=("Status",lambda x:x.str.lower().eq("completed").sum()),
            Possible_Double_Punches=("Punch Check",lambda x:x.ne("Normal").sum()),
            Average_Duration_Seconds=("Duration Seconds","mean")).reset_index().to_excel(w,index=False,sheet_name="Employee Summary")
    b.seek(0); return b

def employee_pdf(employee, e, assigned, missing):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    b=io.BytesIO()
    doc=SimpleDocTemplate(b,pagesize=landscape(A4),rightMargin=10*mm,leftMargin=10*mm,topMargin=10*mm,bottomMargin=10*mm)
    styles=getSampleStyleSheet()
    story=[Paragraph("Employee Delivery Monitoring Report",styles["Title"]),
           Paragraph(f"Employee: {employee}",styles["Heading2"]),
           Paragraph(f"Daily records: {len(e)} | Master assignments: {len(assigned)} | Not found in daily report: {len(missing)}",styles["Normal"]),
           Paragraph(f"Average data accuracy: {e['Accuracy Numeric'].mean():.1f}%" if e["Accuracy Numeric"].notna().any() else "Average data accuracy: N/A",styles["Normal"]),
           Spacer(1,5*mm)]
    headers=["Date","Task ID","Customer","Status","Start","End","Duration","Accuracy","Punch check"]
    rows=[headers]
    for _,r in e.iterrows():
        rows.append([str(r.get("Delivery Date","")),str(r.get("Title","")),str(r.get("Customer",""))[:26],
                     str(r.get("Status","")),str(r.get("Start Time","")),str(r.get("End Time","")),
                     str(r.get("Duration","")),str(r.get("Accuracy Display","N/A")),str(r.get("Punch Check",""))])
    if len(rows)==1: rows.append(["No daily delivery records","","","","","","","",""])
    t=Table(rows,repeatRows=1,colWidths=[22*mm,25*mm,43*mm,22*mm,18*mm,18*mm,22*mm,18*mm,35*mm])
    t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#243B53")),
                           ("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
                           ("FONTSIZE",(0,0),(-1,-1),7),("GRID",(0,0),(-1,-1),0.3,colors.grey),
                           ("VALIGN",(0,0),(-1,-1),"TOP"),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F2F5F8")])]))
    story += [Paragraph("Delivery / Punch History",styles["Heading2"]),t,Spacer(1,5*mm),
              Paragraph("Master-list tasks not found in daily report",styles["Heading2"])]
    miss_rows=[["Task ID","Customer","Task Address"]]
    for _,r in missing.iterrows():
        miss_rows.append([str(r.get("Title","")),str(r.get("Customer",""))[:35],str(r.get("Task Address",""))[:75]])
    if len(miss_rows)==1: miss_rows.append(["No missing tasks","",""])
    mt=Table(miss_rows,repeatRows=1,colWidths=[30*mm,55*mm,135*mm])
    mt.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#243B53")),
                            ("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),
                            ("FONTSIZE",(0,0),(-1,-1),7),("GRID",(0,0),(-1,-1),0.3,colors.grey),
                            ("VALIGN",(0,0),(-1,-1),"TOP")]))
    story.append(mt)
    doc.build(story)
    b.seek(0)
    return b

st.title("📦 Employee Delivery Monitoring Agent")
st.caption("Daily delivery reconciliation against the master assignment list, with duplicate-punch alerts and delivery timing.")
with st.sidebar:
    st.header("Upload files")
    daily_file=st.file_uploader("Daily Task Report (.xlsx)",type=["xlsx"])
    master_file=st.file_uploader("Master List (.xlsx)",type=["xlsx"])
    map_file=st.file_uploader("Optional employee mapping (.csv)",type=["csv"],help="Columns: Daily Employee, Master Employee")
    period=st.radio("Report view",["All dates","Daily","Monthly"])
if not daily_file or not master_file:
    st.info("Upload both Excel files to generate the dashboard.")
    st.markdown("Daily report supports the exported report format with a title/header section above the task table. Master List columns: Employee, Title, Customer, Task Address.")
    st.stop()
try:
    d=load_daily(daily_file)
    m=pd.read_excel(master_file)
    mapping={}
    if map_file:
        mp=pd.read_csv(map_file)
        mapping={norm(r["Daily Employee"]):str(r["Master Employee"]).strip() for _,r in mp.iterrows()
                 if pd.notna(r.get("Daily Employee")) and pd.notna(r.get("Master Employee"))}
    d,m=analyse(d,m,mapping)
except Exception as e:
    st.error(f"File processing error: {e}"); st.stop()

dates=sorted(d["Delivery Date"].dropna().unique())
view=d.copy()
if period=="Daily" and dates:
    with st.sidebar: day=st.selectbox("Select date",dates,index=len(dates)-1)
    view=view[view["Delivery Date"].eq(day)]
elif period=="Monthly" and d["Started"].notna().any():
    months=sorted(d["Started"].dropna().dt.strftime("%Y-%m").unique())
    with st.sidebar: month=st.selectbox("Select month",months,index=len(months)-1)
    view=view[view["Started"].dt.strftime("%Y-%m").eq(month)]

t1,t2=st.tabs(["📊 Management Dashboard","👥 Employee-wise Report"])
with t1:
    total=len(view); done=view["Status"].str.lower().eq("completed").sum()
    dup=view["Punch Check"].ne("Normal").sum(); unmatched=view["Master Match"].eq("Not in Master List").sum()
    avg_accuracy = view["Accuracy Numeric"].mean()
    k=st.columns(6)
    k[0].metric("Delivery records",total); k[1].metric("Completed",int(done))
    k[2].metric("Not completed",int(total-done)); k[3].metric("Possible double punches",int(dup))
    k[4].metric("Unmatched records",int(unmatched))
    k[5].metric("Average data accuracy",f"{avg_accuracy:.1f}%" if pd.notna(avg_accuracy) else "N/A")
    c1,c2=st.columns(2)
    with c1:
        sd=view["Status"].value_counts().rename_axis("Status").reset_index(name="Records")
        st.plotly_chart(px.pie(sd,names="Status",values="Records",hole=.5,title="Delivery status"),use_container_width=True)
    with c2:
        ed=view.groupby("Employee").size().reset_index(name="Deliveries").sort_values("Deliveries",ascending=False)
        st.plotly_chart(px.bar(ed,x="Employee",y="Deliveries",title="Deliveries by employee"),use_container_width=True)
    st.subheader("Master list completion")
    master_total = len(m)
    master_delivered = int(m["Delivery Status"].eq("Delivered").sum())
    master_missing = int(m["Delivery Status"].ne("Delivered").sum())
    delivered_pct = (master_delivered / master_total * 100) if master_total else 0
    missing_pct = (master_missing / master_total * 100) if master_total else 0

    mc=st.columns(4)
    mc[0].metric("Total master assignments", master_total)
    mc[1].metric("Delivered", f"{master_delivered:,}", f"{delivered_pct:.1f}% of master list")
    mc[2].metric("Not found", f"{master_missing:,}", f"{missing_pct:.1f}% of master list")
    mc[3].metric("Overall completion", f"{delivered_pct:.1f}%")
    st.progress(delivered_pct / 100, text=f"{master_delivered} of {master_total} master assignments delivered ({delivered_pct:.1f}%)")

    # Sort pending / missing master assignments first so they are immediately visible.
    master_display = m[["Employee","Title","Customer","Task Address","Delivery Status"]].copy()
    master_display["_sort"] = master_display["Delivery Status"].map(
        {"Not found in daily report": 0, "Delivered": 1}
    ).fillna(2)
    master_display = master_display.sort_values(["_sort","Employee","Title"]).drop(columns="_sort")
    st.dataframe(master_display,use_container_width=True,hide_index=True)
    st.subheader("Double punch review")
    flagged=view[view["Punch Check"].ne("Normal")]
    if flagged.empty: st.success("No possible duplicate punches detected in this period.")
    else: st.dataframe(flagged[["Employee","Title","Customer","Started","Completed","Duration","Punch Note"]],use_container_width=True,hide_index=True)
with t2:
    # Include master-list employees even when they have zero daily punches.
    daily_to_master = {norm(k): norm(v) for k, v in mapping.items()}
    master_employees = set(m["Employee"].dropna().astype(str).str.strip().tolist())
    daily_employee_names = set(d["Employee"].dropna().astype(str).str.strip().tolist())
    available_employees = sorted(master_employees | daily_employee_names)
    if available_employees:
        who=st.selectbox("Choose employee",available_employees)
        who_key = norm(who)
        # Daily records can use a mapped alias; master assignments use the canonical master employee.
        daily_names_for_who = {name for name in daily_employee_names
                               if norm(mapping.get(norm(name), name)) == who_key}
        e=view[view["Employee"].isin(daily_names_for_who | ({who} if who in daily_employee_names else set()))].sort_values("Started")
        assigned = m[m["Employee"].astype(str).str.strip().map(norm).eq(who_key)].copy()
        missing = assigned[assigned["Delivery Status"].eq("Not found in daily report")]
        delivered_assignments = assigned[assigned["Delivery Status"].eq("Delivered")]
        avg_accuracy = e["Accuracy Numeric"].mean()
        a=st.columns(6)
        a[0].metric("Daily records",len(e))
        a[1].metric("Completed",int(e["Status"].str.lower().eq("completed").sum()))
        a[2].metric("Double punch flags",int(e["Punch Check"].ne("Normal").sum()))
        a[3].metric("Master assignments",len(assigned))
        a[4].metric("Not found in daily report",len(missing))
        a[5].metric("Average data accuracy",f"{avg_accuracy:.1f}%" if pd.notna(avg_accuracy) else "N/A")
        avg=e["Duration Seconds"].mean()
        st.metric("Average delivery duration",f"{avg:.1f} sec" if pd.notna(avg) else "N/A")

        st.subheader("Daily delivery / punch history")
        if e.empty:
            st.info("No daily delivery records found for this employee in the selected reporting period.")
        else:
            cols=["Delivery Date","Title","Customer","Status","Start Time","End Time","Duration","Accuracy Display","Punch Check","Master Match","Task Address"]
            cols=[c for c in cols if c in e.columns]
            st.dataframe(e[cols],use_container_width=True,hide_index=True)

        st.subheader("Master-list tasks not found in daily report")
        st.caption("These are assigned master-list entries for this employee that have no matching daily delivery record.")
        if missing.empty:
            st.success("No missing master-list deliveries for this employee.")
        else:
            st.warning(f"{len(missing)} assigned task(s) were not found in the daily report.")
            st.dataframe(missing[["Employee","Title","Customer","Task Address","Delivery Status"]],use_container_width=True,hide_index=True)

        with st.expander("All master-list assignments for this employee"):
            if assigned.empty:
                st.info("This employee has no assignments in the uploaded master list.")
            else:
                st.dataframe(assigned[["Employee","Title","Customer","Task Address","Delivery Status"]],use_container_width=True,hide_index=True)

        if not e.empty:
            st.download_button("Download employee delivery report CSV",e.drop(columns=[c for c in e.columns if c.startswith("_")],errors="ignore").to_csv(index=False).encode("utf-8-sig"),
                file_name=f"{norm(who).replace(' ','_')}_delivery_report.csv",mime="text/csv")
        if not assigned.empty:
            st.download_button("Download employee missing-task list CSV",missing.to_csv(index=False).encode("utf-8-sig"),
                file_name=f"{norm(who).replace(' ','_')}_missing_tasks.csv",mime="text/csv")
        try:
            pdf_bytes = employee_pdf(who,e,assigned,missing)
            st.download_button("Download employee report PDF",pdf_bytes,
                file_name=f"{norm(who).replace(' ','_')}_delivery_report.pdf",mime="application/pdf")
        except ModuleNotFoundError:
            st.error("PDF export requires ReportLab. Add `reportlab>=4.2` to requirements.txt and redeploy the app.")
st.divider()
st.download_button("⬇️ Download full Excel report",export_xlsx(view,m),file_name="Delivery_Monitoring_Report.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
st.caption("Possible double punches are review flags, not proof of misconduct. Repeated customer visits may be legitimate.")
