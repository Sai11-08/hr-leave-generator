"""Streamlit app: Monthly Detailed Attendance Report (.xlsx) -> LeaveEntries.csv

Run:  streamlit run app.py
"""

from datetime import date

import pandas as pd
import streamlit as st

from converter import (
    DEFAULT_EXCLUDE_CODES, DEFAULT_SKIP_SHEETS, OUTPUT_COLUMNS, Settings,
    build_entries, parse_workbook, to_csv,
)

st.set_page_config(page_title="LOP Leave Entries Generator", layout="wide")
st.title("LOP Leave Entries Generator")
st.caption(
    "Upload the *Monthly Detailed Attendance Report* Excel. Every day with status **A** "
    "becomes an LOP entry; consecutive absent days are merged into one From–To range."
)

uploaded = st.file_uploader("Monthly_DetailedReportForEmployee.xlsx", type=["xlsx"])
if not uploaded:
    st.stop()

try:
    employees = parse_workbook(uploaded)
except Exception as exc:  # show a readable error instead of a stack trace
    st.error(f"Could not read this file as a Monthly Detailed Attendance Report: {exc}")
    st.stop()

if not employees:
    st.warning("No employee blocks were found in this workbook.")
    st.stop()

all_sheets = sorted({e.sheet for e in employees})
all_statuses = sorted({s for e in employees for s in e.statuses if s})

# ---------------- Sidebar settings ----------------
with st.sidebar:
    st.header("Filters")
    sheets = st.multiselect(
        "Sheets to include", all_sheets,
        default=[s for s in all_sheets if s not in DEFAULT_SKIP_SHEETS],
        help=f"Not calculated by default: {', '.join(DEFAULT_SKIP_SHEETS)}",
    )
    exclude_text = st.text_area(
        "Exclude employee codes (one per line)", "\n".join(DEFAULT_EXCLUDE_CODES),
        height=200,
    )
    code_pattern = st.text_input(
        "Employee code must match (optional regex)", "",
        help="Leave empty to include every code not excluded above.",
    )
    absent_statuses = st.multiselect(
        "Statuses treated as LOP", all_statuses,
        default=[s for s in ["A"] if s in all_statuses],
    )

    st.header("Output values")
    leave_code = st.text_input("LeaveCode", "LOP")
    approved_by = st.text_input("ApprovedBy", "HR Team")
    remarks = st.text_input("Remarks", "LOP")
    reason = st.text_input("Reason", "Attendance not regularized")
    session = st.text_input("Session", "All")
    leave_status = st.text_input("LeaveStatus", "1")
    is_approved = st.selectbox("IsApproved", ["TRUE", "FALSE"])

settings = Settings(
    absent_statuses=set(absent_statuses),
    code_pattern=code_pattern.strip(),
    exclude_codes={c.strip() for c in exclude_text.splitlines() if c.strip()},
    sheets=set(sheets),
    leave_status=leave_status, leave_code=leave_code, is_approved=is_approved,
    approved_by=approved_by, remarks=remarks, reason=reason, session=session,
)

try:
    entries = build_entries(employees, settings)
except Exception as exc:
    st.error(f"Invalid settings: {exc}")
    st.stop()

c1, c2, c3 = st.columns(3)
c1.metric("Employees in report", len(employees))
c2.metric("Employees with LOP", len({e["EmployeeCode"] for e in entries}))
c3.metric("Leave entries", len(entries))

# ---------------- Review & edit ----------------
st.subheader("Review leave entries")
st.caption("Untick **Include** to drop a row, or edit a date before downloading.")

df = pd.DataFrame(entries, columns=OUTPUT_COLUMNS + ["_Name", "_Sheet"])
df.insert(0, "Include", True)
df["FromDate"] = pd.to_datetime(df["FromDate"]).dt.date
df["ToDate"] = pd.to_datetime(df["ToDate"]).dt.date
df = df.rename(columns={"_Name": "Name", "_Sheet": "Sheet"})

edited = st.data_editor(
    df,
    hide_index=True,
    width="stretch",
    disabled=["Name", "Sheet"],
    column_config={
        "Include": st.column_config.CheckboxColumn(width="small"),
        "FromDate": st.column_config.DateColumn(format="YYYY-MM-DD"),
        "ToDate": st.column_config.DateColumn(format="YYYY-MM-DD"),
    },
    key="editor",
)

final = edited[edited["Include"]].copy()
bad = final[pd.to_datetime(final["FromDate"]) > pd.to_datetime(final["ToDate"])]
if not bad.empty:
    st.error(f"{len(bad)} row(s) have FromDate after ToDate: {', '.join(bad['EmployeeCode'])}")

for col in ("FromDate", "ToDate"):
    final[col] = final[col].map(lambda d: d.isoformat() if isinstance(d, date) else str(d))

csv_text = to_csv(final.to_dict("records"))
st.download_button(
    "Download LeaveEntries.csv",
    data=csv_text.encode("utf-8"),
    file_name="LeaveEntries.csv",
    mime="text/csv",
    type="primary",
    disabled=not bad.empty or final.empty,
)

# ---------------- Source data for cross-checking ----------------
with st.expander("Attendance status grid (source data)"):
    grid = pd.DataFrame(
        [{"Sheet": e.sheet, "Code": e.code, "Name": e.name,
          **{d.strftime("%d-%b"): s for d, s in zip(e.days, e.statuses)}} for e in employees]
    )
    st.dataframe(grid, hide_index=True, width="stretch")
