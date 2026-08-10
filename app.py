
import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Cost Center Pivoty", page_icon="📊", layout="wide")
DATA_ZIP = Path(__file__).with_name("Cost Center Year 2026.zip")

MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4,
    "may": 5, "jun": 6, "jul": 7, "aug": 8,
    "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}

def month_from_filename(name):
    low = name.lower()
    for key, number in MONTH_MAP.items():
        if key in low:
            return pd.Timestamp(2026, number, 1)
    return pd.NaT

@st.cache_data
def load_all():
    frames = []
    with zipfile.ZipFile(DATA_ZIP) as z:
        for name in z.namelist():
            if not name.lower().endswith(".xlsx"):
                continue
            raw = z.read(name)
            df = pd.read_excel(io.BytesIO(raw), sheet_name=0)
            df.columns = [str(c).strip() for c in df.columns]
            df["Month"] = month_from_filename(name)
            df["Source File"] = Path(name).name
            frames.append(df)
    data = pd.concat(frames, ignore_index=True)
    data["Code"] = data["Code"].astype(str).str.strip()
    for c in ["Cost Center", "Cost Center Des", "Personnel Area", "Personnel Subarea",
              "Position", "Nation", "Employee Name"]:
        data[c] = data[c].fillna("Unknown").astype(str).str.strip()
    data["Joining Date"] = pd.to_datetime(data["Joining Date"], errors="coerce")
    data["Separation Date"] = pd.to_datetime(data["Separation Date"], errors="coerce")
    return data

data = load_all()

def build_payroll_analytics_excel(filtered_data, latest_month, previous_month):
    """Create a formatted Payroll Analytics workbook in memory."""
    from io import BytesIO

    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"

    title_fill = PatternFill("solid", fgColor="C8102E")
    dark_fill = PatternFill("solid", fgColor="2F3542")
    light_fill = PatternFill("solid", fgColor="F2F4F7")
    green_fill = PatternFill("solid", fgColor="E7F6EC")
    red_fill = PatternFill("solid", fgColor="FDEBEC")
    white_font = Font(color="FFFFFF", bold=True)
    title_font = Font(color="FFFFFF", bold=True, size=20)
    subtitle_font = Font(color="FFFFFF", italic=True, size=11)
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D9D9D9")

    latest_export = filtered_data[filtered_data["Month"] == latest_month].copy()
    previous_export = (
        filtered_data[filtered_data["Month"] == previous_month].copy()
        if previous_month is not None else filtered_data.iloc[0:0].copy()
    )

    latest_codes_export = set(latest_export["Code"])
    previous_codes_export = set(previous_export["Code"])
    joiners_export = latest_codes_export - previous_codes_export
    leavers_export = previous_codes_export - latest_codes_export

    latest_cc_export = latest_export.drop_duplicates("Code").set_index("Code")["Cost Center"]
    prev_cc_export = previous_export.drop_duplicates("Code").set_index("Code")["Cost Center"]
    common_export = latest_cc_export.index.intersection(prev_cc_export.index)
    movers_export = [
        code for code in common_export
        if latest_cc_export.loc[code] != prev_cc_export.loc[code]
    ]

    current_ccs_export = set(latest_export["Cost Center"].unique())
    previous_ccs_export = set(previous_export["Cost Center"].unique())
    new_ccs_export = current_ccs_export - previous_ccs_export
    missing_ccs_export = previous_ccs_export - current_ccs_export

    # Dashboard title
    ws.merge_cells("A1:H2")
    ws["A1"] = "PAYROLL ANALYTICS"
    ws["A1"].fill = title_fill
    ws["A1"].font = title_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A3:H3")
    ws["A3"] = "Cost Center & Headcount Dashboard"
    ws["A3"].fill = title_fill
    ws["A3"].font = subtitle_font
    ws["A3"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A4:H4")
    ws["A4"] = f"Period: Jan–{pd.Timestamp(latest_month).strftime('%b %Y')} | Comparison: " + (
        f"{pd.Timestamp(previous_month).strftime('%b %Y')} → {pd.Timestamp(latest_month).strftime('%b %Y')}"
        if previous_month is not None else "N/A"
    )
    ws["A4"].alignment = Alignment(horizontal="center")
    ws["A4"].font = Font(italic=True, color="666666")

    kpis = [
        ("Headcount", latest_export["Code"].nunique()),
        ("MoM HC Change", latest_export["Code"].nunique() - previous_export["Code"].nunique()),
        ("Joiners", len(joiners_export)),
        ("Leavers", len(leavers_export)),
        ("CC Movers", len(movers_export)),
        ("New Cost Centers", len(new_ccs_export)),
        ("Missing Cost Centers", len(missing_ccs_export)),
    ]
    for i, (label, value) in enumerate(kpis, start=1):
        col = i
        cell = ws.cell(6, col, label)
        cell.fill = dark_fill
        cell.font = white_font
        cell.alignment = Alignment(horizontal="center")
        v = ws.cell(7, col, value)
        v.font = Font(bold=True, size=16)
        v.alignment = Alignment(horizontal="center")
        v.fill = light_fill
        v.border = Border(bottom=thin)

    # Monthly headcount table
    monthly_export = (
        filtered_data.groupby("Month")["Code"].nunique()
        .reset_index(name="Headcount").sort_values("Month")
    )
    ws["A10"] = "Monthly Headcount Trend"
    ws["A10"].font = Font(bold=True, size=13)
    ws["A11"], ws["B11"] = "Month", "Headcount"
    for c in ws[11][:2]:
        c.fill = title_fill
        c.font = header_font
    for r, row in enumerate(monthly_export.itertuples(index=False), start=12):
        ws.cell(r, 1, pd.Timestamp(row.Month).strftime("%b-%Y"))
        ws.cell(r, 2, int(row.Headcount))

    if len(monthly_export):
        chart = LineChart()
        chart.title = "Monthly Headcount"
        chart.y_axis.title = "Headcount"
        chart.x_axis.title = "Month"
        data_ref = Reference(ws, min_col=2, min_row=11, max_row=11 + len(monthly_export))
        cats_ref = Reference(ws, min_col=1, min_row=12, max_row=11 + len(monthly_export))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.height = 7
        chart.width = 13
        ws.add_chart(chart, "D10")

    # Top cost centers
    cc_export = (
        latest_export.groupby(["Cost Center", "Cost Center Des"])["Code"]
        .nunique().reset_index(name="Headcount")
        .sort_values("Headcount", ascending=False)
    )
    ws["A22"] = "Top Cost Centers"
    ws["A22"].font = Font(bold=True, size=13)
    for j, h in enumerate(["Cost Center", "Description", "Headcount"], start=1):
        c = ws.cell(23, j, h)
        c.fill = title_fill
        c.font = header_font
    for r, row in enumerate(cc_export.head(15).itertuples(index=False), start=24):
        ws.cell(r, 1, row[0]); ws.cell(r, 2, row[1]); ws.cell(r, 3, int(row[2]))

    # Generic helper
    def write_df(sheet_name, df, title=None):
        sh = wb.create_sheet(sheet_name)
        if title:
            sh.merge_cells(start_row=1, start_column=1, end_row=2, end_column=max(1, len(df.columns)))
            sh.cell(1, 1, title)
            sh.cell(1, 1).fill = title_fill
            sh.cell(1, 1).font = title_font
            sh.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
            header_row = 4
        else:
            header_row = 1
        for j, col in enumerate(df.columns, start=1):
            c = sh.cell(header_row, j, str(col))
            c.fill = dark_fill
            c.font = white_font
            c.alignment = Alignment(horizontal="center")
        for i, row in enumerate(df.itertuples(index=False), start=header_row + 1):
            for j, value in enumerate(row, start=1):
                if isinstance(value, pd.Timestamp):
                    value = value.to_pydatetime()
                sh.cell(i, j, value)
        sh.freeze_panes = f"A{header_row+1}"
        sh.auto_filter.ref = f"A{header_row}:{get_column_letter(max(1,len(df.columns)))}{max(header_row, header_row+len(df))}"
        for col_idx in range(1, max(1, len(df.columns)) + 1):
            max_len = len(str(df.columns[col_idx-1])) if len(df.columns) else 10
            for cell in sh[get_column_letter(col_idx)][header_row: min(sh.max_row, header_row+200)]:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            sh.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 12), 40)
        return sh

    # Cost center changes with inferred reasons
    prev_emp_export = previous_export.drop_duplicates("Code").set_index("Code") if len(previous_export) else pd.DataFrame()
    curr_emp_export = latest_export.drop_duplicates("Code").set_index("Code")

    change_rows = []
    for cc in sorted(new_ccs_export):
        people = latest_export.loc[latest_export["Cost Center"] == cc, "Code"].astype(str).unique().tolist()
        sources, newcomers = [], 0
        for code in people:
            if len(previous_export) and code in prev_emp_export.index:
                src_cc = prev_emp_export.loc[code, "Cost Center"]
                if src_cc != cc:
                    sources.append(src_cc)
            else:
                newcomers += 1
        source_counts = pd.Series(sources).value_counts()
        reason_parts = []
        if len(sources):
            reason_parts.append("Transferred from " + ", ".join(f"{k} ({v})" for k, v in source_counts.head(5).items()))
        if newcomers:
            reason_parts.append(f"Newly appearing employees ({newcomers})")
        desc = latest_export.loc[latest_export["Cost Center"] == cc, "Cost Center Des"].iloc[0]
        change_rows.append([cc, desc, "NEW", 0, len(people), len(people), "; ".join(reason_parts) or "No clear inferred reason"])

    for cc in sorted(missing_ccs_export):
        people = previous_export.loc[previous_export["Cost Center"] == cc, "Code"].astype(str).unique().tolist()
        destinations, disappeared = [], 0
        for code in people:
            if code in curr_emp_export.index:
                dst = curr_emp_export.loc[code, "Cost Center"]
                if dst != cc:
                    destinations.append(dst)
            else:
                disappeared += 1
        dest_counts = pd.Series(destinations).value_counts()
        reason_parts = []
        if len(destinations):
            reason_parts.append("Transferred to " + ", ".join(f"{k} ({v})" for k, v in dest_counts.head(5).items()))
        if disappeared:
            reason_parts.append(f"No longer appearing ({disappeared})")
        desc = previous_export.loc[previous_export["Cost Center"] == cc, "Cost Center Des"].iloc[0]
        change_rows.append([cc, desc, "MISSING", len(people), 0, -len(people), "; ".join(reason_parts) or "No clear inferred reason"])

    changes_df = pd.DataFrame(change_rows, columns=[
        "Cost Center", "Cost Center Description", "Status",
        "Previous HC", "Current HC", "HC Change", "Inferred Reason"
    ])
    write_df("Cost Center Changes", changes_df, "PAYROLL ANALYTICS – Cost Center Changes")

    # Employee transfers
    transfer_rows = []
    for code in common_export:
        old_cc = prev_cc_export.loc[code]
        new_cc = latest_cc_export.loc[code]
        if old_cc != new_cc:
            transfer_rows.append([
                code,
                curr_emp_export.loc[code, "Employee Name"] if code in curr_emp_export.index else "",
                old_cc, new_cc,
                curr_emp_export.loc[code, "Position"] if code in curr_emp_export.index else ""
            ])
    transfers_df = pd.DataFrame(transfer_rows, columns=[
        "Employee Code", "Employee Name", "From Cost Center", "To Cost Center", "Position"
    ])
    write_df("Movement", transfers_df, "PAYROLL ANALYTICS – Employee Cost Center Movement")

    # Pivot-like summary
    pivot_export = (
        filtered_data.groupby(["Month", "Cost Center", "Cost Center Des"])["Code"]
        .nunique().reset_index(name="Headcount")
    )
    pivot_export["Month"] = pivot_export["Month"].dt.strftime("%b-%Y")
    write_df("Pivot Analysis", pivot_export, "PAYROLL ANALYTICS – Cost Center Headcount Analysis")

    # Employee detail
    details = filtered_data[[
        "Month", "Code", "Employee Name", "Joining Date", "Separation Date",
        "Nation", "Personnel Area", "Personnel Subarea", "Position",
        "Cost Center", "Cost Center Des"
    ]].copy()
    details["Month"] = details["Month"].dt.strftime("%b-%Y")
    write_df("Employee Details", details, "PAYROLL ANALYTICS – Employee Details")

    raw = filtered_data.copy()
    raw["Month"] = raw["Month"].dt.strftime("%b-%Y")
    write_df("Raw Data", raw, "PAYROLL ANALYTICS – Raw Cost Center Data")

    # Dashboard widths / view
    for col, width in {"A":18, "B":32, "C":16, "D":18, "E":18, "F":18, "G":20, "H":18}.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A6"
    ws.sheet_view.showGridLines = False

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio.getvalue()

months = sorted(data["Month"].dropna().unique())
month_labels = {m: pd.Timestamp(m).strftime("%b-%Y") for m in months}

st.title("📊 Cost Center Pivoty")
st.caption("Jan–Jul 2026 • Headcount, cost center movement, joiners/leavers and employee drill-down")

with st.sidebar:
    st.header("Filters")
    selected_months = st.multiselect(
        "Month", months, default=months,
        format_func=lambda x: pd.Timestamp(x).strftime("%b-%Y")
    )
    areas = sorted(data["Personnel Area"].unique())
    selected_areas = st.multiselect("Personnel Area", areas, default=areas)
    subareas = sorted(data["Personnel Subarea"].unique())
    selected_subareas = st.multiselect("Personnel Subarea", subareas, default=subareas)
    ccs = sorted(data["Cost Center"].unique())
    selected_ccs = st.multiselect("Cost Center", ccs, default=ccs)
    positions = sorted(data["Position"].unique())
    selected_positions = st.multiselect("Position", positions, default=positions)
    nations = sorted(data["Nation"].unique())
    selected_nations = st.multiselect("Nationality", nations, default=nations)

f = data[
    data["Month"].isin(selected_months)
    & data["Personnel Area"].isin(selected_areas)
    & data["Personnel Subarea"].isin(selected_subareas)
    & data["Cost Center"].isin(selected_ccs)
    & data["Position"].isin(selected_positions)
    & data["Nation"].isin(selected_nations)
].copy()

latest = max(selected_months) if selected_months else data["Month"].max()
latest_df = f[f["Month"] == latest].copy()
prev_candidates = [m for m in months if m < latest]
previous = max(prev_candidates) if prev_candidates else None
previous_df = f[f["Month"] == previous].copy() if previous is not None else f.iloc[0:0]

latest_codes = set(latest_df["Code"])
previous_codes = set(previous_df["Code"])
joiner_codes = latest_codes - previous_codes
leaver_codes = previous_codes - latest_codes

# Movement = same employee in both selected comparison months, but cost center changed.
latest_cc = latest_df.drop_duplicates("Code").set_index("Code")["Cost Center"]
prev_cc = previous_df.drop_duplicates("Code").set_index("Code")["Cost Center"]
common = latest_cc.index.intersection(prev_cc.index)
movers = pd.DataFrame({
    "Code": common,
    "Previous Cost Center": prev_cc.loc[common].values,
    "Current Cost Center": latest_cc.loc[common].values
})
movers = movers[movers["Previous Cost Center"] != movers["Current Cost Center"]]

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric(f"Headcount • {pd.Timestamp(latest).strftime('%b-%Y')}", f"{latest_df['Code'].nunique():,}")
if previous is not None:
    hc_change = latest_df["Code"].nunique() - previous_df["Code"].nunique()
    c2.metric("MoM Headcount Change", f"{hc_change:+,}")
else:
    c2.metric("MoM Headcount Change", "—")
c3.metric("Joiners vs Previous Month", f"{len(joiner_codes):,}")
c4.metric("Leavers vs Previous Month", f"{len(leaver_codes):,}")
c5.metric("Cost Center Movers", f"{len(movers):,}")

excel_bytes = build_payroll_analytics_excel(f, latest, previous)
st.download_button(
    "📥 Export Payroll Analytics to Excel",
    data=excel_bytes,
    file_name=f"Payroll_Analytics_Cost_Center_{pd.Timestamp(latest).strftime('%b_%Y')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    use_container_width=False
)
st.caption("Excel export includes Dashboard, Cost Center Changes, Movement, Pivot Analysis, Employee Details and Raw Data.")

st.divider()

tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs(
    ["Overview", "Pivot Builder", "Movement", "Cost Center Changes", "Ask Your Data", "Employee Drill-down"]
)

with tab1:
    monthly = f.groupby("Month")["Code"].nunique().reset_index(name="Headcount").sort_values("Month")
    fig = px.line(monthly, x="Month", y="Headcount", markers=True, title="Monthly Headcount Trend")
    st.plotly_chart(fig, use_container_width=True)

    cc_hc = (latest_df.groupby(["Cost Center", "Cost Center Des"])["Code"]
             .nunique().reset_index(name="Headcount")
             .sort_values("Headcount", ascending=False))
    left, right = st.columns([1.35, 1])
    with left:
        st.subheader("Headcount by Cost Center")
        st.dataframe(cc_hc, use_container_width=True, hide_index=True)
    with right:
        top = cc_hc.head(15)
        fig2 = px.bar(top, x="Headcount", y="Cost Center", orientation="h",
                      title="Top 15 Cost Centers by Headcount")
        fig2.update_layout(yaxis={"categoryorder": "total ascending"})
        st.plotly_chart(fig2, use_container_width=True)

with tab2:
    st.subheader("🧩 Pivot Builder")
    dims = ["Month", "Cost Center", "Cost Center Des", "Personnel Area",
            "Personnel Subarea", "Position", "Nation"]
    p1, p2 = st.columns(2)
    row = p1.selectbox("Rows", dims, index=1)
    col = p2.selectbox("Columns", ["None"] + dims, index=1)
    temp = f.copy()
    temp["Month"] = temp["Month"].dt.strftime("%b-%Y")
    if col == "None":
        pivot = temp.groupby(row)["Code"].nunique().reset_index(name="Headcount")
        pivot = pivot.sort_values("Headcount", ascending=False)
    else:
        pivot = pd.pivot_table(
            temp, index=row, columns=col, values="Code",
            aggfunc=pd.Series.nunique, fill_value=0,
            margins=True, margins_name="Grand Total"
        )
    st.dataframe(pivot, use_container_width=True)

with tab3:
    if previous is None:
        st.info("A previous month is required for movement analysis.")
    else:
        st.subheader(
            f"Movement: {pd.Timestamp(previous).strftime('%b-%Y')} → {pd.Timestamp(latest).strftime('%b-%Y')}"
        )
        a, b, c = st.columns(3)
        with a:
            st.markdown("**Joiners / Newly Appearing Employees**")
            joiners = latest_df[latest_df["Code"].isin(joiner_codes)][
                ["Code", "Employee Name", "Joining Date", "Cost Center", "Cost Center Des", "Position"]
            ].drop_duplicates("Code")
            st.dataframe(joiners, use_container_width=True, hide_index=True)
        with b:
            st.markdown("**Leavers / No Longer Appearing**")
            leavers = previous_df[previous_df["Code"].isin(leaver_codes)][
                ["Code", "Employee Name", "Separation Date", "Cost Center", "Cost Center Des", "Position"]
            ].drop_duplicates("Code")
            st.dataframe(leavers, use_container_width=True, hide_index=True)
        with c:
            st.markdown("**Cost Center Movers**")
            names = latest_df.drop_duplicates("Code").set_index("Code")["Employee Name"]
            movers_view = movers.copy()
            movers_view.insert(1, "Employee Name", movers_view["Code"].map(names))
            st.dataframe(movers_view, use_container_width=True, hide_index=True)

        old = previous_df.groupby("Cost Center")["Code"].nunique()
        new = latest_df.groupby("Cost Center")["Code"].nunique()
        movement = pd.concat([old.rename("Previous HC"), new.rename("Current HC")], axis=1).fillna(0)
        movement["Change"] = movement["Current HC"] - movement["Previous HC"]
        movement = movement.reset_index().sort_values("Change", ascending=False)
        st.markdown("**Cost Center Headcount Change**")
        st.dataframe(movement, use_container_width=True, hide_index=True)

with tab4:
    st.subheader("🧠 Cost Center Changes & Reason Analysis")

    if previous is None:
        st.info("A previous month is required for Cost Center comparison.")
    else:
        current_ccs = set(latest_df["Cost Center"].dropna().unique())
        previous_ccs = set(previous_df["Cost Center"].dropna().unique())

        new_ccs = current_ccs - previous_ccs
        missing_ccs = previous_ccs - current_ccs
        continuing_ccs = current_ccs & previous_ccs

        n1, n2, n3 = st.columns(3)
        n1.metric(
            f"New Cost Centers in {pd.Timestamp(latest).strftime('%b-%Y')}",
            len(new_ccs)
        )
        n2.metric(
            f"Missing Cost Centers in {pd.Timestamp(latest).strftime('%b-%Y')}",
            len(missing_ccs)
        )
        n3.metric("Continuing Cost Centers", len(continuing_ccs))

        st.caption(
            "Reason analysis is inferred from employee movement between the two monthly files. "
            "It is not an official management reason unless such a reason exists in the source data."
        )

        # Employee lookup tables for both months
        prev_emp = previous_df.drop_duplicates("Code").set_index("Code")
        curr_emp = latest_df.drop_duplicates("Code").set_index("Code")
        prev_codes_all = set(prev_emp.index)
        curr_codes_all = set(curr_emp.index)

        def describe_missing_cc(cc):
            people = previous_df.loc[previous_df["Cost Center"] == cc, "Code"].dropna().astype(str).unique().tolist()
            moved = []
            left = []
            stayed_same_code_missing = []

            for code in people:
                if code in curr_emp.index:
                    dest = curr_emp.loc[code, "Cost Center"]
                    if dest != cc:
                        moved.append((code, dest))
                    else:
                        stayed_same_code_missing.append(code)
                else:
                    left.append(code)

            moved_df = pd.DataFrame(moved, columns=["Code", "Destination"]) if moved else pd.DataFrame(columns=["Code", "Destination"])
            dest_summary = (
                moved_df.groupby("Destination")["Code"].count()
                .sort_values(ascending=False)
                if not moved_df.empty else pd.Series(dtype="int64")
            )

            total = len(people)
            moved_count = len(moved)
            left_count = len(left)

            reasons = []
            if moved_count:
                top_dests = ", ".join([f"{dest} ({cnt})" for dest, cnt in dest_summary.head(3).items()])
                reasons.append(f"{moved_count} employee(s) transferred to other Cost Centers: {top_dests}")
            if left_count:
                reasons.append(f"{left_count} employee(s) no longer appear in the current month")
            if not reasons:
                reasons.append("No clear employee movement reason could be inferred")

            return total, moved_count, left_count, "; ".join(reasons)

        def describe_new_cc(cc):
            people = latest_df.loc[latest_df["Cost Center"] == cc, "Code"].dropna().astype(str).unique().tolist()
            transferred = []
            new_people = []

            for code in people:
                if code in prev_emp.index:
                    source = prev_emp.loc[code, "Cost Center"]
                    if source != cc:
                        transferred.append((code, source))
                else:
                    new_people.append(code)

            trans_df = pd.DataFrame(transferred, columns=["Code", "Source"]) if transferred else pd.DataFrame(columns=["Code", "Source"])
            source_summary = (
                trans_df.groupby("Source")["Code"].count()
                .sort_values(ascending=False)
                if not trans_df.empty else pd.Series(dtype="int64")
            )

            total = len(people)
            transferred_count = len(transferred)
            new_count = len(new_people)

            reasons = []
            if transferred_count:
                top_sources = ", ".join([f"{src} ({cnt})" for src, cnt in source_summary.head(3).items()])
                reasons.append(f"{transferred_count} employee(s) transferred from existing Cost Centers: {top_sources}")
            if new_count:
                reasons.append(f"{new_count} employee(s) newly appear in the current month")
            if not reasons:
                reasons.append("No clear employee movement reason could be inferred")

            return total, transferred_count, new_count, "; ".join(reasons)

        # Build analysis tables
        new_rows = []
        for cc in sorted(new_ccs):
            desc = latest_df.loc[latest_df["Cost Center"] == cc, "Cost Center Des"]
            cc_desc = desc.iloc[0] if len(desc) else "Unknown"
            total, transferred_count, new_count, reason = describe_new_cc(cc)
            new_rows.append({
                "Cost Center": cc,
                "Cost Center Description": cc_desc,
                "July/Current HC": total,
                "Transferred In": transferred_count,
                "New Employees": new_count,
                "Inferred Reason": reason
            })
        new_reason_df = pd.DataFrame(new_rows)

        missing_rows = []
        for cc in sorted(missing_ccs):
            desc = previous_df.loc[previous_df["Cost Center"] == cc, "Cost Center Des"]
            cc_desc = desc.iloc[0] if len(desc) else "Unknown"
            total, moved_count, left_count, reason = describe_missing_cc(cc)
            missing_rows.append({
                "Cost Center": cc,
                "Cost Center Description": cc_desc,
                "June/Previous HC": total,
                "Transferred Out": moved_count,
                "No Longer Appearing": left_count,
                "Inferred Reason": reason
            })
        missing_reason_df = pd.DataFrame(missing_rows)

        left, right = st.columns(2)
        with left:
            st.markdown(
                f"### 🆕 New in {pd.Timestamp(latest).strftime('%b-%Y')}"
            )
            if new_reason_df.empty:
                st.success("No new Cost Centers found.")
            else:
                st.dataframe(new_reason_df, use_container_width=True, hide_index=True)

        with right:
            st.markdown(
                f"### ❌ Missing in {pd.Timestamp(latest).strftime('%b-%Y')}"
            )
            if missing_reason_df.empty:
                st.success("No missing Cost Centers found.")
            else:
                st.dataframe(missing_reason_df, use_container_width=True, hide_index=True)

        st.markdown("### Full Cost Center Status Comparison")

        prev_summary = (
            previous_df.groupby(["Cost Center", "Cost Center Des"])["Code"]
            .nunique().reset_index(name="Previous HC")
        )
        curr_summary = (
            latest_df.groupby(["Cost Center", "Cost Center Des"])["Code"]
            .nunique().reset_index(name="Current HC")
        )

        status = prev_summary.merge(
            curr_summary,
            on=["Cost Center", "Cost Center Des"],
            how="outer"
        ).fillna(0)

        status["Previous HC"] = status["Previous HC"].astype(int)
        status["Current HC"] = status["Current HC"].astype(int)
        status["HC Change"] = status["Current HC"] - status["Previous HC"]

        def classify(r):
            if r["Previous HC"] == 0 and r["Current HC"] > 0:
                return "NEW"
            if r["Previous HC"] > 0 and r["Current HC"] == 0:
                return "MISSING"
            return "CONTINUING"

        status["Status"] = status.apply(classify, axis=1)

        # Add inferred reasons to NEW / MISSING rows
        reason_map = {}
        if not new_reason_df.empty:
            reason_map.update(dict(zip(new_reason_df["Cost Center"], new_reason_df["Inferred Reason"])))
        if not missing_reason_df.empty:
            reason_map.update(dict(zip(missing_reason_df["Cost Center"], missing_reason_df["Inferred Reason"])))

        status["Inferred Reason"] = status["Cost Center"].map(reason_map).fillna("")
        status = status.sort_values(["Status", "HC Change"], ascending=[True, False])
        st.dataframe(status, use_container_width=True, hide_index=True)

        st.markdown("### Employee Transfer Details")
        transfer_rows = []
        for code in common:
            old_cc = prev_cc.loc[code]
            new_cc = latest_cc.loc[code]
            if old_cc != new_cc:
                transfer_rows.append({
                    "Code": code,
                    "Employee Name": curr_emp.loc[code, "Employee Name"] if code in curr_emp.index else "",
                    "From Cost Center": old_cc,
                    "To Cost Center": new_cc,
                    "Position": curr_emp.loc[code, "Position"] if code in curr_emp.index else ""
                })
        transfer_detail = pd.DataFrame(transfer_rows)
        if transfer_detail.empty:
            st.info("No employee Cost Center transfers found between the selected months.")
        else:
            st.dataframe(transfer_detail, use_container_width=True, hide_index=True)

with tab5:
    st.subheader("💬 Ask Your Data")
    q = st.text_input(
        "Examples: highest headcount cost center, new cost centers, missing cost centers, headcount by position, monthly trend, cost center movers"
    ).lower().strip()

    if q:
        if ("reason" in q or "why" in q) and ("cost center" in q):
            current_ccs = set(latest_df["Cost Center"].dropna().unique())
            previous_ccs = set(previous_df["Cost Center"].dropna().unique()) if previous is not None else set()
            new_ccs = current_ccs - previous_ccs
            missing_ccs = previous_ccs - current_ccs

            rows = []

            prev_emp_q = previous_df.drop_duplicates("Code").set_index("Code") if previous is not None else pd.DataFrame()
            curr_emp_q = latest_df.drop_duplicates("Code").set_index("Code")

            for cc in sorted(new_ccs):
                people = latest_df.loc[latest_df["Cost Center"] == cc, "Code"].dropna().astype(str).unique().tolist()
                from_cc = []
                newcomers = 0
                for code in people:
                    if previous is not None and code in prev_emp_q.index:
                        src = prev_emp_q.loc[code, "Cost Center"]
                        if src != cc:
                            from_cc.append(src)
                    else:
                        newcomers += 1
                src_counts = pd.Series(from_cc).value_counts()
                reason = []
                if len(from_cc):
                    reason.append("Transferred from: " + ", ".join([f"{k} ({v})" for k, v in src_counts.head(3).items()]))
                if newcomers:
                    reason.append(f"Newly appearing employees: {newcomers}")
                rows.append({"Status": "NEW", "Cost Center": cc, "Reason": "; ".join(reason) or "No clear inferred reason"})

            for cc in sorted(missing_ccs):
                people = previous_df.loc[previous_df["Cost Center"] == cc, "Code"].dropna().astype(str).unique().tolist()
                to_cc = []
                disappeared = 0
                for code in people:
                    if code in curr_emp_q.index:
                        dst = curr_emp_q.loc[code, "Cost Center"]
                        if dst != cc:
                            to_cc.append(dst)
                    else:
                        disappeared += 1
                dst_counts = pd.Series(to_cc).value_counts()
                reason = []
                if len(to_cc):
                    reason.append("Transferred to: " + ", ".join([f"{k} ({v})" for k, v in dst_counts.head(3).items()]))
                if disappeared:
                    reason.append(f"No longer appearing: {disappeared}")
                rows.append({"Status": "MISSING", "Cost Center": cc, "Reason": "; ".join(reason) or "No clear inferred reason"})

            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

        elif ("highest" in q or "top" in q or "largest" in q) and "cost center" in q:
            ans = (latest_df.groupby(["Cost Center", "Cost Center Des"])["Code"]
                   .nunique().reset_index(name="Headcount")
                   .sort_values("Headcount", ascending=False))
            st.dataframe(ans, use_container_width=True, hide_index=True)
        elif "position" in q:
            ans = latest_df.groupby("Position")["Code"].nunique().reset_index(name="Headcount").sort_values("Headcount", ascending=False)
            st.dataframe(ans, use_container_width=True, hide_index=True)
        elif "nation" in q or "nationality" in q:
            ans = latest_df.groupby("Nation")["Code"].nunique().reset_index(name="Headcount").sort_values("Headcount", ascending=False)
            st.dataframe(ans, use_container_width=True, hide_index=True)
        elif "trend" in q or "month" in q:
            st.dataframe(monthly.assign(Month=monthly["Month"].dt.strftime("%b-%Y")), use_container_width=True, hide_index=True)
        elif ("new" in q and "cost center" in q):
            current_ccs = set(latest_df["Cost Center"].dropna().unique())
            previous_ccs = set(previous_df["Cost Center"].dropna().unique()) if previous is not None else set()
            new_ccs = current_ccs - previous_ccs
            ans = (
                latest_df[latest_df["Cost Center"].isin(new_ccs)]
                .groupby(["Cost Center", "Cost Center Des"])["Code"]
                .nunique().reset_index(name="Headcount")
                .sort_values("Headcount", ascending=False)
            )
            st.dataframe(ans, use_container_width=True, hide_index=True)
        elif (("missing" in q or "not existing" in q or "not exist" in q) and "cost center" in q):
            current_ccs = set(latest_df["Cost Center"].dropna().unique())
            previous_ccs = set(previous_df["Cost Center"].dropna().unique()) if previous is not None else set()
            missing_ccs = previous_ccs - current_ccs
            ans = (
                previous_df[previous_df["Cost Center"].isin(missing_ccs)]
                .groupby(["Cost Center", "Cost Center Des"])["Code"]
                .nunique().reset_index(name="Previous Headcount")
                .sort_values("Previous Headcount", ascending=False)
            )
            st.dataframe(ans, use_container_width=True, hide_index=True)
        elif "mover" in q or "move" in q:
            st.dataframe(movers, use_container_width=True, hide_index=True)
        elif "join" in q:
            st.dataframe(latest_df[latest_df["Code"].isin(joiner_codes)], use_container_width=True, hide_index=True)
        elif "leave" in q or "leaver" in q:
            st.dataframe(previous_df[previous_df["Code"].isin(leaver_codes)], use_container_width=True, hide_index=True)
        else:
            st.info("Try: highest headcount cost center / new cost centers / missing cost centers / headcount by position / monthly trend / cost center movers")

with tab6:
    search = st.text_input("Search employee code or name")
    emp = f.copy()
    if search:
        s = search.lower()
        emp = emp[
            emp["Code"].str.lower().str.contains(s, na=False)
            | emp["Employee Name"].str.lower().str.contains(s, na=False)
        ]
    cols = ["Month", "Code", "Employee Name", "Joining Date", "Separation Date",
            "Personnel Area", "Personnel Subarea", "Position", "Cost Center", "Cost Center Des", "Nation"]
    view = emp[cols].copy().sort_values(["Code", "Month"])
    view["Month"] = view["Month"].dt.strftime("%b-%Y")
    st.dataframe(view, use_container_width=True, hide_index=True)

with st.expander("About this version"):
    st.write(
        "This app uses only your Jan–Jul 2026 Cost Center files. "
        "Joiners/leavers are based on whether an employee appears in the current versus previous monthly file. "
        "Cost Center Movers are employees present in both months whose Cost Center changed."
    )
