
import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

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


def build_excel_export(status_df, new_df, missing_df, transfer_df, previous_month, current_month):
    """Create a formatted Excel workbook with visible report titles."""
    output = io.BytesIO()

    previous_label = pd.Timestamp(previous_month).strftime("%b-%Y")
    current_label = pd.Timestamp(current_month).strftime("%b-%Y")

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        sheets = [
            (
                "CC Status Comparison",
                status_df,
                f"Cost Center Status Comparison - {previous_label} vs {current_label}",
                "NEW / MISSING / CONTINUING Cost Centers with headcount change and inferred reasons"
            ),
            (
                "New Cost Centers",
                new_df,
                f"New Cost Centers in {current_label}",
                f"Cost Centers existing in {current_label} but not in {previous_label}"
            ),
            (
                "Missing Cost Centers",
                missing_df,
                f"Missing Cost Centers in {current_label}",
                f"Cost Centers existing in {previous_label} but not in {current_label}"
            ),
            (
                "Employee Transfers",
                transfer_df,
                f"Employee Cost Center Transfers - {previous_label} to {current_label}",
                "Employees appearing in both months whose Cost Center changed"
            ),
        ]

        for sheet_name, df_export, title, subtitle in sheets:
            safe_df = df_export.copy() if df_export is not None else pd.DataFrame()
            safe_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=3)

            ws = writer.book[sheet_name]
            max_col = max(1, len(safe_df.columns))

            # Title and subtitle
            ws.cell(row=1, column=1, value=title)
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
            ws.cell(row=2, column=1, value=subtitle)
            ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)

            ws["A1"].font = __import__("openpyxl").styles.Font(bold=True, size=16)
            ws["A2"].font = __import__("openpyxl").styles.Font(italic=True, size=10)
            ws["A1"].alignment = __import__("openpyxl").styles.Alignment(horizontal="left")
            ws["A2"].alignment = __import__("openpyxl").styles.Alignment(horizontal="left")

            # Header formatting is on row 4 because data starts at startrow=3
            for cell in ws[4]:
                cell.font = __import__("openpyxl").styles.Font(bold=True)

            ws.freeze_panes = "A5"
            if safe_df.shape[0] > 0 and safe_df.shape[1] > 0:
                ws.auto_filter.ref = ws.dimensions

            # Practical column widths
            # Use column indexes directly because merged title cells can create
            # MergedCell objects that do not have a column_letter attribute.
            from openpyxl.utils import get_column_letter

            for col_idx in range(1, max_col + 1):
                letter = get_column_letter(col_idx)
                values = []
                for row_idx in range(1, ws.max_row + 1):
                    value = ws.cell(row=row_idx, column=col_idx).value
                    values.append(str(value) if value is not None else "")
                width = min(max(max((len(v) for v in values), default=0) + 2, 12), 55)
                ws.column_dimensions[letter].width = width

    output.seek(0)
    return output.getvalue()

data = load_all()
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

        st.markdown("### Export")
        export_bytes = build_excel_export(
            status,
            new_reason_df,
            missing_reason_df,
            transfer_detail,
            previous,
            latest
        )
        export_name = (
            f"Cost_Center_Comparison_"
            f"{pd.Timestamp(previous).strftime('%b_%Y')}_vs_"
            f"{pd.Timestamp(latest).strftime('%b_%Y')}.xlsx"
        )
        st.download_button(
            "⬇️ Download Excel Report",
            data=export_bytes,
            file_name=export_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=False
        )
        st.caption(
            "The exported workbook includes report titles at the top of every sheet, "
            "followed by the table headers and data."
        )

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
