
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

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["Overview", "Pivot Builder", "Movement", "Ask Your Data", "Employee Drill-down"]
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
    st.subheader("💬 Ask Your Data")
    q = st.text_input(
        "Examples: highest headcount cost center, headcount by position, headcount by nationality, monthly trend, cost center movers"
    ).lower().strip()

    if q:
        if ("highest" in q or "top" in q or "largest" in q) and "cost center" in q:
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
        elif "mover" in q or "move" in q:
            st.dataframe(movers, use_container_width=True, hide_index=True)
        elif "join" in q:
            st.dataframe(latest_df[latest_df["Code"].isin(joiner_codes)], use_container_width=True, hide_index=True)
        elif "leave" in q or "leaver" in q:
            st.dataframe(previous_df[previous_df["Code"].isin(leaver_codes)], use_container_width=True, hide_index=True)
        else:
            st.info("Try: highest headcount cost center / headcount by position / headcount by nationality / monthly trend / cost center movers")

with tab5:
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
