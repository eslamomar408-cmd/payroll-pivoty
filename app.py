
import streamlit as st
import pandas as pd
import plotly.express as px
from pathlib import Path

st.set_page_config(
    page_title="Mini Pivoty - Payroll Analytics",
    page_icon="📊",
    layout="wide"
)

DATA_FILE = Path(__file__).with_name("Payroll_Pivoty_Example.xlsx")

@st.cache_data
def load_data():
    payroll = pd.read_excel(DATA_FILE, sheet_name="Payroll_Data")
    budget = pd.read_excel(DATA_FILE, sheet_name="Budget")

    payroll["Month"] = pd.to_datetime(payroll["Month"])
    budget["Month"] = pd.to_datetime(budget["Month"])

    return payroll, budget

payroll, budget = load_data()

st.title("📊 Mini Pivoty — Payroll Analytics")
st.caption("A small web application inspired by the Pivoty concept: filters, KPIs, pivot analysis, charts, and Ask Your Data.")

# ---------------------------
# Sidebar filters
# ---------------------------
st.sidebar.header("Filters")

companies = sorted(payroll["Company"].dropna().unique().tolist())
entities = sorted(payroll["Entity"].dropna().unique().tolist())
departments = sorted(payroll["Department"].dropna().unique().tolist())
cost_centers = sorted(payroll["Cost Center"].dropna().unique().tolist())
months = sorted(payroll["Month"].dropna().unique().tolist())

selected_company = st.sidebar.multiselect("Company", companies, default=companies)
selected_entity = st.sidebar.multiselect("Entity", entities, default=entities)
selected_department = st.sidebar.multiselect("Department", departments, default=departments)
selected_cost_center = st.sidebar.multiselect("Cost Center", cost_centers, default=cost_centers)
selected_months = st.sidebar.multiselect(
    "Month",
    months,
    default=months,
    format_func=lambda x: pd.Timestamp(x).strftime("%b-%Y")
)

filtered = payroll[
    payroll["Company"].isin(selected_company)
    & payroll["Entity"].isin(selected_entity)
    & payroll["Department"].isin(selected_department)
    & payroll["Cost Center"].isin(selected_cost_center)
    & payroll["Month"].isin(selected_months)
].copy()

budget_filtered = budget[
    budget["Department"].isin(selected_department)
    & budget["Month"].isin(selected_months)
].copy()

# ---------------------------
# KPIs
# ---------------------------
actual = filtered["Gross Payroll (AED)"].sum()
budget_value = budget_filtered["Budget Payroll (AED)"].sum()
variance = actual - budget_value
variance_pct = (variance / budget_value) if budget_value else 0
headcount = filtered["Emp No"].nunique()
overtime = filtered["Overtime (AED)"].sum()

c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Actual Payroll", f"AED {actual:,.0f}")
c2.metric("Budget", f"AED {budget_value:,.0f}")
c3.metric("Variance", f"AED {variance:,.0f}", f"{variance_pct:.1%}")
c4.metric("Headcount", f"{headcount:,}")
c5.metric("Overtime", f"AED {overtime:,.0f}")

st.divider()

# ---------------------------
# Ask your data
# ---------------------------
st.subheader("💬 Ask Your Data")
question = st.text_input(
    "Try: 'top departments by payroll', 'overtime by department', 'payroll by cost center', or 'monthly payroll trend'"
)

def answer_question(q: str, data: pd.DataFrame):
    q = q.lower().strip()

    if not q:
        return None, None

    if "overtime" in q and "department" in q:
        result = (
            data.groupby("Department", as_index=False)["Overtime (AED)"]
            .sum()
            .sort_values("Overtime (AED)", ascending=False)
        )
        return "Overtime by Department", result

    if ("top" in q or "highest" in q) and "department" in q:
        result = (
            data.groupby("Department", as_index=False)["Gross Payroll (AED)"]
            .sum()
            .sort_values("Gross Payroll (AED)", ascending=False)
        )
        return "Departments by Payroll Cost", result

    if "cost center" in q:
        result = (
            data.groupby("Cost Center", as_index=False)["Gross Payroll (AED)"]
            .sum()
            .sort_values("Gross Payroll (AED)", ascending=False)
        )
        return "Payroll by Cost Center", result

    if "month" in q or "trend" in q:
        result = (
            data.groupby("Month", as_index=False)["Gross Payroll (AED)"]
            .sum()
            .sort_values("Month")
        )
        result["Month"] = result["Month"].dt.strftime("%b-%Y")
        return "Monthly Payroll Trend", result

    if "employee" in q or "staff" in q or "headcount" in q:
        result = (
            data.groupby("Department")["Emp No"]
            .nunique()
            .reset_index(name="Headcount")
            .sort_values("Headcount", ascending=False)
        )
        return "Headcount by Department", result

    return (
        "I could not understand that question yet.",
        pd.DataFrame(
            {
                "Try one of these examples": [
                    "top departments by payroll",
                    "overtime by department",
                    "payroll by cost center",
                    "monthly payroll trend",
                    "headcount by department",
                ]
            }
        ),
    )

title, answer_df = answer_question(question, filtered)
if title:
    st.markdown(f"**{title}**")
    st.dataframe(answer_df, use_container_width=True, hide_index=True)

# ---------------------------
# Pivot builder
# ---------------------------
st.subheader("🧩 Pivot Builder")

dimension_fields = ["Department", "Cost Center", "GL Account", "Employee Name", "Company", "Entity", "Month"]
measure_fields = {
    "Gross Payroll": "Gross Payroll (AED)",
    "Net Payroll": "Net Payroll (AED)",
    "Basic Salary": "Basic Salary (AED)",
    "Housing": "Housing (AED)",
    "Transport": "Transport (AED)",
    "Overtime": "Overtime (AED)",
    "Bonus": "Bonus (AED)",
    "Deductions": "Deductions (AED)",
}

p1, p2, p3 = st.columns(3)
row_field = p1.selectbox("Rows", dimension_fields, index=0)
column_field = p2.selectbox("Columns", ["None"] + dimension_fields, index=0)
measure_label = p3.selectbox("Values", list(measure_fields.keys()), index=0)
measure = measure_fields[measure_label]

pivot_data = filtered.copy()
if row_field == "Month":
    pivot_data["Month"] = pivot_data["Month"].dt.strftime("%b-%Y")
if column_field == "Month":
    pivot_data["Month"] = pivot_data["Month"].dt.strftime("%b-%Y")

if column_field == "None":
    pivot = (
        pivot_data.groupby(row_field, dropna=False)[measure]
        .sum()
        .reset_index()
        .sort_values(measure, ascending=False)
    )
else:
    pivot = pd.pivot_table(
        pivot_data,
        index=row_field,
        columns=column_field,
        values=measure,
        aggfunc="sum",
        fill_value=0,
        margins=True,
        margins_name="Grand Total",
    )

st.dataframe(pivot, use_container_width=True)

# ---------------------------
# Department Actual vs Budget
# ---------------------------
st.subheader("📈 Actual vs Budget")

actual_dept = (
    filtered.groupby("Department", as_index=False)["Gross Payroll (AED)"]
    .sum()
    .rename(columns={"Gross Payroll (AED)": "Actual"})
)

budget_dept = (
    budget_filtered.groupby("Department", as_index=False)["Budget Payroll (AED)"]
    .sum()
    .rename(columns={"Budget Payroll (AED)": "Budget"})
)

comparison = actual_dept.merge(budget_dept, on="Department", how="outer").fillna(0)
comparison["Variance"] = comparison["Actual"] - comparison["Budget"]
comparison["Variance %"] = comparison.apply(
    lambda r: r["Variance"] / r["Budget"] if r["Budget"] else 0, axis=1
)

melted = comparison.melt(
    id_vars="Department",
    value_vars=["Actual", "Budget"],
    var_name="Scenario",
    value_name="AED"
)
fig = px.bar(
    melted,
    x="Department",
    y="AED",
    color="Scenario",
    barmode="group",
    title="Payroll Actual vs Budget by Department"
)
st.plotly_chart(fig, use_container_width=True)

display_comp = comparison.copy()
display_comp["Actual"] = display_comp["Actual"].map(lambda x: f"{x:,.0f}")
display_comp["Budget"] = display_comp["Budget"].map(lambda x: f"{x:,.0f}")
display_comp["Variance"] = display_comp["Variance"].map(lambda x: f"{x:,.0f}")
display_comp["Variance %"] = display_comp["Variance %"].map(lambda x: f"{x:.1%}")
st.dataframe(display_comp, use_container_width=True, hide_index=True)

# ---------------------------
# Monthly trend
# ---------------------------
st.subheader("📅 Monthly Payroll Trend")
trend = (
    filtered.groupby("Month", as_index=False)["Gross Payroll (AED)"]
    .sum()
    .sort_values("Month")
)
fig2 = px.line(
    trend,
    x="Month",
    y="Gross Payroll (AED)",
    markers=True,
    title="Monthly Gross Payroll"
)
st.plotly_chart(fig2, use_container_width=True)

with st.expander("Raw Payroll Data"):
    st.dataframe(filtered, use_container_width=True, hide_index=True)
