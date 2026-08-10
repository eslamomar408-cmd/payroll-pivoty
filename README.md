# Cost Center Pivoty V5

V5 fixes the Excel export format.

## Excel export improvement
The downloaded workbook now includes a visible title at the top of every worksheet.

Example:
- Row 1: `Cost Center Status Comparison - Jun-2026 vs Jul-2026`
- Row 2: explanation/subtitle
- Row 4: table column headers
- Row 5 onward: data

The workbook contains separate sheets for:
- CC Status Comparison
- New Cost Centers
- Missing Cost Centers
- Employee Transfers

The workbook also includes freeze panes, filters, and adjusted column widths.

## Deployment
Replace the existing `app.py` in your GitHub `payroll-pivoty` repository with the V5 file and commit.
Streamlit should redeploy the same application automatically.
