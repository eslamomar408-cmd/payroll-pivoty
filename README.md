# Cost Center Pivoty V6

V6 fixes the Excel export crash caused by merged title cells.

## Fix
The export workbook still includes:
- report title in row 1
- subtitle in row 2
- table headers in row 4
- data from row 5 onward
- separate sheets for Status, New Cost Centers, Missing Cost Centers, and Employee Transfers

The column-width routine now works safely with merged title cells.

## Deployment
Replace the existing `app.py` in your GitHub `payroll-pivoty` repository with the V6 `app.py` and commit the change.
Streamlit should redeploy automatically.
