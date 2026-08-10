# Cost Center Pivoty V4

V4 adds inferred reason analysis for Cost Center creation/disappearance.

## Main logic
For the latest selected month versus the previous selected month:
- NEW Cost Centers
- MISSING Cost Centers
- CONTINUING Cost Centers
- Previous HC / Current HC / HC Change
- Employee transfers between Cost Centers
- Inferred reason for NEW Cost Centers:
  - employees transferred in from other Cost Centers
  - employees newly appearing in current month
- Inferred reason for MISSING Cost Centers:
  - employees transferred out to other Cost Centers
  - employees no longer appearing in current month

Important: inferred reasons are analytical explanations based on employee movement, not official management commentary.

## Deployment
Replace the existing `app.py` in your GitHub repository with this V4 file and commit.
The existing Streamlit app should redeploy automatically.
