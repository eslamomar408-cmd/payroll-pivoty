# Mini Pivoty — Payroll Analytics

This is a small Streamlit web application inspired by the Pivoty concept.

## What it includes

- Web-based filters
- Payroll KPIs
- Actual vs Budget
- Variance analysis
- Pivot Builder
- Monthly trend
- Simple "Ask Your Data" text questions
- Excel-based sample data

## How to run it on Windows

1. Install Python 3.11+ from python.org.
2. Open Command Prompt inside this project folder.
3. Run:

   python -m pip install -r requirements.txt

4. Then run:

   python -m streamlit run app.py

5. Your browser will open a local link similar to:

   http://localhost:8501

## To make it an internet link

After the local version works, deploy the same project to:
- Streamlit Community Cloud, or
- an internal company server, or
- Azure / AWS / another cloud platform.

## Next development stages

Version 2:
- Move Excel data to SQL Server/PostgreSQL.
- Create proper Fact and Dimension tables.
- Add user login and permissions.
- Add payroll reconciliation.

Version 3:
- Add an LLM/API to convert natural-language questions into controlled SQL.
- Add variance commentary generation.
- Add audit logs and row-level security.