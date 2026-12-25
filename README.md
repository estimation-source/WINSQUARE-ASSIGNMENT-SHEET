# Winsquare Assignment Sheet Engine

Streamlit app for inspecting the Winsquare Assignment workbook, auditing external references (such as `[3]GLASS!`), trimming trailing `GLASS` blanks, and rolling over fiscal year labels and dashboard date ranges using Indian FY (April–March) logic.

## Deploy on Streamlit Community Cloud
1. Commit `requirements.txt`, `fy_engine.py`, `rollover_engine.py`, and `app.py` to `main`.
2. Optionally upload `ASSIGNMENT SHEET (FY 26-27).xlsx` as a fallback file (or upload directly in the UI).
3. Set the main file path to `app.py` and deploy.
