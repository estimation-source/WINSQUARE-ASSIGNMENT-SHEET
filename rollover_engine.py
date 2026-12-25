from datetime import datetime
from io import BytesIO
import re
import openpyxl
import pandas as pd

from fy_engine import fy_to_date_range

FY_TOKEN_RE = re.compile(r"\b(\d{2})-(\d{2})\b")
EXTERNAL_REF_RE = re.compile(r"\[[^\]]+\][^!]+!")


def inspect_workbook(file_bytes: bytes, max_scan_rows: int = 5000, max_scan_cols: int = 60) -> dict:
    """Inspect workbook sheets, formulas, named ranges, FY tokens, and external links."""
    wb_formulas = openpyxl.load_workbook(BytesIO(file_bytes), data_only=False)
    wb_values = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)

    summary_rows = []
    external_refs = []
    fy_by_sheet = {}
    total_formulas = 0

    for sheet_name in wb_formulas.sheetnames:
        ws_f = wb_formulas[sheet_name]
        ws_v = wb_values[sheet_name]

        row_limit = min(ws_f.max_row, max_scan_rows)
        col_limit = min(ws_f.max_column, max_scan_cols)

        formula_count = 0
        last_active_row = 0
        detected_fys = set()

        for r in range(1, row_limit + 1):
            row_has_val = False
            for c in range(1, col_limit + 1):
                val_f = ws_f.cell(r, c).value
                val_v = ws_v.cell(r, c).value

                if val_f not in (None, "") or val_v not in (None, ""):
                    row_has_val = True

                if isinstance(val_f, str):
                    if val_f.startswith("="):
                        formula_count += 1
                    if EXTERNAL_REF_RE.search(val_f):
                        external_refs.append(
                            {
                                "Sheet": sheet_name,
                                "Cell": ws_f.cell(r, c).coordinate,
                                "Formula": val_f,
                            }
                        )
                    for m in FY_TOKEN_RE.findall(val_f):
                        detected_fys.add(f"{m[0]}-{m[1]}")

                if isinstance(val_v, str):
                    for m in FY_TOKEN_RE.findall(val_v):
                        detected_fys.add(f"{m[0]}-{m[1]}")

            if row_has_val:
                last_active_row = r

        if detected_fys:
            fy_by_sheet[sheet_name] = sorted(detected_fys)

        total_formulas += formula_count
        summary_rows.append(
            {
                "Sheet": sheet_name,
                "Max Rows": ws_f.max_row,
                "Max Cols": ws_f.max_column,
                "Active Rows (Sampled)": last_active_row,
                "Formulas (Sampled)": formula_count,
            }
        )

    return {
        "sheet_names": wb_formulas.sheetnames,
        "summary_df": pd.DataFrame(summary_rows),
        "total_formulas": total_formulas,
        "external_refs_df": pd.DataFrame(external_refs),
        "defined_names": sorted(wb_formulas.defined_names.keys()),
        "fy_by_sheet": fy_by_sheet,
    }


def _find_last_non_empty_row(ws, max_cols: int = 30) -> int:
    for r in range(ws.max_row, 0, -1):
        for c in range(1, min(ws.max_column, max_cols) + 1):
            if ws.cell(r, c).value not in (None, ""):
                return r
    return 1


def rollover_workbook(
    file_bytes: bytes,
    source_fy: str,
    target_fy: str,
    trim_glass_blanks: bool = True,
) -> bytes:
    """Create a standalone rolled-over workbook for the target Indian FY."""
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=False)
    fy_start, fy_end = fy_to_date_range(target_fy)

    src = source_fy.strip()
    dst = target_fy.strip()

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                val = cell.value
                if isinstance(val, str) and not val.startswith("=") and src in val:
                    cell.value = val.replace(src, dst)

    if "COMPANY DETAILS" in wb.sheetnames:
        ws_cd = wb["COMPANY DETAILS"]
        if str(ws_cd["B2"].value or "").strip() == src:
            ws_cd["B2"].value = dst

    if "DATA MODEL" in wb.sheetnames:
        ws_dm = wb["DATA MODEL"]
        if str(ws_dm["B1"].value or "").strip() == src:
            ws_dm["B1"].value = dst

    if "DASHBOARD" in wb.sheetnames:
        ws_db = wb["DASHBOARD"]
        ws_db["B1"].value = datetime.combine(fy_start, datetime.min.time())
        ws_db["B2"].value = datetime.combine(fy_end, datetime.min.time())

    if trim_glass_blanks and "GLASS" in wb.sheetnames:
        ws_glass = wb["GLASS"]
        last_used = _find_last_non_empty_row(ws_glass, max_cols=30)
        if ws_glass.max_row > last_used + 5:
            ws_glass.delete_rows(last_used + 1, ws_glass.max_row - last_used)

    output = BytesIO()
    wb.save(output)
    return output.getvalue()
