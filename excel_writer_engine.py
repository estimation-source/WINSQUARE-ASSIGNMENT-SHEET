from datetime import datetime
from io import BytesIO
import json
import os
import sqlite3
import openpyxl

from sheet_schemas import DATA_START_ROW, FORMULA_COLS_BY_SHEET

DATA_DIR = "data"
DB_PATH = os.path.join(DATA_DIR, "winsquare_exact_store.db")


def init_db() -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS sheet_entries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sheet_name TEXT NOT NULL,
                fy TEXT NOT NULL,
                saved_at TEXT NOT NULL,
                data_json TEXT NOT NULL
            )
            """
        )
        conn.commit()


def save_sheet_entry(sheet_name: str, fy: str, row_dict: dict) -> int:
    init_db()
    now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with sqlite3.connect(DB_PATH) as conn:
        cur = conn.execute(
            "INSERT INTO sheet_entries (sheet_name, fy, saved_at, data_json) VALUES (?, ?, ?, ?)",
            (sheet_name, fy, now_ts, json.dumps(row_dict, default=str)),
        )
        conn.commit()
        return int(cur.lastrowid)


def load_sheet_entries(sheet_name: str | None = None) -> list[dict]:
    init_db()
    sql = "SELECT id, sheet_name, fy, saved_at, data_json FROM sheet_entries"
    params = []
    if sheet_name:
        sql += " WHERE sheet_name = ?"
        params.append(sheet_name)
    sql += " ORDER BY id DESC"

    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute(sql, params).fetchall()

    out = []
    for rid, sname, fy, ts, payload in rows:
        item = json.loads(payload)
        item["_id"] = rid
        item["_sheet"] = sname
        item["_fy"] = fy
        item["_saved_at"] = ts
        out.append(item)
    return out


def _next_data_row(ws, start_row: int, key_col: int = 2) -> int:
    row = max(start_row, ws.max_row + 1)
    for r in range(start_row, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, min(ws.max_column + 1, 15))]
        if all(v in (None, "") for v in vals):
            return r
    return row


def _copy_row_formulas(ws, src_row: int, dst_row: int, protected_cols: set[str]) -> None:
    if src_row < 2:
        return
    for c in range(1, ws.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(c)
        if col_letter not in protected_cols:
            continue
        formula = ws.cell(src_row, c).value
        if isinstance(formula, str) and formula.startswith("="):
            # Shift row numbers inside simple cell refs like X2 -> X{dst_row}
            shifted = formula.replace(f"{src_row}", f"{dst_row}")
            ws.cell(dst_row, c).value = shifted


def write_entries_to_workbook(template_bytes: bytes, entries: list[dict]) -> bytes:
    """Appends saved entries into their exact sheets while preserving formulas & template styling."""
    wb = openpyxl.load_workbook(BytesIO(template_bytes), data_only=False)

    # Group in chronological order so SRNO/OC sequence stays natural
    by_sheet: dict[str, list[dict]] = {}
    for item in reversed(entries):
        by_sheet.setdefault(item["_sheet"], []).append(item)

    for sheet_name, rows in by_sheet.items():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        start_row = DATA_START_ROW.get(sheet_name, 2)
        protected = FORMULA_COLS_BY_SHEET.get(sheet_name, set())

        # Build header -> col_idx map
        header_row = 2 if sheet_name in ("OC-UPVC", "OC-ALUMINIUM") else (5 if sheet_name == "GLASS RATE" else 1)
        header_map = {}
        for c in range(1, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is not None:
                norm = " ".join(str(h).upper().split())
                header_map[norm] = c

        for rec in rows:
            dst_row = _next_data_row(ws, start_row)
            template_row = dst_row - 1 if dst_row > start_row else start_row
            _copy_row_formulas(ws, template_row, dst_row, protected)

            for col_letter, val in rec.get("cells", {}).items():
                if col_letter in protected:
                    continue
                c_idx = openpyxl.utils.column_index_from_string(col_letter)
                ws.cell(dst_row, c_idx).value = val

            for h_norm, val in rec.get("by_header", {}).items():
                c_idx = header_map.get(h_norm)
                if c_idx:
                    col_letter = openpyxl.utils.get_column_letter(c_idx)
                    if col_letter not in protected:
                        ws.cell(dst_row, c_idx).value = val

    out = BytesIO()
    wb.save(out)
    return out.getvalue()
