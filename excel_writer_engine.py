from datetime import datetime
from io import BytesIO
import json
import os
import re
import sqlite3
import openpyxl

from sheet_schemas import DATA_START_ROW, FORMULA_COLS_BY_SHEET

DATA_DIR = "data"
DB_PATH = os.path.join(DATA_DIR, "winsquare_exact_store.db")
CELL_REF_RE = re.compile(r"(?<![A-Z0-9_\$])(\$?[A-Z]{1,3}\$?)(\d+)(?![A-Z0-9_\$])")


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
    params: list[object] = []
    if sheet_name:
        sql += " WHERE sheet_name = ?"
        params.append(sheet_name)
    sql += " ORDER BY id DESC"

    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute(sql, params).fetchall()

    out: list[dict] = []
    for rid, sname, fy, ts, payload in rows:
        item = json.loads(payload)
        item["_id"] = rid
        item["_sheet"] = sname
        item["_fy"] = fy
        item["_saved_at"] = ts
        out.append(item)
    return out


def _find_append_row(ws, start_row: int) -> int:
    """Finds the row right after the last non-empty data row (avoids mid-sheet gaps)."""
    scan_max = min(ws.max_row, 5000) if ws.title == "GLASS" else ws.max_row
    last_used = start_row - 1
    for r in range(start_row, scan_max + 1):
        if any(
            ws.cell(r, c).value not in (None, "")
            for c in range(1, min(ws.max_column + 1, 26))
        ):
            last_used = r
    return max(start_row, last_used + 1)


def _shift_formula_row(formula: str, src_row: int, dst_row: int) -> str:
    delta = dst_row - src_row
    if delta == 0:
        return formula

    def _repl(match: re.Match) -> str:
        prefix, row_str = match.group(1), match.group(2)
        if "$" in prefix:
            return match.group(0)
        row_num = int(row_str)
        if abs(row_num - src_row) <= 2:
            return f"{prefix}{row_num + delta}"
        return match.group(0)

    return CELL_REF_RE.sub(_repl, formula)


def _copy_row_formulas(ws, src_row: int, dst_row: int, protected_cols: set[str]) -> None:
    if src_row < 2:
        return
    for c in range(1, ws.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(c)
        if col_letter not in protected_cols:
            continue
        val = ws.cell(src_row, c).value
        if isinstance(val, str) and val.startswith("="):
            ws.cell(dst_row, c).value = _shift_formula_row(val, src_row, dst_row)


def write_entries_to_workbook(
    template_bytes: bytes,
    entries: list[dict],
    source_fy: str | None = None,
    target_fy: str | None = None,
) -> bytes:
    """Appends saved entries into their exact sheets while preserving formulas & template styling."""
    wb = openpyxl.load_workbook(BytesIO(template_bytes), data_only=False)

    if source_fy and target_fy and source_fy != target_fy:
        for sname in wb.sheetnames:
            ws = wb[sname]
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(r, c)
                    v = cell.value
                    if isinstance(v, str) and not v.startswith("=") and source_fy in v:
                        cell.value = v.replace(source_fy, target_fy)

    by_sheet: dict[str, list[dict]] = {}
    for item in reversed(entries):
        by_sheet.setdefault(item.get("_sheet", ""), []).append(item)

    for sheet_name, rows in by_sheet.items():
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        start_row = DATA_START_ROW.get(sheet_name, 2)
        protected = FORMULA_COLS_BY_SHEET.get(sheet_name, set())

        header_row = (
            2
            if sheet_name in ("OC-UPVC", "OC-ALUMINIUM")
            else (5 if sheet_name == "GLASS RATE" else 1)
        )
        header_map: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            h = ws.cell(header_row, c).value
            if h is not None:
                norm = " ".join(str(h).upper().split())
                header_map[norm] = c

        for rec in rows:
            dst_row = _find_append_row(ws, start_row)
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
