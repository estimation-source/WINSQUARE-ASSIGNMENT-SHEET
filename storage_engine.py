from datetime import datetime
from io import BytesIO
import json
import os
import sqlite3
import openpyxl
import pandas as pd

DATA_DIR = "data"
JSON_STORE_PATH = os.path.join(DATA_DIR, "assignment_store.json")
DB_STORE_PATH = os.path.join(DATA_DIR, "assignment_store.db")


def init_backend() -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    with sqlite3.connect(DB_STORE_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS entries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                entry_type TEXT NOT NULL,
                fy TEXT NOT NULL,
                created_at TEXT NOT NULL,
                payload_json TEXT NOT NULL
            )
            """
        )
        conn.commit()
    if not os.path.exists(JSON_STORE_PATH):
        with open(JSON_STORE_PATH, "w", encoding="utf-8") as f:
            json.dump({"quotations": [], "ocs": [], "glass_pi": []}, f, indent=2)


def _sync_json_from_db(conn: sqlite3.Connection) -> dict:
    rows = conn.execute(
        "SELECT id, entry_type, fy, created_at, payload_json FROM entries ORDER BY id DESC"
    ).fetchall()
    store = {"quotations": [], "ocs": [], "glass_pi": []}
    bucket_map = {
        "QUOTATION": "quotations",
        "OC": "ocs",
        "GLASS_PI": "glass_pi",
    }
    for row_id, entry_type, fy, created_at, payload_json in rows:
        item = json.loads(payload_json)
        item["_id"] = row_id
        item["_fy"] = fy
        item["_saved_at"] = created_at
        key = bucket_map.get(entry_type, "quotations")
        store[key].append(item)

    with open(JSON_STORE_PATH, "w", encoding="utf-8") as f:
        json.dump(store, f, indent=2)
    return store


def save_entry(entry_type: str, fy: str, payload: dict) -> int:
    init_backend()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with sqlite3.connect(DB_STORE_PATH) as conn:
        cur = conn.execute(
            "INSERT INTO entries (entry_type, fy, created_at, payload_json) VALUES (?, ?, ?, ?)",
            (entry_type, fy, now_str, json.dumps(payload)),
        )
        conn.commit()
        _sync_json_from_db(conn)
        return int(cur.lastrowid)


def load_entries() -> dict:
    init_backend()
    with sqlite3.connect(DB_STORE_PATH) as conn:
        return _sync_json_from_db(conn)


def next_quotation_no(store: dict, sheet_code: str, fy: str, base_start: int = 101) -> int:
    nums = [base_start - 1]
    for item in store.get("quotations", []):
        if item.get("sheet") == sheet_code and item.get("_fy") == fy:
            try:
                nums.append(int(item.get("qno", 0)))
            except (TypeError, ValueError):
                pass
    return max(nums) + 1


def next_oc_no(store: dict, profile: str, fy: str, base_start: int = 1) -> int:
    nums = [base_start - 1]
    for item in store.get("ocs", []):
        if item.get("profile") == profile and item.get("_fy") == fy:
            try:
                nums.append(int(item.get("oc_no", 0)))
            except (TypeError, ValueError):
                pass
    return max(nums) + 1


def export_filled_workbook(store: dict, template_bytes: bytes | None = None) -> bytes:
    if template_bytes:
        wb = openpyxl.load_workbook(BytesIO(template_bytes), data_only=False)
    else:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

    def _append_rows(sheet_name: str, headers: list[str], records: list[dict]) -> None:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(title=sheet_name)
            ws.append(headers)

        for rec in reversed(records):
            ws.append([rec.get(h, "") for h in headers])

    q_headers = ["_fy", "sheet", "qno", "client_name", "salesperson", "order_type", "sqft", "basic_value", "status", "_saved_at"]
    oc_headers = ["_fy", "profile", "oc_no", "lot_no", "client_name", "oc_sqft", "reference_quotation", "remarks", "_saved_at"]
    g_headers = ["_fy", "oc_ref", "client_name", "glass_details", "order_qty", "pi_no", "pi_qty", "status", "_saved_at"]

    _append_rows("Q-KOEM", q_headers, [r for r in store["quotations"] if r.get("sheet") == "Q-KOEM"])
    _append_rows("Q-GEN", q_headers, [r for r in store["quotations"] if r.get("sheet") == "Q-GEN"])
    _append_rows("OC-UPVC", oc_headers, [r for r in store["ocs"] if r.get("profile") != "ALU"])
    _append_rows("GLASS", g_headers, store["glass_pi"])

    out = BytesIO()
    wb.save(out)
    return out.getvalue()
