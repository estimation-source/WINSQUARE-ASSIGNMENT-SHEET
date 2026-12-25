from datetime import date, datetime
import os
import pandas as pd
import streamlit as st

from excel_writer_engine import (
    load_sheet_entries,
    save_sheet_entry,
    write_entries_to_workbook,
)
from lan_excel_engine import is_excel_locked, sync_entry_to_lan_workbook
from sheet_schemas import SHEET_COLORS, SHEET_TABS

st.set_page_config(
    page_title="Winsquare LAN Sheet Filling",
    page_icon="🗂️",
    layout="wide",
)

DEFAULT_LAN_PATH = r"ASSIGNMENT SHEET (FY 26-27).xlsx"


def current_indian_fy(ref_date: date | None = None) -> str:
    d = ref_date or datetime.now().date()
    start_year = d.year if d.month >= 4 else d.year - 1
    return f"{start_year % 100:02d}-{(start_year + 1) % 100:02d}"


def get_fy_options(count: int = 5, ref_date: date | None = None) -> list[str]:
    d = ref_date or datetime.now().date()
    base = d.year if d.month >= 4 else d.year - 1
    return [f"{(base + i) % 100:02d}-{(base + i + 1) % 100:02d}" for i in range(count)]


if "active_sheet_tab" not in st.session_state:
    st.session_state.active_sheet_tab = SHEET_TABS[0]
if "last_sync_status" not in st.session_state:
    st.session_state.last_sync_status = None

auto_fy = current_indian_fy()
fy_options = get_fy_options(count=5)
default_fy_idx = fy_options.index("27-28") if "27-28" in fy_options else 0

st.title("🗂️ Winsquare LAN Assignment Sheet Auto-Filling Dashboard")
st.caption(
    f"Auto FY: **{auto_fy}** • SQLite auto-log + direct LAN `.xlsx` atomic write (no manual download needed)"
)

# ============================================================
# LAN PATH, FY & AUTO-SYNC CONTROLS
# ============================================================
top_1, top_2, top_3, top_4 = st.columns([2.4, 0.9, 1.0, 1.1])
with top_1:
    lan_file_path = st.text_input(
        "LAN / Local Assignment Sheet Path (.xlsx)",
        value=DEFAULT_LAN_PATH,
    )
with top_2:
    source_fy = st.text_input("Source FY", value="26-27")
with top_3:
    active_fy = st.selectbox("Target / Active FY", fy_options, index=default_fy_idx)
with top_4:
    st.write("")
    st.write("")
    auto_write_lan = st.checkbox("Auto-Write LAN on Save", value=True)

clean_lan_path = lan_file_path.strip().strip('"')
path_exists = bool(clean_lan_path) and os.path.exists(clean_lan_path)
locked_now = path_exists and is_excel_locked(clean_lan_path)

if locked_now:
    st.warning(
        "Excel lock detected (`~$`). Entries are saved to SQLite; click **Sync Pending to LAN Now** after closing Excel."
    )
elif not path_exists:
    st.info(
        "Enter a valid local/LAN `.xlsx` path above for zero-download auto-store (fallback upload below still works)."
    )

# ============================================================
# CLICKABLE COLORED SHEET TAB STRIP (KEY-SCOPED CSS)
# ============================================================
key_css_rules = []
for sheet_name in SHEET_TABS:
    bg = SHEET_COLORS.get(sheet_name, "#e2e8f0")
    fg = "#ffffff" if sheet_name in ("OC-UPVC", "OC-ALUMINIUM", "Q-KICH") else "#0f172a"
    is_active = st.session_state.active_sheet_tab == sheet_name
    border = "3px solid #0f172a" if is_active else "1px solid #94a3b8"
    shadow = "0 0 0 2px rgba(15, 23, 42, 0.22)" if is_active else "none"
    safe_key = f"sheet_btn_{sheet_name.replace(' ', '_')}"
    key_css_rules.append(
        f"""
        div.st-key-{safe_key} button,
        div[class*="st-key-{safe_key}"] button {{
            background-color: {bg} !important;
            color: {fg} !important;
            border: {border} !important;
            box-shadow: {shadow} !important;
            font-weight: 800 !important;
            font-size: 11.5px !important;
            padding: 0.35rem 0.35rem !important;
            white-space: nowrap !important;
        }}
        """
    )

st.markdown(f"<style>{''.join(key_css_rules)}</style>", unsafe_allow_html=True)

btn_cols = st.columns(len(SHEET_TABS), gap="small")
for col, sheet_name in zip(btn_cols, SHEET_TABS):
    safe_key = f"sheet_btn_{sheet_name.replace(' ', '_')}"
    with col:
        if st.button(sheet_name, key=safe_key, use_container_width=True):
            st.session_state.active_sheet_tab = sheet_name
            st.rerun()

selected_sheet = st.selectbox("Select Target Sheet to Fill", SHEET_TABS, key="active_sheet_tab")

all_entries = load_sheet_entries()
sheet_entries = [e for e in all_entries if e["_sheet"] == selected_sheet]


def persist_and_sync(sheet_name: str, cells: dict) -> None:
    save_sheet_entry(sheet_name, active_fy, {"cells": cells})
    refreshed = load_sheet_entries()
    if auto_write_lan and path_exists:
        ok, msg = sync_entry_to_lan_workbook(
            target_path=clean_lan_path,
            entries=refreshed,
            source_fy=(source_fy or "").strip() or None,
            target_fy=(active_fy or "").strip() or None,
            make_backup=True,
        )
        st.session_state.last_sync_status = ("success" if ok else "warning", msg)
    else:
        st.session_state.last_sync_status = (
            "info",
            "Saved to SQLite backend (LAN auto-write off or path missing).",
        )


if st.session_state.last_sync_status:
    level, msg = st.session_state.last_sync_status
    getattr(st, level)(msg)

k1, k2, k3 = st.columns([1, 1, 1.2])
k1.metric(f"{selected_sheet} Saved Rows", len(sheet_entries))
k2.metric("Total Saved Rows (All Sheets)", len(all_entries))
with k3:
    st.write("")
    if st.button("🔄 Sync Pending to LAN Now", use_container_width=True, disabled=not path_exists):
        ok, msg = sync_entry_to_lan_workbook(
            target_path=clean_lan_path,
            entries=all_entries,
            source_fy=(source_fy or "").strip() or None,
            target_fy=(active_fy or "").strip() or None,
            make_backup=True,
        )
        st.session_state.last_sync_status = ("success" if ok else "warning", msg)
        st.rerun()

# ============================================================
# ENTRY FORMS (EXACT COLUMN MAPPING)
# ============================================================
if selected_sheet in ("Q-KOEM", "Q-PROM", "Q-GEN"):
    default_profile = (
        "KOEM" if selected_sheet == "Q-KOEM" else ("PROM" if selected_sheet == "Q-PROM" else "PLEATED")
    )
    prefix = "Q-UK" if selected_sheet == "Q-KOEM" else ("Q-PR" if selected_sheet == "Q-PROM" else "Q-GEN")
    with st.form(f"form_{selected_sheet}", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SRNO (A)", min_value=1, value=len(sheet_entries) + 1)
        profile = c2.text_input("PROFILE (B)", value=default_profile)
        order_type = c3.selectbox("ORDER TYPE (D)", ["RETAIL", "PROJECT"])
        salesperson = c4.selectbox(
            "SALESPERSON (E)", ["DEEPAK", "DHIRAJ", "AKASH", "MAYUR", "SURYABHAN", "ROHIT"]
        )
        c5, c6, c7, c8 = st.columns(4)
        client_name = c5.text_input("CLIENT NAME (F)")
        mp = c6.number_input("MP (H)", min_value=0.0, max_value=2.0, value=0.75, step=0.05)
        labor = c7.number_input("LABOR (J)", min_value=0.0, value=50.0, step=5.0)
        qno_input = c8.number_input("QNO Reference (R)", min_value=1, value=101 + len(sheet_entries))
        c9, c10, c11, c12 = st.columns(4)
        q_file = c9.text_input("QUOTATION FILE (Q)", value=f"{prefix}-{qno_input} ")
        sqft = c10.number_input("SQFT (W)", min_value=0.0, step=1.0)
        basic_val = c11.number_input("BASIC VALUE (X)", min_value=0.0, step=1000.0)
        status = c12.selectbox("STATUS (N)", ["PENDING", "DONE", "REVISED"])
        if st.form_submit_button(f"Auto-Store to {selected_sheet}", type="primary"):
            if not client_name.strip():
                st.error("Client Name is required.")
            else:
                today_iso = datetime.combine(date.today(), datetime.min.time()).isoformat()
                persist_and_sync(
                    selected_sheet,
                    {
                        "A": int(srno),
                        "B": profile.strip().upper(),
                        "C": "REFERENCE",
                        "D": order_type,
                        "E": salesperson,
                        "F": client_name.strip().upper(),
                        "H": float(mp),
                        "J": float(labor),
                        "K": 0,
                        "L": today_iso,
                        "N": status,
                        "P": active_fy,
                        "Q": f"{q_file.strip()} {client_name.strip().upper()}".strip(),
                        "W": float(sqft),
                        "X": float(basic_val),
                        "Y": 0,
                        "AB": 18,
                    },
                )
                st.rerun()

elif selected_sheet == "Q-KICH":
    with st.form("form_q_kich", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SR NO (A)", min_value=1, value=len(sheet_entries) + 1)
        client_name = c2.text_input("CLIENT NAME (F)")
        salesperson = c3.selectbox("SALES PERSON (E)", ["DEEPAK", "DHIRAJ", "AKASH", "MAYUR"])
        rng_ft = c4.number_input("RNG FT (V)", min_value=0.0, step=1.0)
        basic_val = c5_val = st.number_input("BASIC VALUE (W)", min_value=0.0, step=1000.0)
        if st.form_submit_button("Auto-Store to Q-KICH", type="primary"):
            if not client_name.strip():
                st.error("Client Name is required.")
            else:
                persist_and_sync(
                    "Q-KICH",
                    {
                        "A": int(srno),
                        "B": "KICH",
                        "D": "RETAIL",
                        "E": salesperson,
                        "F": client_name.strip().upper(),
                        "O": active_fy,
                        "V": float(rng_ft),
                        "W": float(basic_val),
                    },
                )
                st.rerun()

elif selected_sheet in ("OC-UPVC", "OC-ALUMINIUM"):
    default_prof = "KOEM" if selected_sheet == "OC-UPVC" else "ALU"
    with st.form(f"form_{selected_sheet}", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SR NO (A)", min_value=1, value=len(sheet_entries) + 1)
        profile = c2.text_input("PROFILE (B)", value=default_prof)
        oc_type = c3.selectbox("TYPE (C)", ["RETAIL", "PROJECT"])
        mp = c4.selectbox("MP (D)", ["DEEPAK", "DHIRAJ", "AKASH", "MAYUR"])
        c5, c6, c7, c8 = st.columns(4)
        client_name = c5.text_input("CLIENT NAME (E)")
        oc_no = c6.number_input("OC NO# (G)", min_value=1, value=len(sheet_entries) + 1)
        lot_no = c7.text_input("LOT NO# (H)", value="N/A")
        oc_sqft = c8.number_input("OC SQFT (I)", min_value=0.0, step=1.0)
        c9, c10 = st.columns(2)
        ref_q = c9.text_input("REFERENCE QUOTATION (V)")
        cluster = c10.selectbox("CLUSTER DIVISION (X)", ["PMC", "PCMC", "OUTSTATION"])
        if st.form_submit_button(f"Auto-Store to {selected_sheet}", type="primary"):
            if not client_name.strip():
                st.error("Client Name is required.")
            else:
                persist_and_sync(
                    selected_sheet,
                    {
                        "A": int(srno),
                        "B": profile.strip().upper(),
                        "C": oc_type,
                        "D": mp,
                        "E": client_name.strip().upper(),
                        "F": active_fy,
                        "G": int(oc_no),
                        "H": lot_no.strip() or "N/A",
                        "I": float(oc_sqft),
                        "J": int(oc_no),
                        "V": ref_q.strip(),
                        "X": cluster,
                    },
                )
                st.rerun()

elif selected_sheet == "GLASS":
    with st.form("form_glass", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SR NO (A)", min_value=1, value=len(sheet_entries) + 1)
        profile = c2.text_input("PROFILE (C)", value="KOEM")
        oc_no = c3.number_input("OC NO# (H)", min_value=1, value=1)
        lot_no = c4.text_input("LOT NO# (I)", value="N/A")
        c5, c6, c7, c8 = st.columns(4)
        client_name = c5.text_input("CLIENT NAME (F)")
        glass_details = c6.text_input("GLASS DETAILS (K)", value="6 MM THGN - 1")
        order_qty = c7.number_input("ORDER QTY (O)", min_value=0, step=1)
        pi_qty = c8.number_input("PI QTY (U)", min_value=0, step=1)
        c9, c10 = st.columns(2)
        pi_file = c9.text_input("PI FILE (S)", value="PI - ")
        status = c10.selectbox("STATUS (Y)", ["PENDING", "DONE", "MISMATCH"])
        if st.form_submit_button("Auto-Store to GLASS", type="primary"):
            if not client_name.strip():
                st.error("Client Name is required.")
            else:
                persist_and_sync(
                    "GLASS",
                    {
                        "A": int(srno),
                        "C": profile.strip().upper(),
                        "D": "RETAIL",
                        "F": client_name.strip().upper(),
                        "G": active_fy,
                        "H": int(oc_no),
                        "I": lot_no.strip() or "N/A",
                        "K": glass_details.strip(),
                        "O": int(order_qty),
                        "S": pi_file.strip(),
                        "U": int(pi_qty),
                        "Y": status,
                    },
                )
                st.rerun()

elif selected_sheet in ("PLT MESH", "HARDWARE"):
    with st.form(f"form_{selected_sheet}", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SR NO (A)", min_value=1, value=len(sheet_entries) + 1)
        salesperson = c2.selectbox("SALES PERSON (E)", ["Mayur", "Dhiraj", "Deepak", "Akash"])
        client_name = c3.text_input("CLIENT NAME (F)")
        qty = c4.number_input("QTY (K)", min_value=0, step=1)
        ref_no = st.text_input(
            "PO NO (O)" if selected_sheet == "PLT MESH" else "PI NO (P)",
            value="NOT ORDERED",
        )
        if st.form_submit_button(f"Auto-Store to {selected_sheet}", type="primary"):
            if not client_name.strip():
                st.error("Client Name is required.")
            else:
                cells = {
                    "A": int(srno),
                    "E": salesperson,
                    "F": client_name.strip().upper(),
                    "G": active_fy,
                    "K": int(qty),
                }
                cells["O" if selected_sheet == "PLT MESH" else "P"] = ref_no.strip()
                persist_and_sync(selected_sheet, cells)
                st.rerun()

else:
    with st.form("form_glass_rate", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        spec = c1.text_input("GLASS_SPECIFICATION (A)")
        rate = c2.text_input("GLASS RATE (B)", value="N/A")
        retail_sqft = c3.number_input("SQFT RATE RETAIL (C)", min_value=0.0, step=1.0)
        proj_sqft = c4.number_input("PROJECT SQFT RATE (D)", min_value=0.0, step=1.0)
        if st.form_submit_button("Auto-Store to GLASS RATE", type="primary"):
            if not spec.strip():
                st.error("GLASS_SPECIFICATION is required.")
            else:
                persist_and_sync(
                    "GLASS RATE",
                    {
                        "A": spec.strip().upper(),
                        "B": rate.strip(),
                        "C": float(retail_sqft),
                        "D": float(proj_sqft),
                    },
                )
                st.rerun()

# ============================================================
# PREVIEW & FALLBACK UPLOAD EXPORT
# ============================================================
st.subheader(f"Saved Rows ({selected_sheet})")
if sheet_entries:
    preview_rows = [
        {"id": e["_id"], "fy": e["_fy"], "saved_at": e["_saved_at"], **e.get("cells", {})}
        for e in sheet_entries
    ]
    st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

with st.expander("Fallback Manual Upload / Download (If LAN Path Not Reachable)"):
    fallback_tpl = st.file_uploader("Upload Base .xlsx", type=["xlsx"], key="fallback_tpl")
    if fallback_tpl and all_entries:
        try:
            out_bytes = write_entries_to_workbook(
                template_bytes=fallback_tpl.getvalue(),
                entries=all_entries,
                source_fy=(source_fy or "").strip() or None,
                target_fy=(active_fy or "").strip() or None,
            )
            st.download_button(
                label=f"⬇️ Download ASSIGNMENT SHEET (FY {active_fy}).xlsx",
                data=out_bytes,
                file_name=f"ASSIGNMENT SHEET (FY {active_fy})_AUTO_FILLED.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        except Exception as exc:
            st.error(f"Export failed: {exc}")
