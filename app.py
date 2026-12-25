from datetime import date, datetime
import pandas as pd
import streamlit as st

from excel_writer_engine import (
    load_sheet_entries,
    save_sheet_entry,
    write_entries_to_workbook,
)
from sheet_schemas import SHEET_COLORS, SHEET_TABS

st.set_page_config(page_title="Winsquare Exact Sheet Filling", page_icon="🗂️", layout="wide")


def current_indian_fy() -> str:
    d = datetime.now().date()
    start_year = d.year if d.month >= 4 else d.year - 1
    return f"{start_year % 100:02d}-{(start_year + 1) % 100:02d}"


if "active_sheet_tab" not in st.session_state:
    st.session_state.active_sheet_tab = "Q-KOEM"

auto_fy = current_indian_fy()
st.title("🗂️ Winsquare Exact Assignment Sheet Filling Dashboard")
st.caption(f"Auto FY: **{auto_fy}** • Exact column mapping + formula preservation + auto-store to SQLite & `.xlsx`")

top_l, top_r = st.columns([1.2, 2.8])
with top_l:
    active_fy = st.selectbox("FY", [auto_fy, "26-27", "27-28", "28-29"], index=0)
with top_r:
    template_file = st.file_uploader("Upload Base ASSIGNMENT SHEET (.xlsx) for Auto-Store Export", type=["xlsx"])

# Colored Sheet Strip (matching your image_f44e2a.png)
strip_html = "<div style='display:flex;flex-wrap:wrap;gap:6px;margin:8px 0 14px 0;'>"
for s in SHEET_TABS:
    bg = SHEET_COLORS.get(s, "#e2e8f0")
    fg = "#ffffff" if s in ("OC-UPVC", "OC-ALUMINIUM", "Q-KICH") else "#0f172a"
    border = "3px solid #0f172a" if st.session_state.active_sheet_tab == s else "1px solid #cbd5e1"
    strip_html += (
        f"<span style='background:{bg};color:{fg};padding:6px 12px;font-weight:800;"
        f"font-size:12.5px;border:{border};border-radius:4px;'>{s}</span>"
    )
strip_html += "</div>"
st.markdown(strip_html, unsafe_allow_html=True)

selected_sheet = st.selectbox("Select Target Sheet to Fill", SHEET_TABS, index=SHEET_TABS.index(st.session_state.active_sheet_tab))
st.session_state.active_sheet_tab = selected_sheet

all_entries = load_sheet_entries()
sheet_entries = [e for e in all_entries if e["_sheet"] == selected_sheet]

k1, k2 = st.columns(2)
k1.metric(f"{selected_sheet} Saved Rows", len(sheet_entries))
k2.metric("Total Saved Rows (All Sheets)", len(all_entries))

# Exact forms per sheet group
if selected_sheet in ("Q-KOEM", "Q-PROM", "Q-GEN"):
    default_profile = "KOEM" if selected_sheet == "Q-KOEM" else ("PROM" if selected_sheet == "Q-PROM" else "PLEATED")
    prefix = "Q-UK" if selected_sheet == "Q-KOEM" else ("Q-PR" if selected_sheet == "Q-PROM" else "Q-GEN")
    with st.form(f"form_{selected_sheet}", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SRNO (A)", min_value=1, value=len(sheet_entries) + 1)
        profile = c2.text_input("PROFILE (B)", value=default_profile)
        order_type = c3.selectbox("ORDER TYPE (D)", ["RETAIL", "PROJECT"])
        salesperson = c4.selectbox("SALESPERSON (E)", ["DEEPAK", "DHIRAJ", "AKASH", "MAYUR", "SURYABHAN", "ROHIT"])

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

        if st.form_submit_button(f"Auto-Save to {selected_sheet}", type="primary"):
            if not client_name.strip():
                st.error("Client Name is required.")
            else:
                today_dt = datetime.combine(date.today(), datetime.min.time())
                save_sheet_entry(
                    selected_sheet,
                    active_fy,
                    {
                        "cells": {
                            "A": int(srno),
                            "B": profile.strip().upper(),
                            "C": "REFERENCE",
                            "D": order_type,
                            "E": salesperson,
                            "F": client_name.strip().upper(),
                            "H": float(mp),
                            "J": float(labor),
                            "K": 0,
                            "L": today_dt.isoformat(),
                            "N": status,
                            "P": active_fy,
                            "Q": f"{q_file.strip()} {client_name.strip().upper()}".strip(),
                            "W": float(sqft),
                            "X": float(basic_val),
                            "Y": 0,
                            "AB": 18,
                        }
                    },
                )
                st.success(f"Saved to {selected_sheet} ({active_fy}).")
                st.rerun()

elif selected_sheet == "Q-KICH":
    with st.form("form_q_kich", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        srno = c1.number_input("SR NO (A)", min_value=1, value=len(sheet_entries) + 1)
        client_name = c2.text_input("CLIENT NAME (F)")
        salesperson = c3.selectbox("SALES PERSON (E)", ["DEEPAK", "DHIRAJ", "AKASH", "MAYUR"])
        rng_ft = c4.number_input("RNG FT (V)", min_value=0.0, step=1.0)
        basic_val = st.number_input("BASIC VALUE (W)", min_value=0.0, step=1000.0)
        if st.form_submit_button("Auto-Save to Q-KICH", type="primary"):
            save_sheet_entry(
                "Q-KICH",
                active_fy,
                {
                    "cells": {
                        "A": int(srno),
                        "B": "KICH",
                        "D": "RETAIL",
                        "E": salesperson,
                        "F": client_name.strip().upper(),
                        "O": active_fy,
                        "V": float(rng_ft),
                        "W": float(basic_val),
                    }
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

        if st.form_submit_button(f"Auto-Save to {selected_sheet}", type="primary"):
            save_sheet_entry(
                selected_sheet,
                active_fy,
                {
                    "cells": {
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
                    }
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

        if st.form_submit_button("Auto-Save to GLASS", type="primary"):
            save_sheet_entry(
                "GLASS",
                active_fy,
                {
                    "cells": {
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
                    }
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
        ref_no = st.text_input("PO NO (O)" if selected_sheet == "PLT MESH" else "PI NO (P)", value="NOT ORDERED")
        if st.form_submit_button(f"Auto-Save to {selected_sheet}", type="primary"):
            cells = {"A": int(srno), "E": salesperson, "F": client_name.strip().upper(), "G": active_fy, "K": int(qty)}
            cells["O" if selected_sheet == "PLT MESH" else "P"] = ref_no.strip()
            save_sheet_entry(selected_sheet, active_fy, {"cells": cells})
            st.rerun()

else:  # GLASS RATE
    with st.form("form_glass_rate", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        spec = c1.text_input("GLASS_SPECIFICATION (A)")
        rate = c2.text_input("GLASS RATE (B)", value="N/A")
        retail_sqft = c3.number_input("SQFT RATE RETAIL (C)", min_value=0.0, step=1.0)
        proj_sqft = c4.number_input("PROJECT SQFT RATE (D)", min_value=0.0, step=1.0)
        if st.form_submit_button("Auto-Save to GLASS RATE", type="primary"):
            save_sheet_entry(
                "GLASS RATE",
                active_fy,
                {"cells": {"A": spec.strip().upper(), "B": rate.strip(), "C": float(retail_sqft), "D": float(proj_sqft)}},
            )
            st.rerun()

# Saved rows preview + exact Excel export
st.subheader(f"Saved Rows ({selected_sheet})")
if sheet_entries:
    preview_rows = [{"id": e["_id"], "fy": e["_fy"], "saved_at": e["_saved_at"], **e.get("cells", {})} for e in sheet_entries]
    st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

if template_file and all_entries:
    updated_xlsx = write_entries_to_workbook(template_file.getvalue(), all_entries)
    st.download_button(
        label=f"⬇️ Download Updated ASSIGNMENT SHEET (FY {active_fy}).xlsx",
        data=updated_xlsx,
        file_name=f"ASSIGNMENT SHEET (FY {active_fy})_AUTO_FILLED.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
elif not template_file:
    st.info("Base `ASSIGNMENT SHEET (FY 26-27).xlsx` upload kelyavar tyach sheets madhe exact rows append houn `.xlsx` download hoil.")
