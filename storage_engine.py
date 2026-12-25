from datetime import date, datetime
import pandas as pd
import streamlit as st

from storage_engine import (
    export_filled_workbook,
    init_backend,
    load_entries,
    next_oc_no,
    next_quotation_no,
    save_entry,
)

st.set_page_config(page_title="Winsquare Filling Dashboard", page_icon="📝", layout="wide")
init_backend()


def get_indian_fy(ref_date: date | None = None) -> str:
    d = ref_date or datetime.now().date()
    start_year = d.year if d.month >= 4 else d.year - 1
    return f"{start_year % 100:02d}-{(start_year + 1) % 100:02d}"


def get_fy_options(count: int = 4) -> list[str]:
    d = datetime.now().date()
    base = d.year if d.month >= 4 else d.year - 1
    return [f"{(base + i) % 100:02d}-{(base + i + 1) % 100:02d}" for i in range(count)]


auto_fy = get_indian_fy()
fy_options = get_fy_options(4)

st.title("📝 Winsquare Assignment Filling Dashboard")
st.caption(f"Auto-predicted Indian FY: **{auto_fy}** • Auto-saves to SQLite + JSON backend")

top_l, top_r = st.columns([1.2, 2.8])
with top_l:
    active_fy = st.selectbox("Active FY", fy_options, index=0)
with top_r:
    template_file = st.file_uploader("Optional Base Template (.xlsx) for Export", type=["xlsx"])

store = load_entries()

k1, k2, k3 = st.columns(3)
k1.metric("Quotations Saved", len(store["quotations"]))
k2.metric("OC Entries Saved", len(store["ocs"]))
k3.metric("Glass / PI Saved", len(store["glass_pi"]))

tab_q, tab_oc, tab_g, tab_records = st.tabs(
    ["📄 Quotation Entry", "🏭 OC Entry", "🪟 Glass & PI Entry", "📚 Backend Records & Export"]
)

with tab_q:
    q_sheet = st.selectbox("Quotation Sheet", ["Q-KOEM", "Q-GEN", "Q-ALU", "Q-WIND", "Q-JINWIN"])
    suggested_qno = next_quotation_no(store, q_sheet, active_fy, base_start=101)
    with st.form("quotation_form", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        qno = c1.number_input("QNO", min_value=1, value=suggested_qno, step=1)
        client_name = c2.text_input("Client Name")
        salesperson = c3.selectbox("Salesperson", ["DEEPAK", "DHIRAJ", "AKASH", "MAYUR", "SURYABHAN", "ROHIT"])
        order_type = c4.selectbox("Order Type", ["RETAIL", "PROJECT"])

        c5, c6, c7 = st.columns(3)
        sqft = c5.number_input("SQFT", min_value=0.0, step=1.0)
        basic_value = c6.number_input("Basic Value", min_value=0.0, step=1000.0)
        status = c7.selectbox("Status", ["PENDING", "DONE", "REVISED"])

        if st.form_submit_button("Auto-Save Quotation", type="primary"):
            if not client_name.strip():
                st.error("Client Name required.")
            else:
                row_id = save_entry(
                    "QUOTATION",
                    active_fy,
                    {
                        "sheet": q_sheet,
                        "qno": int(qno),
                        "client_name": client_name.strip().upper(),
                        "salesperson": salesperson,
                        "order_type": order_type,
                        "sqft": float(sqft),
                        "basic_value": float(basic_value),
                        "status": status,
                    },
                )
                st.success(f"Saved Quotation #{row_id} ({q_sheet} / {active_fy}) to backend.")
                st.rerun()

with tab_oc:
    oc_profile = st.selectbox("Profile", ["KOEM", "ALU", "GEN", "WIND"])
    suggested_oc = next_oc_no(store, oc_profile, active_fy, base_start=1)
    with st.form("oc_form", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        oc_no = c1.number_input("OC NO#", min_value=1, value=suggested_oc, step=1)
        lot_no = c2.text_input("LOT NO#", value="N/A")
        client_name = c3.text_input("Client Name")
        oc_sqft = c4.number_input("OC SQFT", min_value=0.0, step=1.0)

        c5, c6 = st.columns(2)
        ref_q = c5.text_input("Reference Quotation")
        remarks = c6.text_input("Remarks", value="N/A")

        if st.form_submit_button("Auto-Save OC", type="primary"):
            if not client_name.strip():
                st.error("Client Name required.")
            else:
                row_id = save_entry(
                    "OC",
                    active_fy,
                    {
                        "profile": oc_profile,
                        "oc_no": int(oc_no),
                        "lot_no": lot_no.strip() or "N/A",
                        "client_name": client_name.strip().upper(),
                        "oc_sqft": float(oc_sqft),
                        "reference_quotation": ref_q.strip(),
                        "remarks": remarks.strip(),
                    },
                )
                st.success(f"Saved OC #{row_id} ({oc_profile} / {active_fy}) to backend.")
                st.rerun()

with tab_g:
    with st.form("glass_form", clear_on_submit=True):
        c1, c2, c3, c4 = st.columns(4)
        oc_ref = c1.text_input("OC Key (e.g. KOEM-27-28/1/N/A)")
        client_name = c2.text_input("Client Name")
        glass_details = c3.text_input("Glass Details (e.g. 6 MM THGN - 4)")
        order_qty = c4.number_input("Order Qty", min_value=0, step=1)

        c5, c6, c7 = st.columns(3)
        pi_no = c5.text_input("PI No", value="NOT ORDERED")
        pi_qty = c6.number_input("PI Qty", min_value=0, step=1)
        status = c7.selectbox("Status", ["PENDING", "VERIFIED", "MISMATCH"])

        if st.form_submit_button("Auto-Save Glass / PI", type="primary"):
            if not oc_ref.strip():
                st.error("OC Key required.")
            else:
                row_id = save_entry(
                    "GLASS_PI",
                    active_fy,
                    {
                        "oc_ref": oc_ref.strip().upper(),
                        "client_name": client_name.strip().upper(),
                        "glass_details": glass_details.strip(),
                        "order_qty": int(order_qty),
                        "pi_no": pi_no.strip(),
                        "pi_qty": int(pi_qty),
                        "status": status,
                    },
                )
                st.success(f"Saved Glass/PI #{row_id} ({active_fy}) to backend.")
                st.rerun()

with tab_records:
    st.subheader("Quotations")
    st.dataframe(pd.DataFrame(store["quotations"]), use_container_width=True, hide_index=True)

    st.subheader("OC Entries")
    st.dataframe(pd.DataFrame(store["ocs"]), use_container_width=True, hide_index=True)

    st.subheader("Glass & PI Entries")
    st.dataframe(pd.DataFrame(store["glass_pi"]), use_container_width=True, hide_index=True)

    tpl_bytes = template_file.getvalue() if template_file else None
    exported_xlsx = export_filled_workbook(store, template_bytes=tpl_bytes)
    st.download_button(
        label=f"⬇️ Export Filled Workbook (FY {active_fy})",
        data=exported_xlsx,
        file_name=f"ASSIGNMENT SHEET (FY {active_fy})_FILLED.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
