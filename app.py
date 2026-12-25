from io import BytesIO
import os
import re
import pandas as pd
import streamlit as st

from fy_engine import (
    build_assignment_filename,
    fy_to_date_range,
    get_future_fy_options,
    get_indian_fy,
)
from rollover_engine import inspect_workbook, rollover_workbook

st.set_page_config(
    page_title="Winsquare Assignment Sheet Engine",
    page_icon="📋",
    layout="wide",
)

DEFAULT_WORKBOOK_PATH = "ASSIGNMENT SHEET (FY 26-27).xlsx"

AUTO_WELCOME = (
    "👋 **Assignment Sheet Assistant**\n"
    "Ask about **FY rollover**, **external links (`[3]GLASS!`)**, **GLASS blank trimming**, "
    "**DATA MODEL**, or **sheet filters**."
)

if "assignment_chat" not in st.session_state:
    st.session_state.assignment_chat = [{"role": "assistant", "content": AUTO_WELCOME}]


def generate_assistant_reply(query: str, auto_fy: str, target_fy: str, ext_count: int) -> str:
    q = re.sub(r"\s+", " ", re.sub(r"[^a-z0-9\s]", " ", (query or "").lower())).strip()
    if not q:
        return "Please type a question about FY rollover, external links, or sheet inspection."
    if any(k in q for k in ["hi", "hello", "hey", "namaskar"]):
        return f"Hello! Current auto-predicted Indian FY is **{auto_fy}**, and rollover target is **{target_fy}**."
    if any(k in q for k in ["link", "external", "glass", "na", "3 glass"]):
        return (
            f"Detected **{ext_count}** sampled external workbook references (like `[3]GLASS!`). "
            "Consolidate glass rows inside the local `GLASS` sheet before relying on Excel formula recalculation."
        )
    if any(k in q for k in ["rollover", "fy", "27 28", "28 29", "date", "predict"]):
        start_d, end_d = fy_to_date_range(target_fy)
        return (
            f"Indian FY uses **April–March**. Target **{target_fy}** maps `DASHBOARD` dates to "
            f"**{start_d:%d %b %Y}** – **{end_d:%d %b %Y}** and updates `COMPANY DETAILS` & `DATA MODEL`."
        )
    if any(k in q for k in ["trim", "blank", "row", "64", "size"]):
        return "Enabling **Trim GLASS blanks** removes trailing empty rows at the bottom of the `GLASS` sheet during export."
    return (
        "Try asking about: **FY rollover dates**, **external links (`[3]GLASS!`)**, "
        "**trimming GLASS blanks**, or **sheet filtering**."
    )


auto_fy, auto_start, auto_end = get_indian_fy()
fy_options = get_future_fy_options(count=5)
default_target_idx = fy_options.index("27-28") if "27-28" in fy_options else 0

st.title("📋 Winsquare Assignment Sheet & FY Rollover Engine")
st.caption(
    f"Future-Friendly Indian FY (Apr–Mar): Auto-detected **{auto_fy}** "
    f"({auto_start:%d %b %Y} to {auto_end:%d %b %Y})"
)

c1, c2, c3, c4 = st.columns([2.4, 1, 1, 1.2])
with c1:
    uploaded = st.file_uploader("Upload Assignment Workbook (.xlsx)", type=["xlsx"])
with c2:
    source_fy = st.text_input("Source FY", value="26-27")
with c3:
    target_fy = st.selectbox("Target FY", options=fy_options, index=default_target_idx)
with c4:
    st.write("")
    st.write("")
    trim_glass = st.checkbox("Trim GLASS blanks", value=True)

file_bytes = None
file_name = None
if uploaded is not None:
    file_bytes = uploaded.getvalue()
    file_name = uploaded.name
elif os.path.exists(DEFAULT_WORKBOOK_PATH):
    with open(DEFAULT_WORKBOOK_PATH, "rb") as f:
        file_bytes = f.read()
    file_name = DEFAULT_WORKBOOK_PATH

if not file_bytes:
    st.info("Upload `ASSIGNMENT SHEET (FY 26-27).xlsx` (or commit it to the repo as a fallback) to begin.")
    st.stop()

@st.cache_data(show_spinner=False)
def _cached_inspect(raw: bytes) -> dict:
    return inspect_workbook(raw)

meta = _cached_inspect(file_bytes)
ext_count = len(meta["external_refs_df"])

m1, m2, m3, m4 = st.columns(4)
m1.metric("Source File", file_name)
m2.metric("Sheets", len(meta["sheet_names"]))
m3.metric("Formulas (Sampled)", meta["total_formulas"])
m4.metric("External Link Refs", ext_count)

tab_overview, tab_viewer, tab_rollover = st.tabs(
    ["📊 Sheet Overview", "🔍 Sheet Data Viewer", "⚙️ FY Rollover & Export"]
)

with tab_overview:
    st.dataframe(meta["summary_df"], use_container_width=True, hide_index=True)
    if meta["defined_names"]:
        st.markdown("**Named Ranges:** " + ", ".join(f"`{n}`" for n in meta["defined_names"]))
    if meta["fy_by_sheet"]:
        with st.expander("Detected FY Tokens by Sheet"):
            st.json(meta["fy_by_sheet"])

with tab_viewer:
    selected_sheet = st.selectbox("Select Sheet", meta["sheet_names"])
    f_col1, f_col2, f_col3 = st.columns([1, 2, 1])
    with f_col1:
        fy_filter = st.selectbox("Quick FY Filter", ["All", source_fy.strip(), target_fy])
    with f_col2:
        search_text = st.text_input("Search (client, OC, PI, status...)")
    with f_col3:
        preview_rows = st.slider("Rows", min_value=10, max_value=200, value=50, step=10)

    df_sheet = pd.read_excel(BytesIO(file_bytes), sheet_name=selected_sheet, nrows=2000)
    if fy_filter != "All":
        mask_fy = df_sheet.apply(
            lambda col: col.astype(str).str.contains(re.escape(fy_filter), case=False, na=False)
        ).any(axis=1)
        df_sheet = df_sheet[mask_fy]
    if search_text.strip():
        mask_q = df_sheet.apply(
            lambda col: col.astype(str).str.contains(search_text.strip(), case=False, na=False)
        ).any(axis=1)
        df_sheet = df_sheet[mask_q]

    st.dataframe(df_sheet.head(preview_rows), use_container_width=True)

with tab_rollover:
    target_start, target_end = fy_to_date_range(target_fy)
    st.write(
        f"Rollover will target **FY {target_fy}** (`DASHBOARD` range: "
        f"**{target_start:%d %b %Y}** to **{target_end:%d %b %Y}**)."
    )

    if ext_count > 0:
        st.warning("External workbook references found. Review these before standalone FY rollover.")
        st.dataframe(meta["external_refs_df"].head(100), use_container_width=True, hide_index=True)
    else:
        st.success("No external workbook references detected.")

    rolled_bytes = rollover_workbook(
        file_bytes=file_bytes,
        source_fy=source_fy.strip(),
        target_fy=target_fy,
        trim_glass_blanks=trim_glass,
    )
    out_filename = build_assignment_filename(target_fy)
    st.download_button(
        label=f"⬇️ Download {out_filename}",
        data=rolled_bytes,
        file_name=out_filename,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

with st.popover("🤖 AI Help"):
    st.markdown("### Assignment Assistant")
    for msg in st.session_state.assignment_chat:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    prompt = st.chat_input("Ask about rollover, links, or GLASS trim...")
    if prompt:
        st.session_state.assignment_chat.append({"role": "user", "content": prompt})
        reply = generate_assistant_reply(prompt, auto_fy, target_fy, ext_count)
        st.session_state.assignment_chat.append({"role": "assistant", "content": reply})
        st.rerun()
