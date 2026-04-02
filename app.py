"""
SC Platform — Short Circuit Study Processing & Reporting Tool
Entry point: streamlit run app.py
"""

import streamlit as st

st.set_page_config(
    page_title="SC Platform — Short Circuit Study Tool",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# Global CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
[data-testid="stSidebar"]          { background:#0f1923; }
[data-testid="stSidebar"] *        { color:#e0eaf5 !important; }
[data-testid="stSidebar"] hr       { border-color:#2a3a50; }
[data-testid="stSidebar"] .stRadio label { font-size:.94rem; }
/* metric tile */
.metric-tile  { background:#1b2838; border:1px solid #263446;
                border-radius:8px; padding:12px 18px; text-align:center; margin-bottom:8px; }
.metric-value { font-size:1.8rem; font-weight:700; color:#60a5fa; }
.metric-label { font-size:.78rem; color:#8da4be; margin-top:2px; }
/* status badges */
.badge-pass  { background:#1a7a4a;color:#fff;padding:2px 8px;border-radius:4px;font-size:.8rem;font-weight:600; }
.badge-fail  { background:#c0392b;color:#fff;padding:2px 8px;border-radius:4px;font-size:.8rem;font-weight:600; }
.badge-cond  { background:#d68910;color:#fff;padding:2px 8px;border-radius:4px;font-size:.8rem;font-weight:600; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# Session-state initialisation
# ─────────────────────────────────────────────────────────────────────────────
_DEFAULTS = {
    "active_page":       "Upload",
    "processing_mode":   "Sequential Scenario Mode",
    "scenarios":         {},
    "processed":         {},
    "comparison_result": None,
    "project_meta":      {},
    "report_template":   None,
    "processing_done":   False,
    "enable_ib_checks":  False,
}
for k, v in _DEFAULTS.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ─────────────────────────────────────────────────────────────────────────────
# Sidebar
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## ⚡ SC Platform")
    st.markdown("*Short Circuit Study Tool*")
    st.markdown("---")

    st.markdown("### Navigation")
    pages = [
        ("Upload",               "📤"),
        ("Preview & Edit",       "🔍"),
        ("Scenario Comparison",  "📊"),
        ("Report",               "📄"),
    ]
    for page, icon in pages:
        is_active = st.session_state.active_page == page
        if st.button(
            f"{icon}  {page}",
            key=f"nav_{page}",
            use_container_width=True,
            type="primary" if is_active else "secondary",
        ):
            st.session_state.active_page = page
            st.rerun()

    st.markdown("---")
    st.markdown("### Processing Mode")
    mode = st.radio(
        "mode",
        ["Sequential Scenario Mode", "Scenario Comparison Mode"],
        index=0 if st.session_state.processing_mode == "Sequential Scenario Mode" else 1,
        label_visibility="collapsed",
    )
    if mode != st.session_state.processing_mode:
        st.session_state.processing_mode = mode

    st.markdown("---")
    st.markdown("### Options")
    st.session_state.enable_ib_checks = st.checkbox(
        "Enable Ib Sym / Ib Asym checks",
        value=st.session_state.enable_ib_checks,
    )

    st.markdown("---")
    n_sc   = len(st.session_state.scenarios)
    n_proc = len(st.session_state.processed)
    st.markdown(f"**Scenarios loaded:** {n_sc}")
    st.markdown(f"**Scenarios processed:** {n_proc}")
    if st.session_state.processing_done:
        st.success("✅ Processing complete")

    if n_proc > 0 and st.button("🔄 Reset All", use_container_width=True):
        for k, v in _DEFAULTS.items():
            st.session_state[k] = v
        st.rerun()

# ─────────────────────────────────────────────────────────────────────────────
# Page router
# ─────────────────────────────────────────────────────────────────────────────
from ui.upload_page   import render_upload_page
from ui.preview_page  import render_preview_page
from ui.scenario_page import render_scenario_page
from ui.report_page   import render_report_page

_ROUTER = {
    "Upload":              render_upload_page,
    "Preview & Edit":      render_preview_page,
    "Scenario Comparison": render_scenario_page,
    "Report":              render_report_page,
}
_ROUTER.get(st.session_state.active_page, render_upload_page)()
