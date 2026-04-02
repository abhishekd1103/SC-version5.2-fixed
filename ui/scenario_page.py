"""
ui/scenario_page.py
────────────────────
Scenario Comparison Page — visual comparison preview + worst-case detection.
"""

from __future__ import annotations
import io
import pandas as pd
import numpy as np
import streamlit as st
from engines.scenario_processor import compare_scenarios, summary_table, get_failed_devices

_PARAM_OPTIONS = {
    'I"k (kA)':       'sim_ik',
    'Ip (kA)':        'sim_ip',
    'Ib Sym (kA)':    'sim_ib_sym',
    'Ib Asym (kA)':   'sim_ib_asym',
    'I"k Util %':     'ik_utilization',
    'Ip Util %':      'ip_utilization',
}

_ID_COLS = {'bus': 'bus_id', 'lvcb': 'cb_id', 'hvcb': 'cb_id'}


def _bg_comp(val):
    v = str(val).upper()
    if 'FAIL' in v:       return 'background-color:#4a1515;color:#f5a5a5'
    if 'CONDITIONAL' in v:return 'background-color:#4a3800;color:#ffd980'
    if 'PASS' in v:       return 'background-color:#0d3321;color:#7fe8b0'
    if v == 'OFF':        return 'background-color:#1f2a36;color:#8da4be'
    return ''


def _util_bar_bg(val):
    try:
        v = float(val)
        if v > 99: return 'background-color:#4a1515;color:#f5a5a5'
        if v > 90: return 'background-color:#4a3800;color:#ffd980'
    except Exception: pass
    return ''


def _style_comp(df: pd.DataFrame) -> pd.Styler:
    s = df.style
    for c in df.columns:
        if 'status' in c.lower(): s = s.applymap(_bg_comp, subset=[c])
        if 'util' in c.lower() or '%' in c:  s = s.applymap(_util_bar_bg, subset=[c])
    return s


def _render_comparison_tab(eq_type: str, processed: dict, params: list[str]):
    id_col = _ID_COLS[eq_type]
    scenario_names = list(processed.keys())

    # ── Summary table ─────────────────────────────────────────────────────────
    st.markdown("##### Pass / Fail Summary")
    summ = summary_table(processed, eq_type)
    if not summ.empty:
        st.dataframe(summ, use_container_width=True, hide_index=True, height=150)

    if len(processed) < 2:
        st.info("Load at least 2 scenarios to enable comparison.", icon="ℹ️")
        return

    st.markdown("---")
    st.markdown("##### Detailed Comparison Table")

    try:
        comp = compare_scenarios(processed, eq_type, id_col, params)
    except Exception as e:
        st.error(f"Comparison error: {e}")
        return

    if comp.empty:
        st.warning("No comparison data generated.")
        return

    # Store for report generation
    if not isinstance(st.session_state.get('comparison_result'), dict):
        st.session_state.comparison_result = {}
    st.session_state.comparison_result[eq_type] = comp

    # Styled table
    st.dataframe(_style_comp(comp), use_container_width=True, height=420)

    # ── Download comparison Excel ─────────────────────────────────────────────
    buf = io.BytesIO()
    comp.to_excel(buf, index=False, engine='openpyxl')
    buf.seek(0)
    st.download_button(
        f"⬇️ Download {eq_type.upper()} Comparison Excel",
        data=buf,
        file_name=f"{eq_type}_comparison.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_comp_{eq_type}",
    )

    # ── Worst-case failures ───────────────────────────────────────────────────
    status_cols = [c for c in comp.columns if 'status' in c.lower() and 'worst' in c.lower()]
    fail_mask = pd.Series([False] * len(comp))
    for c in status_cols:
        fail_mask = fail_mask | (comp[c].astype(str).str.upper() == 'FAIL')

    n_fail = int(fail_mask.sum())
    if n_fail:
        st.error(f"⚠️ {n_fail} item(s) FAIL under worst-case scenario.")
        with st.expander("View Worst-Case Failures"):
            st.dataframe(_style_comp(comp[fail_mask]), use_container_width=True)
    else:
        st.success("✅ All items pass under worst-case analysis.")

    # ── Visual bar chart: max utilization across scenarios ────────────────────
    util_col = next((c for c in comp.columns if 'worst' in c.lower() and 'util' in c.lower()), None)
    if util_col and len(comp) > 0:
        chart_df = comp[[id_col, util_col]].copy()
        chart_df = chart_df.dropna().sort_values(util_col, ascending=False).head(20)
        chart_df = chart_df.rename(columns={id_col: 'Equipment', util_col: 'Worst-Case Utilization (%)'})
        if not chart_df.empty:
            st.markdown("##### Worst-Case Utilization — Top Items")
            st.bar_chart(chart_df.set_index('Equipment')['Worst-Case Utilization (%)'])


def render_scenario_page():
    st.markdown("## 📊 Scenario Comparison")

    if not st.session_state.get("processing_done"):
        st.warning("No processed data. Upload files and run processing first.")
        if st.button("Go to Upload"):
            st.session_state.active_page = "Upload"
            st.rerun()
        return

    processed = st.session_state.processed
    n_sc = len(processed)

    if n_sc < 2:
        st.info(
            f"Only {n_sc} scenario loaded. Load 2–5 scenarios for comparison. "
            "Individual results are in **Preview & Edit**.", icon="ℹ️"
        )

    # ── Parameter selector ─────────────────────────────────────────────────────
    st.markdown("### Comparison Parameters")
    sel_labels = st.multiselect(
        "Select parameters to compare:",
        list(_PARAM_OPTIONS.keys()),
        default=['I"k (kA)', 'Ip (kA)'],
        key="comp_params",
    )
    params = [_PARAM_OPTIONS[l] for l in sel_labels if l in _PARAM_OPTIONS] or ['sim_ik', 'sim_ip']

    st.markdown("---")

    tab_bus, tab_lvcb, tab_hvcb = st.tabs(
        ["🔵 Bus", "🟡 LVCB", "🔴 HVCB"]
    )
    with tab_bus:  _render_comparison_tab('bus',  processed, params)
    with tab_lvcb: _render_comparison_tab('lvcb', processed, params)
    with tab_hvcb: _render_comparison_tab('hvcb', processed, params)
