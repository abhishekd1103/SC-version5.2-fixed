"""
ui/preview_page.py
──────────────────
Preview & Engineering Review Interface.

Features:
- Editable table (st.data_editor) for remark, review_comment, forced_pass
- Inline forced-pass override with dropdown
- Severity colour coding
- Top-10 fault bus highlight
- Download processed Excel per equipment type
- Dynamic column selection
"""

from __future__ import annotations
import io
import pandas as pd
import numpy as np
import streamlit as st
from engines.bus_processor  import apply_forced_pass
from engines.lvcb_processor import apply_forced_pass_cb


# ─────────────────────────────────────────────────────────────────────────────
# Styling helpers
# ─────────────────────────────────────────────────────────────────────────────

def _bg(val):
    v = str(val).upper()
    if 'FAIL' in v:       return 'background-color:#4a1515;color:#f5a5a5'
    if 'CONDITIONAL' in v:return 'background-color:#4a3800;color:#ffd980'
    if 'PASS' in v:       return 'background-color:#0d3321;color:#7fe8b0'
    if v in ('EXCLUDED','OFF'): return 'background-color:#1f2a36;color:#8da4be'
    return ''

def _util_bg(val):
    try:
        v = float(val)
        if v > 99: return 'background-color:#4a1515;color:#f5a5a5'
        if v > 90: return 'background-color:#4a3800;color:#ffd980'
        if v > 70: return 'background-color:#0d2a4a;color:#93c5fd'
    except Exception: pass
    return ''

def _style(df: pd.DataFrame) -> pd.Styler:
    s = df.style
    status_cols = [c for c in df.columns if 'Status' in c or 'status' in c.lower()]
    util_cols   = [c for c in df.columns if 'Util' in c or 'util' in c.lower()]
    # pandas 2.1+ renamed applymap → map
    _map = getattr(s, 'map', None) or getattr(s, 'applymap')
    for c in status_cols: s = _map(_bg, subset=[c])
    for c in util_cols:   s = _map(_util_bg, subset=[c])
    return s


# ─────────────────────────────────────────────────────────────────────────────
# Column display configs
# ─────────────────────────────────────────────────────────────────────────────

BUS_COLS_ALL = {
    'bus_id':          'Bus ID',
    'nominal_kv':      'Nominal kV',
    'voltage_class':   'Volt. Class',
    'bus_type':        'Type',
    'rated_ip':        'Rated Ip (kA)',
    'rated_ik':        'Rated I"k (kA)',
    'sim_ip':          'Sim. Ip (kA)',
    'sim_ik':          'Sim. I"k (kA)',
    'ip_utilization':  'Ip Util%',
    'ik_utilization':  'I"k Util%',
    'ip_severity':     'Ip Severity',
    'ik_severity':     'I"k Severity',
    'ip_status':       'Ip Status',
    'ik_status':       'I"k Status',
    'overall_status':  'Overall Status',
    'engineer_remark': 'Engineer Remark',
    'review_comment':  'Review Comment',
}

CB_COLS_ALL = {
    'cb_id':           'Breaker ID',
    'bus':             'Bus',
    'kv':              'kV',
    'rated_ip':        'Rated Ip (kA)',
    'rated_ik':        'Rated I"k (kA)',
    'rated_ib_sym':    'Rated Ib Sym (kA)',
    'rated_ib_asym':   'Rated Ib Asym (kA)',
    'sim_ip':          'Sim. Ip (kA)',
    'sim_ik':          'Sim. I"k (kA)',
    'sim_ib_sym':      'Sim. Ib Sym (kA)',
    'sim_ib_asym':     'Sim. Ib Asym (kA)',
    'ip_utilization':  'Ip Util%',
    'ik_utilization':  'I"k Util%',
    'ip_status':       'Ip Status',
    'ik_status':       'I"k Status',
    'ib_sym_status':   'Ib Sym Status',
    'ib_asym_status':  'Ib Asym Status',
    'overall_status':  'Overall Status',
    'engineer_remark': 'Engineer Remark',
    'review_comment':  'Review Comment',
}

BUS_COLS_DEFAULT  = ['bus_id','nominal_kv','voltage_class','rated_ip','rated_ik',
                     'sim_ip','sim_ik','ip_utilization','ik_utilization',
                     'ip_status','ik_status','overall_status','engineer_remark']
CB_COLS_DEFAULT   = ['cb_id','bus','kv','rated_ip','rated_ik','sim_ip','sim_ik',
                     'ip_utilization','ik_utilization','ip_status','ik_status',
                     'overall_status','engineer_remark']


def _download_excel(df: pd.DataFrame, scenario: str, eq_type: str):
    """Formatted Excel download using excel_export.py."""
    from reporting.column_config import (
        BUS_COLUMN_MAP, LVCB_COLUMN_MAP, HVCB_COLUMN_MAP,
        BUS_DEFAULT_COLS, LVCB_DEFAULT_COLS, HVCB_DEFAULT_COLS,
        build_col_map,
    )
    from utils.excel_export import export_to_excel
    col_map = {
        "bus":  build_col_map(BUS_COLUMN_MAP,  BUS_DEFAULT_COLS),
        "lvcb": build_col_map(LVCB_COLUMN_MAP, LVCB_DEFAULT_COLS),
        "hvcb": build_col_map(HVCB_COLUMN_MAP, HVCB_DEFAULT_COLS),
    }
    excel_bytes = export_to_excel({eq_type: df}, scenario, col_map)
    fname = f"{scenario.replace(" ","_")}_{eq_type}_processed.xlsx"
    st.download_button(
        f"⬇️ Download {eq_type.upper()} Excel (Formatted)",
        data=excel_bytes, file_name=fname,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f"dl_{scenario}_{eq_type}",
    )


# ─────────────────────────────────────────────────────────────────────────────
# Equipment tab renderer
# ─────────────────────────────────────────────────────────────────────────────

def _render_tab(scenario_name: str, eq_type: str, id_col: str):
    data = st.session_state.processed.get(scenario_name, {})
    df   = data.get(eq_type)

    if df is None or df.empty:
        st.info(f"No {eq_type.upper()} data for {scenario_name}.")
        return

    # ── Summary tiles ─────────────────────────────────────────────────────────
    total    = len(df)
    passes   = int((df.overall_status == 'PASS').sum())
    fails    = int((df.overall_status == 'FAIL').sum())
    cond     = int(df.overall_status.str.contains('Conditional', na=False).sum())
    excl     = int((df.overall_status == 'EXCLUDED').sum())
    evaluated = total - excl
    rate_pct  = round((passes + cond) / evaluated * 100, 1) if evaluated else 0.0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total",     total)
    c2.metric("Pass",      passes,      delta=None)
    c3.metric("Fail",      fails,       delta=f"-{fails}" if fails else None, delta_color='inverse' if fails else 'normal')
    c4.metric("Pass Rate", f"{rate_pct}%")

    # ── Column selector ───────────────────────────────────────────────────────
    col_map  = BUS_COLS_ALL if eq_type == 'bus' else CB_COLS_ALL
    defaults = BUS_COLS_DEFAULT if eq_type == 'bus' else CB_COLS_DEFAULT
    avail    = [k for k in col_map if k in df.columns]
    default_sel = [k for k in defaults if k in avail]

    with st.expander("🔧 Choose Columns to Display"):
        selected_keys = st.multiselect(
            "Columns:",
            options=avail,
            default=default_sel,
            format_func=lambda k: col_map.get(k, k),
            key=f"col_sel_{scenario_name}_{eq_type}",
        )
    if not selected_keys:
        selected_keys = default_sel

    # ── Filters ───────────────────────────────────────────────────────────────
    with st.expander("🔍 Filters"):
        fc1, fc2 = st.columns(2)
        with fc1:
            statuses = df.overall_status.unique().tolist()
            status_f = st.multiselect(
                "Status filter:", statuses, key=f"sf_{scenario_name}_{eq_type}"
            )
        with fc2:
            if eq_type == 'bus' and 'voltage_class' in df.columns:
                vc_opts = df.voltage_class.unique().tolist()
                vc_f    = st.multiselect("Voltage Class:", vc_opts,
                                         key=f"vcf_{scenario_name}_{eq_type}")
            else:
                vc_f = []

    filt = df.copy()
    if status_f:
        filt = filt[filt.overall_status.isin(status_f)]
    if vc_f and 'voltage_class' in filt.columns:
        filt = filt[filt.voltage_class.isin(vc_f)]

    # ── Styled display table ──────────────────────────────────────────────────
    disp = filt[selected_keys].rename(columns=col_map)
    st.dataframe(_style(disp), use_container_width=True, height=380)

    # ── Top-10 fault buses ────────────────────────────────────────────────────
    if eq_type == 'bus' and 'top10_fault_bus' in df.columns:
        t10 = df[df.top10_fault_bus == True]
        if not t10.empty:
            t10_cols = [c for c in ['bus_id','nominal_kv','sim_ik','rated_ik',
                                     'ik_utilization','overall_status'] if c in t10.columns]
            with st.expander(f"🔴 Top-10 Highest Fault Buses ({len(t10)})"):
                st.dataframe(_style(t10[t10_cols].rename(columns=col_map)),
                             use_container_width=True)

    # ── Download Excel ─────────────────────────────────────────────────────────
    _download_excel(df, scenario_name, eq_type)

    # ─────────────────────────────────────────────────────────────────────────
    # Engineering review — Forced Pass override
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown("---")
    st.markdown("### ✏️ Engineering Review — Override & Remarks")

    if id_col not in df.columns:
        st.warning(f"ID column `{id_col}` not found in data.")
        return

    # Show FAIL items for quick reference
    fail_ids = df.loc[df.overall_status == 'FAIL', id_col].tolist()
    if fail_ids:
        st.markdown(f"**{len(fail_ids)} FAIL item(s) in this scenario:**")
        st.code(", ".join(str(x) for x in fail_ids[:20]))

    with st.form(key=f"override_form_{scenario_name}_{eq_type}"):
        sel_ids = st.multiselect(
            "Select equipment IDs to edit:",
            options=df[id_col].dropna().unique().tolist(),
            default=fail_ids[:5] if fail_ids else [],
        )
        remark = st.text_area(
            "Engineering Remark / Justification:",
            placeholder="e.g. Upstream current-limiting fuse installed — "
                        "actual fault energy limited. Manufacturer certified.",
        )
        override_type = st.radio(
            "Action:", ["Forced Pass (Conditional)", "Update Remark Only"],
            horizontal=True,
        )
        submitted = st.form_submit_button("✅ Apply", type="primary")

    if submitted:
        if not sel_ids:
            st.warning("Select at least one equipment ID.")
        elif not remark.strip():
            st.warning("Enter a remark/justification.")
        else:
            updated = df.copy()
            if override_type.startswith("Forced"):
                if eq_type == 'bus':
                    updated = apply_forced_pass(updated, id_col, sel_ids, remark)
                else:
                    updated = apply_forced_pass_cb(updated, id_col, sel_ids, remark)
            else:
                mask = updated[id_col].isin(sel_ids)
                updated.loc[mask, 'engineer_remark'] = remark

            st.session_state.processed[scenario_name][eq_type] = updated
            st.success(f"✅ Applied to {len(sel_ids)} item(s).")
            st.rerun()

    # ── Inline editable remark table ─────────────────────────────────────────
    st.markdown("#### 📝 Edit Remarks Directly in Table")
    edit_cols = [id_col, 'overall_status', 'engineer_remark', 'review_comment']
    edit_cols = [c for c in edit_cols if c in df.columns]
    edit_df   = df[edit_cols].copy()
    display_name_map = {**BUS_COLS_ALL, **CB_COLS_ALL}
    edit_df_display  = edit_df.rename(columns=display_name_map)

    edited = st.data_editor(
        edit_df_display,
        use_container_width=True,
        num_rows="fixed",
        key=f"editor_{scenario_name}_{eq_type}",
        column_config={
            display_name_map.get(id_col, id_col): st.column_config.TextColumn(disabled=True),
            display_name_map.get('overall_status', 'Overall Status'): st.column_config.SelectboxColumn(
                options=["PASS", "FAIL", "PASS (Conditional)", "EXCLUDED", "N/A"],
            ),
            display_name_map.get('engineer_remark', 'Engineer Remark'): st.column_config.TextColumn(width="large"),
            display_name_map.get('review_comment', 'Review Comment'): st.column_config.TextColumn(width="large"),
        },
        height=300,
    )

    if st.button("💾 Save Table Edits", key=f"save_edits_{scenario_name}_{eq_type}"):
        # Map back to canonical names
        rev_map = {v: k for k, v in display_name_map.items()}
        edited_canon = edited.rename(columns=rev_map)
        updated = df.copy()
        for col in ['overall_status', 'engineer_remark', 'review_comment']:
            if col in edited_canon.columns and col in updated.columns:
                updated[col] = edited_canon[col].values
        st.session_state.processed[scenario_name][eq_type] = updated
        st.success("✅ Edits saved.")
        st.rerun()


# ─────────────────────────────────────────────────────────────────────────────
# Page entry point
# ─────────────────────────────────────────────────────────────────────────────

def render_preview_page():
    st.markdown("## 🔍 Preview & Engineering Review")

    if not st.session_state.get("processing_done"):
        st.warning("No processed data yet. Upload files and run processing first.")
        if st.button("Go to Upload"):
            st.session_state.active_page = "Upload"
            st.rerun()
        return

    processed = st.session_state.processed
    scenario_names = list(processed.keys())

    selected = st.selectbox("Select Scenario:", scenario_names, key="preview_sc")

    tab_bus, tab_lvcb, tab_hvcb = st.tabs(["🔵 Bus", "🟡 LVCB", "🔴 HVCB"])
    with tab_bus:
        _render_tab(selected, 'bus',  'bus_id')
    with tab_lvcb:
        _render_tab(selected, 'lvcb', 'cb_id')
    with tab_hvcb:
        _render_tab(selected, 'hvcb', 'cb_id')
