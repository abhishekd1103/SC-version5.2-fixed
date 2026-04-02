"""
ui/upload_page.py
─────────────────
Upload Page — separate Bus / LVCB / HVCB file uploads per scenario.

ETAP exports three separate Excel files per scenario:
  1. Bus Duty  (SC-DD_Grid_Bus_excel.xlsx style)
  2. LVCB Duty (DD-SC-GRID_LVCB.xlsx style)
  3. HVCB Duty (DD_SC_Grid_HVCB.xlsx style)
"""

from __future__ import annotations
import traceback
import streamlit as st
import pandas as pd
from utils.file_parser import parse_etap_file, detect_file_type
from engines.bus_processor  import process_bus
from engines.lvcb_processor import process_lvcb
from engines.hvcb_processor import process_hvcb


def _run_single_scenario(name, raw_bus, raw_lvcb, raw_hvcb, enable_ib):
    """Process one scenario's three DataFrames. Returns (result_dict, errors)."""
    result = {}
    errors = []

    for eq_type, df, processor in [
        ('bus',  raw_bus,  lambda d: process_bus(d, enable_ib)),
        ('lvcb', raw_lvcb, lambda d: process_lvcb(d, enable_ib)),
        ('hvcb', raw_hvcb, lambda d: process_hvcb(d, enable_ib)),
    ]:
        if df is None or df.empty:
            result[eq_type] = None
            errors.append(f"[{name}] {eq_type.upper()}: No data uploaded / empty file.")
            continue
        try:
            result[eq_type] = processor(df)
        except Exception as e:
            result[eq_type] = None
            errors.append(f"[{name}] {eq_type.upper()} processing error: {e}")

    return result, errors


def _file_uploader_row(label: str, key: str) -> pd.DataFrame | None:
    """Upload one ETAP file and return parsed DataFrame."""
    uploaded = st.file_uploader(
        label, type=['xlsx'], key=key, label_visibility='collapsed'
    )
    if uploaded is None:
        return None
    try:
        df = parse_etap_file(uploaded.getvalue(), uploaded.name)
        detected = detect_file_type(df)
        st.caption(f"✅ {len(df)} rows · {len(df.columns)} cols · Auto-detected: **{detected.upper()}**")
        return df
    except Exception as e:
        st.error(f"Parse error: {e}")
        return None


def render_upload_page():
    st.markdown("## 📤 Upload & Process")

    # ─────────────────────────────────────────────────────────────────────────
    # Layout: file uploads (left) | project info (right)
    # ─────────────────────────────────────────────────────────────────────────
    col_files, col_meta = st.columns([3, 2])

    with col_files:
        st.markdown("### Scenario Files")
        st.info(
            "**Upload 3 separate ETAP Excel files per scenario** — "
            "Bus Duty, LVCB Duty, and HVCB Duty sheets are separate exports.",
            icon="ℹ️",
        )

        n_scenarios = st.number_input(
            "Number of scenarios:", min_value=1, max_value=5, value=1, step=1,
            key="n_scenarios_input",
        )

        # Build raw scenario dict
        raw_scenarios: dict[str, dict] = {}

        for i in range(int(n_scenarios)):
            default_name = f"Scenario {i + 1}"
            with st.expander(f"📁 Scenario {i + 1}", expanded=True):
                sc_name = st.text_input(
                    "Scenario Name:", value=default_name, key=f"sc_name_{i}"
                )

                c1, c2, c3 = st.columns(3)
                with c1:
                    st.markdown("**🔵 Bus Excel**")
                    bus_df = _file_uploader_row(
                        "Upload Bus file", f"bus_file_{i}"
                    )
                with c2:
                    st.markdown("**🟡 LVCB Excel**")
                    lvcb_df = _file_uploader_row(
                        "Upload LVCB file", f"lvcb_file_{i}"
                    )
                with c3:
                    st.markdown("**🔴 HVCB Excel**")
                    hvcb_df = _file_uploader_row(
                        "Upload HVCB file", f"hvcb_file_{i}"
                    )

                if any(df is not None for df in [bus_df, lvcb_df, hvcb_df]):
                    raw_scenarios[sc_name] = {
                        'bus': bus_df, 'lvcb': lvcb_df, 'hvcb': hvcb_df
                    }

                    # Quick preview
                    for label, df in [('Bus', bus_df), ('LVCB', lvcb_df), ('HVCB', hvcb_df)]:
                        if df is not None and not df.empty:
                            with st.expander(f"Preview {label} (first 5 rows)"):
                                st.dataframe(df.head(5), use_container_width=True)

        st.markdown("---")
        st.markdown("### Report Template *(optional)*")
        tmpl = st.file_uploader(
            "Upload SC_Study_Report_Template.docx:", type=["docx"],
            key="template_upload",
        )
        if tmpl:
            st.session_state.report_template = tmpl.getvalue()
            st.success("✅ Template ready")

    with col_meta:
        st.markdown("### Project Information")
        meta = st.session_state.get("project_meta", {})

        fields = [
            ("project_name",     "Project Name",        ""),
            ("client_name",      "Client",              ""),
            ("project_location", "Site / Facility",     ""),
            ("document_no",      "Document No.",        "SC-001"),
            ("software_name",    "Software",            "ETAP"),
            ("software_version", "Version",             "22.0"),
            ("study_standard",   "Study Standard",      "IEC 60909-0:2016"),
            ("engineer_name",    "Prepared By",         ""),
            ("reviewer_name",    "Reviewed By",         ""),
        ]

        new_meta = {}
        for key, label, default in fields:
            new_meta[key] = st.text_input(
                label, value=meta.get(key, default), key=f"meta_{key}"
            )

        new_meta["executive_summary"] = st.text_area(
            "Executive Summary:",
            value=meta.get("executive_summary",
                "This report presents the results of the Short Circuit "
                "Fault Study conducted in accordance with IEC 60909-0:2016."),
            height=80, key="meta_exec_summary",
        )

        new_meta["study_objective"] = st.text_area(
            "Study Objective:",
            value=meta.get("study_objective",
                "The objective is to calculate fault levels at each bus and "
                "evaluate whether the rated SC capacities of installed "
                "equipment are adequate for calculated fault currents."),
            height=80, key="meta_study_obj",
        )

        st.session_state.project_meta = new_meta

    # ─────────────────────────────────────────────────────────────────────────
    # Process button
    # ─────────────────────────────────────────────────────────────────────────
    st.markdown("---")
    if not raw_scenarios:
        st.warning("Upload at least one scenario file to run processing.", icon="⚠️")
        return

    c_btn, c_info = st.columns([1, 3])
    with c_btn:
        run_btn = st.button("⚡ Run Processing", type="primary", use_container_width=True)

    if run_btn:
        all_processed = {}
        all_errors    = []

        with st.spinner("Processing all scenarios…"):
            for sc_name, raw in raw_scenarios.items():
                proc, errs = _run_single_scenario(
                    sc_name,
                    raw.get('bus'), raw.get('lvcb'), raw.get('hvcb'),
                    st.session_state.get('enable_ib_checks', False),
                )
                all_processed[sc_name] = proc
                all_errors.extend(errs)

        st.session_state.scenarios      = raw_scenarios
        st.session_state.processed      = all_processed
        st.session_state.processing_done = True
        st.session_state.comparison_result = None  # Reset on new processing

        if all_errors:
            with st.expander("⚠️ Processing warnings", expanded=True):
                for e in all_errors:
                    st.warning(e)

        st.success(f"✅ {len(all_processed)} scenario(s) processed.")

        # Summary grid
        st.markdown("#### Quick Results Summary")
        for sc_name, data in all_processed.items():
            cols = st.columns(3)
            for idx, (eq_type, lbl) in enumerate(
                [('bus','Bus'), ('lvcb','LVCB'), ('hvcb','HVCB')]
            ):
                df = data.get(eq_type)
                with cols[idx]:
                    if df is not None and 'overall_status' in df.columns:
                        total = len(df)
                        fails = int((df.overall_status == 'FAIL').sum())
                        passes = int((df.overall_status == 'PASS').sum())
                        excl  = int((df.overall_status == 'EXCLUDED').sum())
                        st.metric(
                            f"{sc_name} — {lbl}",
                            f"{passes}/{total - excl} Pass",
                            delta=f"-{fails} FAIL" if fails else "✓ All Pass",
                            delta_color="inverse" if fails else "normal",
                        )
                    else:
                        st.metric(f"{sc_name} — {lbl}", "No data")

        st.info("➡️ Go to **Preview & Edit** to review results.", icon="ℹ️")
