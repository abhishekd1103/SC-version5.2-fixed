"""
utils/excel_export.py
═════════════════════
Professional Excel export for processed SC study results.

Improvements over the basic pandas .to_excel():
  • Auto column width (fit content)
  • Bold, coloured header row with freeze
  • Alternating row shading
  • Conditional formatting: PASS (green), FAIL (red), PASS (Conditional) (amber)
  • Table-style borders
  • Centre alignment for numeric / status columns
  • One sheet per equipment type (Bus, LVCB, HVCB), plus a Summary sheet

Public API
──────────
export_to_excel(processed, scenario_name, col_config) -> bytes
export_all_scenarios(processed, col_config) -> bytes
"""

from __future__ import annotations

import io
from typing import Any

import pandas as pd

try:
    import openpyxl
    from openpyxl.styles import (
        Alignment, Border, Font, GradientFill, PatternFill, Side
    )
    from openpyxl.utils import get_column_letter
    from openpyxl.formatting.rule import CellIsRule
    _HAS_OPENPYXL = True
except ImportError:
    _HAS_OPENPYXL = False

from reporting.column_config import (
    BUS_EVALUATED_TYPES, STATUS_CONDITIONAL, STATUS_EXCLUDED,
    STATUS_FAIL, STATUS_PASS,
    EXCEL_FILL_CONDITIONAL, EXCEL_FILL_FAIL, EXCEL_FILL_HEADER,
    EXCEL_FILL_PASS, EXCEL_FILL_ROW_EVEN, EXCEL_FILL_ROW_ODD,
)

# ── Colour helpers ────────────────────────────────────────────────────────────
def _pf(hex_color: str) -> "PatternFill":
    return PatternFill("solid", fgColor=hex_color)

def _border(style="thin") -> "Border":
    s = Side(style=style, color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def _font(bold=False, color="000000", size=9) -> "Font":
    return Font(bold=bold, color=color, size=size, name="Arial")

def _align(horizontal="left", wrap=False) -> "Alignment":
    return Alignment(horizontal=horizontal, vertical="center", wrap_text=wrap)

# Numeric / status columns that get centre alignment
_CENTRE_COLS = {
    "nominal_kv","kv","cfactor","rated_ip","rated_ik","rated_ib_sym","rated_ib_asym",
    "sim_ip","sim_ik","sim_ib_sym","sim_ib_asym",
    "ip_utilization","ik_utilization","ip_status","ik_status",
    "ib_sym_status","ib_asym_status","overall_status",
    "ip_severity","ik_severity","voltage_class","forced_pass","top10_fault_bus",
}


# ── Core worksheet builder ────────────────────────────────────────────────────

def _write_sheet(
    ws,
    df: pd.DataFrame,
    col_map: dict[str, str],
    sheet_title: str,
) -> None:
    """
    Write *df* to openpyxl worksheet *ws* with full formatting.

    Parameters
    ----------
    ws       : openpyxl Worksheet
    df       : processed DataFrame (canonical column names)
    col_map  : {canonical_col: display_label}  (ordered)
    sheet_title : used for the tab title
    """
    if df is None or df.empty:
        ws.cell(1, 1, "No data available").font = _font(bold=True)
        return

    # Only keep columns present in the DataFrame
    disp_cols = [(k, v) for k, v in col_map.items() if k in df.columns]
    if not disp_cols:
        ws.cell(1, 1, "No matching columns.").font = _font(bold=True)
        return

    keys   = [k for k, _ in disp_cols]
    labels = [v for _, v in disp_cols]
    n_cols = len(labels)

    # ── Header row ────────────────────────────────────────────────────────────
    for ci, label in enumerate(labels, 1):
        cell = ws.cell(row=1, column=ci, value=label)
        cell.font      = _font(bold=True, color="FFFFFF", size=9)
        cell.fill      = _pf(EXCEL_FILL_HEADER)
        cell.border    = _border("medium")
        cell.alignment = _align("center")

    ws.freeze_panes = ws.cell(row=2, column=1)

    # ── Data rows ─────────────────────────────────────────────────────────────
    for ri, (_, data_row) in enumerate(df[keys].iterrows(), 2):
        fill_base = EXCEL_FILL_ROW_ODD if ri % 2 == 0 else EXCEL_FILL_ROW_EVEN
        status_val = str(data_row.get("overall_status", "")).upper()

        # Status-based override fill
        if "CONDITIONAL" in status_val:
            row_fill = EXCEL_FILL_CONDITIONAL
        elif "FAIL" in status_val:
            row_fill = EXCEL_FILL_FAIL
        elif "PASS" in status_val:
            row_fill = EXCEL_FILL_PASS
        else:
            row_fill = fill_base

        for ci, key in enumerate(keys, 1):
            val = data_row[key]
            if pd.isna(val):
                val = ""
            elif isinstance(val, float):
                val = round(val, 4)

            cell = ws.cell(row=ri, column=ci, value=val)
            cell.border    = _border()
            cell.font      = _font(size=9)
            cell.alignment = _align(
                "center" if key in _CENTRE_COLS else "left",
                wrap=True,
            )
            # Per-cell status colouring only for status column; rest uses row colour
            if key == "overall_status":
                if "CONDITIONAL" in str(val).upper():
                    cell.fill = _pf(EXCEL_FILL_CONDITIONAL)
                    cell.font = _font(bold=True, color="7D4E00", size=9)
                elif "FAIL" in str(val).upper():
                    cell.fill = _pf(EXCEL_FILL_FAIL)
                    cell.font = _font(bold=True, color="9C0006", size=9)
                elif "PASS" in str(val).upper():
                    cell.fill = _pf(EXCEL_FILL_PASS)
                    cell.font = _font(bold=True, color="276221", size=9)
                else:
                    cell.fill = _pf(fill_base)
            else:
                cell.fill = _pf(fill_base)

    # ── Auto column widths ────────────────────────────────────────────────────
    for ci, key in enumerate(keys, 1):
        col_letter = get_column_letter(ci)
        # Header width
        max_width = len(labels[ci - 1]) + 2
        # Data width
        for ri in range(2, ws.max_row + 1):
            cell_val = ws.cell(ri, ci).value
            if cell_val is not None:
                max_width = max(max_width, len(str(cell_val)) + 2)
        # Cap at 40 characters
        ws.column_dimensions[col_letter].width = min(max_width, 40)

    # ── Row height ────────────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 20
    for ri in range(2, ws.max_row + 1):
        ws.row_dimensions[ri].height = 15


# ── Summary sheet ─────────────────────────────────────────────────────────────

def _write_summary_sheet(ws, processed: dict, col_config: dict) -> None:
    """Write a cross-scenario summary to *ws*."""
    headers = ["Scenario", "Equipment Type", "Total (Evaluated)",
               "Pass", "Fail", "Conditional", "Pass Rate (%)"]
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(1, ci, h)
        cell.font      = _font(bold=True, color="FFFFFF", size=9)
        cell.fill      = _pf(EXCEL_FILL_HEADER)
        cell.border    = _border("medium")
        cell.alignment = _align("center")

    ws.freeze_panes = ws.cell(2, 1)

    ri = 2
    for sc_name, data in processed.items():
        for eq_type in ("bus", "lvcb", "hvcb"):
            df = data.get(eq_type)
            if df is None or df.empty or "overall_status" not in df.columns:
                continue

            # Fix #5: Bus counts only Switchgear + Switchboard
            if eq_type == "bus" and "bus_type" in df.columns:
                df_eval = df[df["bus_type"].isin(BUS_EVALUATED_TYPES)]
            else:
                df_eval = df[df["overall_status"] != STATUS_EXCLUDED]

            total = len(df_eval)
            pass_ = int((df_eval["overall_status"] == STATUS_PASS).sum())
            fail_ = int((df_eval["overall_status"] == STATUS_FAIL).sum())
            cond  = int(df_eval["overall_status"].str.contains("Conditional", na=False).sum())
            rate  = round((pass_ + cond) / total * 100, 1) if total > 0 else 0.0

            row_data = [sc_name, eq_type.upper(), total, pass_, fail_, cond, f"{rate}%"]
            fill_hex  = EXCEL_FILL_ROW_ODD if ri % 2 == 0 else EXCEL_FILL_ROW_EVEN

            for ci, val in enumerate(row_data, 1):
                cell = ws.cell(ri, ci, val)
                cell.border    = _border()
                cell.font      = _font(size=9)
                cell.fill      = _pf(fill_hex)
                cell.alignment = _align("center" if ci > 1 else "left")
                if ci == 5 and isinstance(val, int) and val > 0:   # Fail column
                    cell.font = _font(bold=True, color="9C0006", size=9)
            ri += 1

    for ci in range(1, len(headers) + 1):
        col_letter = get_column_letter(ci)
        ws.column_dimensions[col_letter].width = max(
            len(headers[ci - 1]) + 2,
            max((len(str(ws.cell(r, ci).value or "")) for r in range(1, ri)), default=0) + 2,
        )
    ws.row_dimensions[1].height = 20


# ── Public API ────────────────────────────────────────────────────────────────

def export_to_excel(
    processed_scenario: dict[str, pd.DataFrame | None],
    scenario_name: str,
    col_config: dict[str, dict[str, str]],
) -> bytes:
    """
    Export one scenario's Bus / LVCB / HVCB results to a formatted Excel workbook.

    Returns bytes suitable for st.download_button().
    """
    if not _HAS_OPENPYXL:
        # Fallback: plain pandas export
        buf = io.BytesIO()
        with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
            for eq_type in ("bus", "lvcb", "hvcb"):
                df = processed_scenario.get(eq_type)
                if df is not None and not df.empty:
                    df.to_excel(writer, sheet_name=eq_type.upper(), index=False)
        return buf.getvalue()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # remove default sheet

    sheet_order = [
        ("bus",  "Bus Results"),
        ("hvcb", "HVCB Results"),
        ("lvcb", "LVCB Results"),
    ]
    for eq_type, sheet_name in sheet_order:
        df     = processed_scenario.get(eq_type)
        c_map  = col_config.get(eq_type, {})
        ws     = wb.create_sheet(title=sheet_name)
        _write_sheet(ws, df, c_map, sheet_name)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_all_scenarios(
    processed: dict[str, dict[str, pd.DataFrame | None]],
    col_config: dict[str, dict[str, str]],
) -> bytes:
    """
    Export ALL scenarios to a single Excel workbook.

    Sheet layout:
      • Summary  (cross-scenario pass/fail counts)
      • {Scenario} — Bus
      • {Scenario} — LVCB
      • {Scenario} — HVCB
    """
    if not _HAS_OPENPYXL:
        buf = io.BytesIO()
        frames = []
        for sc, data in processed.items():
            for eq in ("bus", "lvcb", "hvcb"):
                df = data.get(eq)
                if df is not None:
                    df = df.copy()
                    df.insert(0, "Scenario", sc)
                    df.insert(1, "Equipment", eq.upper())
                    frames.append(df)
        if frames:
            pd.concat(frames, ignore_index=True).to_excel(buf, index=False)
        return buf.getvalue()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Summary first
    ws_sum = wb.create_sheet("Summary")
    _write_summary_sheet(ws_sum, processed, col_config)

    # Per-scenario sheets
    for sc_name, data in processed.items():
        # Truncate sheet name (Excel limit 31 chars)
        sc_short = sc_name[:18] if len(sc_name) > 18 else sc_name
        for eq_type, label in [("bus","Bus"),("hvcb","HVCB"),("lvcb","LVCB")]:
            df    = data.get(eq_type)
            c_map = col_config.get(eq_type, {})
            title = f"{sc_short} — {label}"[:31]
            ws    = wb.create_sheet(title=title)
            _write_sheet(ws, df, c_map, title)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
