"""
reporting/column_config.py
══════════════════════════
DEVELOPER CONFIGURATION — Column Mapping Registry
══════════════════════════════════════════════════

This is the ONLY file you need to change to:
  • Rename report column headers
  • Add or remove columns from result tables
  • Change which data fields appear in Bus / LVCB / HVCB tables

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
HOW IT WORKS
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Each mapping is a dict:
    { "internal_column_name": "Report Header Label" }

The LEFT side (key)   = the column name in the processed pandas DataFrame
The RIGHT side (value) = the column header text printed in the Word report
                         and the Excel download

IMPORTANT: Only the report label changes — the processing engine is untouched.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
EXAMPLE — Rename "Rated Duty" to 'Rated I"k'
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
In BUS_COLUMN_MAP change:
    "rated_ik": 'Rated Duty',
to:
    "rated_ik": 'Rated I"k (kA)',

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
EXAMPLE — Add a new column (e.g. Ik steady-state)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
In LVCB_COLUMN_MAP add:
    "sim_ik_steady": "Ik Steady-State (kA)",

The key "sim_ik_steady" must exist in the processed DataFrame.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
EXAMPLE — Remove a column from the report
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Simply delete the line.  The column will silently vanish from tables.

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
WHERE ARE THESE USED?
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
  • reporting/report_builder.py  — DOCX report tables
  • utils/excel_export.py        — Processed Excel download
  • ui/report_page.py            — Column selector UI (pre-populated from here)

━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
IMPORTANT RULES
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
1. Never rename the KEYS — they must match DataFrame column names.
2. The VALUE (label) can be any text you want in the report.
3. Column order in the dict = column order in the report table.
4. "overall_status" must always be included (used for conditional formatting).
5. The id column (bus_id or cb_id) must always be first.
"""

# ──────────────────────────────────────────────────────────────────────────────
# BUS TABLE — columns produced by engines/bus_processor.py
# ──────────────────────────────────────────────────────────────────────────────
BUS_COLUMN_MAP: dict[str, str] = {
    "bus_id":          "Bus ID",
    "nominal_kv":      "Nominal kV",
    "voltage_class":   "Class",
    "bus_type":        "Type",
    "cfactor":         "C-Factor",
    "rated_ip":        "Rated Ip (kA)",
    "rated_ik":        'Rated I"k (kA)',
    "sim_ip":          "Sim. Ip (kA)",
    "sim_ik":          'Sim. I"k (kA)',
    "ip_utilization":  "Ip Util%",
    "ik_utilization":  'I"k Util%',
    "ip_severity":     "Ip Severity",
    "ik_severity":     'I"k Severity',
    "ip_status":       "Ip Status",
    "ik_status":       'I"k Status',
    "overall_status":  "Overall Status",
    "engineer_remark": "Engineer Remark",
    "review_comment":  "Review Comment",
}

# Default columns shown in the report (subset of BUS_COLUMN_MAP keys, in order)
BUS_DEFAULT_COLS: list[str] = [
    "bus_id", "nominal_kv", "rated_ip", "rated_ik",
    "sim_ip", "sim_ik", "ip_utilization", "ik_utilization",
    "ip_status", "ik_status", "overall_status", "engineer_remark",
]


# ──────────────────────────────────────────────────────────────────────────────
# LVCB TABLE — columns produced by engines/lvcb_processor.py
# ──────────────────────────────────────────────────────────────────────────────
LVCB_COLUMN_MAP: dict[str, str] = {
    "cb_id":           "Breaker ID",
    "bus":             "Bus",
    "kv":              "kV",
    "cfactor":         "C-Factor",
    "rated_ip":        "Rated Ip (kA)",
    "rated_ib_sym":    "Rated Ib Sym (kA)",
    "rated_ib_asym":   "Rated Ib Asym (kA)",   # ← Fix #4: was missing
    "rated_ik":        'Rated I"k (kA)',
    "sim_ip":          "Sim. Ip (kA)",
    "sim_ik":          'Sim. I"k (kA)',
    "sim_ib_sym":      "Sim. Ib Sym (kA)",
    "sim_ib_asym":     "Sim. Ib Asym (kA)",
    "ip_utilization":  "Ip Util%",
    "ik_utilization":  'I"k Util%',
    "ib_sym_status":   "Ib Sym Status",
    "ib_asym_status":  "Ib Asym Status",
    "ip_status":       "Ip Status",
    "ik_status":       'I"k Status',
    "overall_status":  "Overall Status",
    "engineer_remark": "Engineer Remark",
    "review_comment":  "Review Comment",
}

LVCB_DEFAULT_COLS: list[str] = [
    "cb_id", "bus", "kv", "rated_ip", "rated_ib_sym", "rated_ib_asym",
    "rated_ik", "sim_ip", "sim_ik", "ip_utilization", "ik_utilization",
    "ip_status", "ik_status", "overall_status", "engineer_remark",
]


# ──────────────────────────────────────────────────────────────────────────────
# HVCB TABLE — identical structure to LVCB (same processor, different voltage)
# ──────────────────────────────────────────────────────────────────────────────
HVCB_COLUMN_MAP: dict[str, str] = dict(LVCB_COLUMN_MAP)   # same mapping
HVCB_DEFAULT_COLS: list[str]    = list(LVCB_DEFAULT_COLS)  # same defaults


# ──────────────────────────────────────────────────────────────────────────────
# BUS TYPE FILTER — used by summary count (Fix #5)
# Only these bus types count toward "Total" in the summary table
# ──────────────────────────────────────────────────────────────────────────────
BUS_EVALUATED_TYPES: set[str] = {"Switchgear", "Switchboard"}

# If a bus_type is in this set, it is EXCLUDED from evaluation counts
BUS_EXCLUDED_TYPES: set[str]  = {"Other"}


# ──────────────────────────────────────────────────────────────────────────────
# STATUS VALUES — used by conditional formatting in Excel + report colouring
# ──────────────────────────────────────────────────────────────────────────────
STATUS_PASS        = "PASS"
STATUS_FAIL        = "FAIL"
STATUS_CONDITIONAL = "PASS (Conditional)"
STATUS_EXCLUDED    = "EXCLUDED"

# Excel fill colours (ARGB format for openpyxl)
EXCEL_FILL_PASS        = "C6EFCE"   # green
EXCEL_FILL_FAIL        = "FFC7CE"   # red
EXCEL_FILL_CONDITIONAL = "FFEB9C"   # amber
EXCEL_FILL_HEADER      = "1E3A5F"   # dark navy
EXCEL_FILL_ROW_ODD     = "EBF2FA"   # light blue
EXCEL_FILL_ROW_EVEN    = "FFFFFF"   # white


# ──────────────────────────────────────────────────────────────────────────────
# Helper: build a filtered col_map from a mapping + list of default columns
# ──────────────────────────────────────────────────────────────────────────────
def build_col_map(
    full_map: dict[str, str],
    selected_keys: list[str] | None = None,
) -> dict[str, str]:
    """
    Return an ordered subset of *full_map* for the given *selected_keys*.
    If selected_keys is None, returns the full map.
    Only keys that exist in full_map are included.
    """
    if selected_keys is None:
        return dict(full_map)
    return {k: full_map[k] for k in selected_keys if k in full_map}


def get_default_col_config() -> dict[str, dict[str, str]]:
    """Return the default column config dict for all equipment types."""
    return {
        "bus":  build_col_map(BUS_COLUMN_MAP,  BUS_DEFAULT_COLS),
        "lvcb": build_col_map(LVCB_COLUMN_MAP, LVCB_DEFAULT_COLS),
        "hvcb": build_col_map(HVCB_COLUMN_MAP, HVCB_DEFAULT_COLS),
    }
