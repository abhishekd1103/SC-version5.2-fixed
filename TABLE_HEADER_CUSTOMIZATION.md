# SC Platform — Table Header Customization Guide

## How Table Column Headers Work

All table column headers in the SC Platform are defined in a single file:

```
reporting/column_config.py
```

This file is the **only** place you need to edit to rename, add, remove, or reorder
columns in any report table. The processing engines are never modified.

---

## Quick Reference

| What you want to do | Where to edit |
|---|---|
| Rename a column header | Change the VALUE (right side) in the column map |
| Add a new column | Add a new key-value pair to the column map |
| Remove a column | Delete the line from the column map |
| Reorder columns | Change the line order in the column map |
| Change default columns shown | Edit the `*_DEFAULT_COLS` list |
| Rename for one project only | Use the UI column selector (no code change) |

---

## Column Maps Explained

Each equipment type has a column map dictionary:

```python
BUS_COLUMN_MAP = {
    "bus_id":          "Bus ID",           # ← LEFT = DataFrame column name (NEVER change)
    "nominal_kv":      "Nominal kV",       # ← RIGHT = Report header label (change freely)
    "rated_ik":        'Rated I"k (kA)',   # ← Example: custom label with special characters
    "overall_status":  "Overall Status",
}
```

**Rules:**
- LEFT side (key) = internal DataFrame column name — **never rename these**
- RIGHT side (value) = what appears in the Word/Excel report — **change freely**
- Column order in the dict = column order in the report table
- `overall_status` must always be included (used for conditional formatting)
- The ID column (`bus_id` or `cb_id`) should always be first

---

## Example: Rename Column Headers

### Change "Rated Ip (kA)" to "Rated Peak Current"

In `column_config.py`, find:
```python
"rated_ip":        "Rated Ip (kA)",
```

Change to:
```python
"rated_ip":        "Rated Peak Current",
```

### Change 'Rated I"k (kA)' to "Rated Duty (kA)"

```python
"rated_ik":        'Rated I"k (kA)',
```
Change to:
```python
"rated_ik":        "Rated Duty (kA)",
```

### Change for Bus, LVCB, and HVCB tables at once

The column maps are separate per equipment type. If you want the same label
everywhere, update all three maps:

```python
# In BUS_COLUMN_MAP:
"rated_ik":        "Rated SC Capacity (kA)",

# In LVCB_COLUMN_MAP:
"rated_ik":        "Rated SC Capacity (kA)",

# In HVCB_COLUMN_MAP:
"rated_ik":        "Rated SC Capacity (kA)",
```

> **Note:** HVCB_COLUMN_MAP is initialized as a copy of LVCB_COLUMN_MAP.
> If you want different labels for HVCB vs LVCB, change HVCB_COLUMN_MAP
> to an independent dict instead of `dict(LVCB_COLUMN_MAP)`.

---

## Example: Add a New Column

Say the processing engine produces a column `ith_kA` (thermal current) and
you want it in the report.

**Step 1:** Add to the column map:
```python
BUS_COLUMN_MAP = {
    ...
    "ik_status":       'I"k Status',
    "ith_kA":          "Ith (kA)",          # ← NEW
    "overall_status":  "Overall Status",
    ...
}
```

**Step 2:** Add to defaults (optional — if you want it shown by default):
```python
BUS_DEFAULT_COLS = [
    "bus_id", "nominal_kv", "rated_ip", "rated_ik",
    "sim_ip", "sim_ik", "ith_kA",                    # ← ADDED
    "ip_utilization", "ik_utilization",
    "ip_status", "ik_status", "overall_status",
]
```

> The column `ith_kA` must exist in the processed DataFrame. If it doesn't
> exist, the column is silently skipped (no error).

---

## Example: Remove a Column

To remove "Review Comment" from Bus tables:

Delete this line from `BUS_COLUMN_MAP`:
```python
"review_comment":  "Review Comment",
```

And remove from `BUS_DEFAULT_COLS` if present:
```python
BUS_DEFAULT_COLS = [
    ..., "engineer_remark",  # ← "review_comment" removed
]
```

---

## Example: Reorder Columns

Column order in the dict = column order in the report. To move "Engineer Remark"
before "Overall Status":

```python
BUS_COLUMN_MAP = {
    "bus_id":          "Bus ID",
    "nominal_kv":      "Nominal kV",
    ...
    "engineer_remark": "Engineer Remark",    # ← Moved BEFORE status
    "overall_status":  "Overall Status",
}
```

---

## Non-Compliant Equipment Table Columns

The Observations & Findings table has its own column set, configured in
the UI report page. Available options:

| Key | What it shows |
|---|---|
| `Scenario` | Scenario name |
| `Type` | Equipment type (BUS/LVCB/HVCB) |
| `Equipment ID` | Bus ID or Breaker ID |
| `Location / Bus` | Bus name or voltage |
| `Rated` | Rated value using col_config label |
| `Simulated` | Simulated value using col_config label |
| `Utilization` | Utilization percentage |
| `Status` | FAIL or PASS (Conditional) |
| `Remark` | Engineer remark |

These are selectable in the Report Generation UI without code changes.

---

## Annexure Column Labels

Annexure tables automatically use the same labels from `column_config.py`.
If a DataFrame column name matches a key in any column map (BUS/LVCB/HVCB),
the configured label is used. Unknown columns use their raw DataFrame name.

You can also pass a custom `col_map` dict in the annexure definition:
```python
annexure = {
    "title": "Custom Analysis",
    "content_type": "table",
    "data": my_dataframe,
    "col_map": {"col_a": "My Label A", "col_b": "My Label B"},
}
```

---

## FastAPI Integration Notes

When this platform moves to SaaS (FastAPI backend), the column configuration
works via API:

```
GET /api/reports/column-options
```

Returns:
```json
{
  "bus": {"bus_id": "Bus ID", "nominal_kv": "Nominal kV", ...},
  "lvcb": {"cb_id": "Breaker ID", ...},
  "hvcb": {...},
  "bus_defaults": ["bus_id", "nominal_kv", ...],
  "lvcb_defaults": [...],
  "hvcb_defaults": [...],
  "nc_options": ["Scenario", "Type", "Equipment ID", ...],
  "nc_defaults": [...]
}
```

The frontend sends selected columns in the report generation request:
```json
POST /api/reports/{project_id}/generate
{
  "col_config": {
    "bus": {"bus_id": "Bus ID", "rated_ik": "Rated Duty (kA)", ...},
    "lvcb": {...},
    "hvcb": {...}
  },
  "nc_columns": ["Type", "Equipment ID", "Status"]
}
```

The backend passes `col_config` directly to `build_report(report_col_config=col_config)`.
No code changes needed — the same `column_config.py` serves as defaults, and the
API request can override any label per project.

---

## Complete Column Reference

### Bus Columns (from bus_processor.py)

| DataFrame Key | Default Label | Description |
|---|---|---|
| `bus_id` | Bus ID | Unique bus identifier |
| `nominal_kv` | Nominal kV | Nominal voltage |
| `voltage_class` | Class | HV / LV |
| `bus_type` | Type | Switchgear / Switchboard / Other |
| `cfactor` | C-Factor | IEC correction factor |
| `rated_ip` | Rated Ip (kA) | Rated peak current |
| `rated_ik` | Rated I"k (kA) | Rated short-circuit current |
| `sim_ip` | Sim. Ip (kA) | Simulated peak current |
| `sim_ik` | Sim. I"k (kA) | Simulated short-circuit current |
| `ip_utilization` | Ip Util% | Peak utilization percentage |
| `ik_utilization` | I"k Util% | SC utilization percentage |
| `ip_severity` | Ip Severity | OK / HIGH / CRITICAL |
| `ik_severity` | I"k Severity | OK / HIGH / CRITICAL |
| `ip_status` | Ip Status | PASS / FAIL |
| `ik_status` | I"k Status | PASS / FAIL |
| `overall_status` | Overall Status | PASS / FAIL / PASS (Conditional) / EXCLUDED |
| `engineer_remark` | Engineer Remark | Free text |
| `review_comment` | Review Comment | Free text |

### LVCB / HVCB Columns (from lvcb_processor.py)

| DataFrame Key | Default Label | Description |
|---|---|---|
| `cb_id` | Breaker ID | Circuit breaker identifier |
| `bus` | Bus | Connected bus |
| `kv` | kV | Voltage |
| `cfactor` | C-Factor | IEC correction factor |
| `rated_ip` | Rated Ip (kA) | Rated peak current |
| `rated_ib_sym` | Rated Ib Sym (kA) | Rated symmetrical breaking current |
| `rated_ib_asym` | Rated Ib Asym (kA) | Rated asymmetrical breaking current |
| `rated_ik` | Rated I"k (kA) | Rated short-circuit current |
| `sim_ip` | Sim. Ip (kA) | Simulated peak current |
| `sim_ik` | Sim. I"k (kA) | Simulated short-circuit current |
| `sim_ib_sym` | Sim. Ib Sym (kA) | Simulated symmetrical breaking |
| `sim_ib_asym` | Sim. Ib Asym (kA) | Simulated asymmetrical breaking |
| `ip_utilization` | Ip Util% | Peak utilization |
| `ik_utilization` | I"k Util% | SC utilization |
| `ib_sym_status` | Ib Sym Status | PASS / FAIL |
| `ib_asym_status` | Ib Asym Status | PASS / FAIL |
| `ip_status` | Ip Status | PASS / FAIL |
| `ik_status` | I"k Status | PASS / FAIL |
| `overall_status` | Overall Status | PASS / FAIL / PASS (Conditional) |
| `engineer_remark` | Engineer Remark | Free text |
| `review_comment` | Review Comment | Free text |
