# SC Platform — Developer Guide

## Overview

This guide explains how to configure column mappings, rename report headers,
add new data fields, and customise the Excel and DOCX output — without
touching any processing logic.

---

## Column Mapping System

All column configuration lives in **one file**:

```
reporting/column_config.py
```

Every other module reads from here. You never need to touch `report_builder.py`,
`excel_export.py`, or the UI to change what appears in reports.

---

## File Structure

```
sc_platform/
├── reporting/
│   ├── column_config.py       ← CHANGE THIS to rename/add/remove columns
│   ├── report_builder.py      ← reads column_config.py; do not touch
│   └── template_handler.py
├── utils/
│   ├── excel_export.py        ← reads column_config.py; do not touch
│   └── file_parser.py
├── engines/                   ← NEVER modify (processing logic)
│   ├── bus_processor.py
│   ├── lvcb_processor.py
│   ├── hvcb_processor.py
│   └── scenario_processor.py
└── ui/                        ← reads column_config.py for UI dropdowns
```

---

## How to Rename a Column Header

Open `reporting/column_config.py` and find the relevant mapping dict.

**Example: Rename "Rated I"k (kA)" to "Rated Duty (kA)"**

In `BUS_COLUMN_MAP`:
```python
# Before
"rated_ik": 'Rated I"k (kA)',

# After
"rated_ik": 'Rated Duty (kA)',
```

The LEFT side (key) is the internal DataFrame column — never change this.
The RIGHT side (value) is the text that appears in the report and Excel.

---

## How to Add a New Column

1. Confirm the column exists in the processed DataFrame
   (run `df.columns.tolist()` after processing)

2. Add it to the relevant mapping in `column_config.py`:

```python
# In LVCB_COLUMN_MAP
"sim_ith": "Sim. Ith (kA)",   # add this line
```

3. Add it to the default columns list if you want it shown by default:

```python
# In LVCB_DEFAULT_COLS
LVCB_DEFAULT_COLS: list[str] = [
    ...,
    "sim_ith",   # add here
]
```

That's it. No other files need changing.

---

## How to Remove a Column

Simply delete the line from the mapping dict and the default list.
The column will silently disappear from all tables and Excel sheets.

---

## Column Mapping Reference

### BUS_COLUMN_MAP (Bus results)

| Key (DataFrame column) | Default Label              | Notes                  |
|------------------------|---------------------------|------------------------|
| `bus_id`               | Bus ID                    | Always first           |
| `nominal_kv`           | Nominal kV                |                        |
| `voltage_class`        | Class                     | LV / HV               |
| `bus_type`             | Type                      | Switchgear / Other     |
| `cfactor`              | C-Factor                  |                        |
| `rated_ip`             | Rated Ip (kA)             |                        |
| `rated_ik`             | Rated I"k (kA)            |                        |
| `sim_ip`               | Sim. Ip (kA)              |                        |
| `sim_ik`               | Sim. I"k (kA)             |                        |
| `ip_utilization`       | Ip Util%                  |                        |
| `ik_utilization`       | I"k Util%                 |                        |
| `ip_severity`          | Ip Severity               | Safe / Warning / Critical |
| `ik_severity`          | I"k Severity              |                        |
| `ip_status`            | Ip Status                 | PASS / FAIL            |
| `ik_status`            | I"k Status                |                        |
| `overall_status`       | Overall Status            | Always include this    |
| `engineer_remark`      | Engineer Remark           |                        |

### LVCB_COLUMN_MAP / HVCB_COLUMN_MAP (Circuit breaker results)

| Key                    | Default Label              | Notes                  |
|------------------------|---------------------------|------------------------|
| `cb_id`                | Breaker ID                | Always first           |
| `bus`                  | Bus                       |                        |
| `kv`                   | kV                        |                        |
| `rated_ip`             | Rated Ip (kA)             |                        |
| `rated_ib_sym`         | Rated Ib Sym (kA)         |                        |
| `rated_ib_asym`        | Rated Ib Asym (kA)        | Fix #4 — was missing   |
| `rated_ik`             | Rated I"k (kA)            | = Rated Ib Sym         |
| `sim_ip`               | Sim. Ip (kA)              |                        |
| `sim_ik`               | Sim. I"k (kA)             |                        |
| `sim_ib_sym`           | Sim. Ib Sym (kA)          |                        |
| `sim_ib_asym`          | Sim. Ib Asym (kA)         |                        |
| `ip_utilization`       | Ip Util%                  |                        |
| `ik_utilization`       | I"k Util%                 |                        |
| `ib_sym_status`        | Ib Sym Status             |                        |
| `ib_asym_status`       | Ib Asym Status            |                        |
| `ip_status`            | Ip Status                 |                        |
| `ik_status`            | I"k Status                |                        |
| `overall_status`       | Overall Status            | Always include this    |
| `engineer_remark`      | Engineer Remark           |                        |

---

## Bus Count Logic (Summary Table)

The summary table counts only **Switchgear** and **Switchboard** bus types.
"Other" types (equipment terminals, load terminals) are excluded.

This is configured in `column_config.py`:

```python
BUS_EVALUATED_TYPES: set[str] = {"Switchgear", "Switchboard"}
BUS_EXCLUDED_TYPES:  set[str] = {"Other"}
```

To add a new bus type to the evaluated set:
```python
BUS_EVALUATED_TYPES: set[str] = {"Switchgear", "Switchboard", "MDB"}
```

---

## Validation Equation

The summary enforces:

```
Total (Evaluated) = Pass + Fail + Conditional Pass
```

This is validated in `_summary_table()` with an assertion.
Any mismatch will raise an error during report generation.

---

## Excel Formatting

Excel formatting is in `utils/excel_export.py`.

Colour codes are defined in `column_config.py`:

```python
EXCEL_FILL_PASS        = "C6EFCE"   # green
EXCEL_FILL_FAIL        = "FFC7CE"   # red
EXCEL_FILL_CONDITIONAL = "FFEB9C"   # amber
EXCEL_FILL_HEADER      = "1E3A5F"   # dark navy
```

To change colours, edit these values (use ARGB hex without #).

---

## Adding a Completely New Field

If you need to expose a new column from the processing engine:

1. Confirm the column is added to the engine's output DataFrame
2. Add an entry to the relevant `*_COLUMN_MAP` in `column_config.py`
3. Add it to the relevant `*_DEFAULT_COLS` list
4. Optionally add it to `_CENTRE_COLS` in `excel_export.py` for centre-alignment

No other changes are needed.

---

## Running the Application

```bash
# Install dependencies
pip install -r requirements.txt

# Launch
streamlit run app.py
```

Open http://localhost:8501
