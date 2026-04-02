# ⚡ SC Platform — Short Circuit Study Processing & Reporting Tool

A **Streamlit-based prototype** for Short Circuit (SC) study processing,
engineering review, scenario comparison, and automated DOCX report generation.

Designed with a **modular, SaaS-ready architecture** so processing engines can
be migrated directly to a FastAPI backend without modification.

---

## Table of Contents

1. [Project Structure](#project-structure)
2. [Quick Start](#quick-start)
3. [Feature Overview](#feature-overview)
4. [Processing Logic Reference](#processing-logic-reference)
5. [Input File Format](#input-file-format)
6. [Workflow Guide](#workflow-guide)
7. [SaaS Migration Notes](#saas-migration-notes)
8. [Dependencies](#dependencies)

---

## Project Structure

```
sc_platform/
│
├── app.py                        # Streamlit entry point, navigation, session state
│
├── engines/                      # ◀ Pure processing engines — reusable in FastAPI
│   ├── __init__.py
│   ├── bus_processor.py          # Bus duty evaluation (LV + HV logic, Section 1–3)
│   ├── lvcb_processor.py         # LVCB duty evaluation (Section 4)
│   ├── hvcb_processor.py         # HVCB duty evaluation (Section 7, delegates to LVCB)
│   └── scenario_processor.py     # Multi-scenario comparison engine (Section 8–12)
│
├── reporting/
│   ├── __init__.py
│   ├── report_builder.py         # Programmatic DOCX builder (python-docx)
│   └── template_handler.py       # Jinja2 DOCX template handler (docxtpl, optional)
│
├── ui/
│   ├── __init__.py
│   ├── upload_page.py            # Upload, parse, process
│   ├── preview_page.py           # Review, filter, edit, forced-pass override
│   ├── scenario_page.py          # Multi-scenario comparison & worst-case detection
│   └── report_page.py            # Report configuration & download
│
├── utils/
│   ├── __init__.py
│   ├── file_parser.py            # Excel ingestion & sheet auto-detection
│   └── helpers.py                # Shared formatting, styling, metrics utilities
│
├── generate_sample_data.py       # Sample ETAP-style Excel generator (for testing)
└── requirements.txt
```

---

## Quick Start

### 1. Create a virtual environment

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
```

### 2. Install dependencies

```bash
pip install -r requirements.txt
```

> **Optional:** Enable Jinja2-based DOCX template population:
> ```bash
> pip install docxtpl
> ```

### 3. Generate sample test data

```bash
python generate_sample_data.py
```

This creates three scenario Excel files:

| File                   | Description                    |
|------------------------|--------------------------------|
| `sample_scenario_1.xlsx` | Base case — known failures   |
| `sample_scenario_2.xlsx` | ±8 % current variation       |
| `sample_scenario_3.xlsx` | ±15 % current variation      |

### 4. Launch the application

```bash
streamlit run app.py
```

Open **http://localhost:8501** in your browser.

---

## Feature Overview

### Processing Mode Toggle (Sidebar)

| Mode | Description |
|------|-------------|
| **Sequential Scenario Mode** | Process each scenario independently; report results sequentially |
| **Scenario Comparison Mode** | Cross-scenario comparison; worst-case detection; comparison tables |

### Pages

| Page | Key Features |
|------|-------------|
| **Upload** | Upload Excel files (1–5 scenarios), auto-detect sheets, project metadata, run processing |
| **Preview & Edit** | Filter/sort results, utilization % colour coding, forced-pass override, remarks |
| **Scenario Comparison** | Parameter selection, wide comparison tables, worst-case flagging |
| **Report** | DOCX report generation, custom annexures, template mode, download |

### Optional Ib Checks (Sidebar)

Enable **Ib Sym / Ib Asym** checks globally via the sidebar toggle.

---

## Processing Logic Reference

### Bus Evaluation (Sections 1–3)

**Voltage classification:**
- Nominal kV < 1 kV → LV Bus
- Nominal kV ≥ 1 kV → HV Bus

**LV Bus — Rated I"k mapping (Rated Ip → Rated I"k):**

| Rated Ip (kA) | Rated I"k (kA) |
|---------------|----------------|
| 143           | 65             |
| 110           | 50             |
| 105           | 50             |
| 75.6          | 36             |
| 52.5          | 25             |
| 32            | 16             |
| 20            | 10             |
| 10            | 5              |

**HV Bus:** Rated I"k = Rated Ip / 2.5

**Evaluation:**
- Simulated Ip ≤ Rated Ip → PASS
- Simulated I"k ≤ Rated I"k → PASS
- Type = "Other" → EXCLUDED from evaluation

### Severity Index

| Utilization (%) | Severity |
|-----------------|----------|
| < 70 %          | Safe     |
| 90–99 %         | Warning  |
| > 99 %          | Critical |

### LVCB / HVCB Evaluation (Sections 4, 7)

- Rated I"k = Rated Ib Sym
- Rated Ip = Rated ip
- Evaluates Ip and I"k (plus optional Ib Sym / Ib Asym)
- Calculates utilization % for both

### Forced Pass / Conditional Pass (Section 5)

Override a FAIL result from the **Preview & Edit** page:
- Select one or more equipment IDs
- Enter engineering justification
- Status becomes `PASS (Conditional)`
- Remark is stored and included in the report

### Scenario Comparison (Sections 8–12)

- Supports up to 5 scenarios
- Matches equipment by Bus ID / Breaker ID
- Missing equipment shown as `OFF`
- Worst-case = max simulated value across all scenarios
- Worst-case evaluated against rated value

---

## Input File Format

Each scenario requires a single Excel file with **three sheets**:

### Bus Result Sheet

| Column | Description |
|--------|-------------|
| `Bus ID` | Bus identifier |
| `Nominal kV` | Bus voltage |
| `Type` | Bus type (use `Other` to exclude) |
| `Rated Ip` | Rated peak current (kA) |
| `ip` | Simulated peak current (kA) |
| `I"k` | Simulated symmetrical current (kA) |

### LVCB / HVCB Result Sheet

| Column | Description |
|--------|-------------|
| `ID` | Breaker identifier |
| `kV` | Voltage level |
| `Type` | Breaker type |
| `Bus` | Connected bus name |
| `Rated ip` | Rated peak current (kA) |
| `Rated Ib Sym` | Rated symmetrical current (kA) |
| `Rated Ib asym` | Rated asymmetrical current (kA) |
| `I"k` | Simulated initial fault current (kA) |
| `ip` | Simulated peak current (kA) |
| `Ib Sym` | Simulated symmetrical breaking current |
| `Ib asym` | Simulated asymmetrical breaking current |

### Sheet Auto-Detection

The file parser auto-detects which sheet contains Bus / LVCB / HVCB data using:
1. Sheet name keyword matching (`bus`, `lvcb`, `hvcb`, `breaker`, etc.)
2. Column indicator scoring
3. Positional fallback for 3-sheet files

---

## Workflow Guide

### Single Scenario

1. **Upload** → Upload one Excel file → Run Processing
2. **Preview** → Review results, apply forced-pass overrides
3. **Report** → Generate and download DOCX

### Multi-Scenario Comparison

1. **Upload** → Set "Number of scenarios" to 2–5 → Upload one file per scenario → Run Processing
2. **Sidebar** → Switch to **Scenario Comparison Mode**
3. **Scenario Comparison** → Select comparison parameters → Review worst-case table
4. **Preview** → Review and override per-scenario if needed
5. **Report** → Generate comparison report with all scenarios

### Using the DOCX Template

1. Upload `SC_Study_Report_Template.docx` on the **Upload** page
2. Install `docxtpl`: `pip install docxtpl`
3. On the **Report** page, enable "Use uploaded DOCX template (Jinja2 mode)"

---

## SaaS Migration Notes

The `engines/` package is designed as a **pure Python/pandas API** with no
Streamlit dependencies. To migrate to FastAPI:

```python
# FastAPI example
from fastapi import APIRouter, UploadFile
from engines.bus_processor  import process_bus
from engines.lvcb_processor import process_lvcb
from engines.hvcb_processor import process_hvcb
from utils.file_parser      import parse_scenario_file

router = APIRouter()

@router.post("/process/scenario")
async def process_scenario(file: UploadFile):
    raw      = parse_scenario_file(await file.read(), file.filename)
    bus_df   = process_bus(raw["bus"])
    lvcb_df  = process_lvcb(raw["lvcb"])
    hvcb_df  = process_hvcb(raw["hvcb"])
    return {
        "bus":  bus_df.to_dict(orient="records"),
        "lvcb": lvcb_df.to_dict(orient="records"),
        "hvcb": hvcb_df.to_dict(orient="records"),
    }
```

The `reporting/report_builder.py` module is similarly independent — wrap it in
a background task that writes to blob storage and returns a pre-signed URL.

---

## Dependencies

| Package | Version | Purpose |
|---------|---------|---------|
| `streamlit` | ≥ 1.32 | UI framework |
| `pandas` | ≥ 2.0 | Data processing |
| `numpy` | ≥ 1.24 | Numerical operations |
| `openpyxl` | ≥ 3.1 | Excel read/write |
| `python-docx` | ≥ 1.1 | DOCX report generation |
| `xlrd` | ≥ 2.0 | Legacy XLS support |
| `docxtpl` | ≥ 0.17 | *(Optional)* Jinja2 DOCX templates |

---

*SC Platform — Prototype v1.0*  
*Architecture: Streamlit prototype → FastAPI SaaS*
