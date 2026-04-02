"""
generate_sample_data.py
────────────────────────
Generates realistic sample ETAP-style Short Circuit Excel files
for testing the SC Platform without real ETAP exports.

Run:
    python generate_sample_data.py

Outputs (in the current directory):
    sample_scenario_1.xlsx
    sample_scenario_2.xlsx
"""

import random
import pandas as pd
from pathlib import Path

random.seed(42)

# ─────────────────────────────────────────────────────────────────────────────
# Bus data
# ─────────────────────────────────────────────────────────────────────────────

LV_BUSES = [
    {"Bus ID": "LV-BUS-001", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 143.0,  "ip": 80.5, 'I"k': 32.1},
    {"Bus ID": "LV-BUS-002", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 110.0,  "ip": 105.2, 'I"k': 48.0},   # FAIL — Ip exceeds rated
    {"Bus ID": "LV-BUS-003", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 75.6,   "ip": 55.0, 'I"k': 24.5},
    {"Bus ID": "LV-BUS-004", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 52.5,   "ip": 30.1, 'I"k': 14.2},
    {"Bus ID": "LV-BUS-005", "Nominal kV": 0.415, "Type": "Other",
     "Rated Ip": 32.0,   "ip": 10.0, 'I"k': 5.0},      # Excluded
    {"Bus ID": "LV-BUS-006", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 143.0,  "ip": 120.3, 'I"k': 55.6},
    {"Bus ID": "LV-BUS-007", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 110.0,  "ip": 88.0, 'I"k': 42.1},
    {"Bus ID": "LV-BUS-008", "Nominal kV": 0.415, "Type": "Load",
     "Rated Ip": 75.6,   "ip": 74.9, 'I"k': 35.8},    # Borderline
]

HV_BUSES = [
    {"Bus ID": "HV-BUS-001", "Nominal kV": 11.0, "Type": "Load",
     "Rated Ip": 62.5,  "ip": 35.0, 'I"k': 13.5},
    {"Bus ID": "HV-BUS-002", "Nominal kV": 11.0, "Type": "Load",
     "Rated Ip": 62.5,  "ip": 58.0, 'I"k': 22.8},
    {"Bus ID": "HV-BUS-003", "Nominal kV": 33.0, "Type": "Load",
     "Rated Ip": 50.0,  "ip": 20.0, 'I"k': 7.5},
    {"Bus ID": "HV-BUS-004", "Nominal kV": 33.0, "Type": "Load",
     "Rated Ip": 50.0,  "ip": 52.0, 'I"k': 21.5},     # FAIL — Ip exceeds rated
    {"Bus ID": "HV-BUS-005", "Nominal kV": 132.0, "Type": "Load",
     "Rated Ip": 40.0,  "ip": 22.0, 'I"k': 8.0},
]

BUS_COLUMNS = ["Bus ID", "Nominal kV", "Type", "Rated Ip", "ip", 'I"k']


def make_bus_df(buses, noise: float = 0.0) -> pd.DataFrame:
    rows = []
    for b in buses:
        row = dict(b)
        if noise:
            row["ip"]  = round(row["ip"]  * (1 + random.uniform(-noise, noise)), 2)
            row['I"k'] = round(row['I"k'] * (1 + random.uniform(-noise, noise)), 2)
        rows.append(row)
    return pd.DataFrame(rows, columns=BUS_COLUMNS)


# ─────────────────────────────────────────────────────────────────────────────
# LVCB data
# ─────────────────────────────────────────────────────────────────────────────

LV_BREAKERS = [
    {"ID": "CB-LV-001", "kV": 0.415, "Type": "ACB",  "Cfactor": 1.0,
     "Bus": "LV-BUS-001", "Rated ip": 143.0, "Rated Ib Sym": 65.0, "Rated Ib asym": 66.3,
     'I"k': 28.0, "ip": 62.0, "Ib Sym": 27.5, "Ib asym": 28.1,
     "Idc": 5.2, "Ith": 29.0, "Standard": "IEC"},
    {"ID": "CB-LV-002", "kV": 0.415, "Type": "ACB",  "Cfactor": 1.0,
     "Bus": "LV-BUS-001", "Rated ip": 110.0, "Rated Ib Sym": 50.0, "Rated Ib asym": 51.0,
     'I"k': 48.5, "ip": 108.0, "Ib Sym": 47.0, "Ib asym": 48.2,
     "Idc": 9.0, "Ith": 50.0, "Standard": "IEC"},       # FAIL
    {"ID": "CB-LV-003", "kV": 0.415, "Type": "MCCB", "Cfactor": 1.0,
     "Bus": "LV-BUS-002", "Rated ip": 75.6, "Rated Ib Sym": 36.0, "Rated Ib asym": 36.7,
     'I"k': 20.0, "ip": 44.0, "Ib Sym": 19.8, "Ib asym": 20.1,
     "Idc": 3.1, "Ith": 20.5, "Standard": "IEC"},
    {"ID": "CB-LV-004", "kV": 0.415, "Type": "MCCB", "Cfactor": 1.0,
     "Bus": "LV-BUS-003", "Rated ip": 52.5, "Rated Ib Sym": 25.0, "Rated Ib asym": 25.5,
     'I"k': 14.0, "ip": 30.0, "Ib Sym": 13.5, "Ib asym": 13.8,
     "Idc": 2.0, "Ith": 14.2, "Standard": "IEC"},
    {"ID": "CB-LV-005", "kV": 0.415, "Type": "MCCB", "Cfactor": 1.0,
     "Bus": "LV-BUS-004", "Rated ip": 32.0, "Rated Ib Sym": 16.0, "Rated Ib asym": 16.3,
     'I"k': 15.5, "ip": 31.8, "Ib Sym": 15.0, "Ib asym": 15.3,
     "Idc": 1.8, "Ith": 15.8, "Standard": "IEC"},       # Borderline
    {"ID": "CB-LV-006", "kV": 0.415, "Type": "ACB",  "Cfactor": 1.0,
     "Bus": "LV-BUS-006", "Rated ip": 143.0, "Rated Ib Sym": 65.0, "Rated Ib asym": 66.3,
     'I"k': 55.0, "ip": 118.0, "Ib Sym": 54.0, "Ib asym": 55.2,
     "Idc": 10.5, "Ith": 56.0, "Standard": "IEC"},
]

LVCB_COLUMNS = [
    "ID", "kV", "Type", "Cfactor", "Bus",
    "Rated ip", "Rated Ib Sym", "Rated Ib asym",
    'I"k', "ip", "Ib Sym", "Ib asym",
    "Idc", "Ith", "Standard",
]


def make_lvcb_df(breakers, noise: float = 0.0) -> pd.DataFrame:
    rows = []
    for b in breakers:
        row = dict(b)
        if noise:
            for col in ('I"k', "ip", "Ib Sym", "Ib asym"):
                row[col] = round(row[col] * (1 + random.uniform(-noise, noise)), 2)
        rows.append(row)
    return pd.DataFrame(rows, columns=LVCB_COLUMNS)


# ─────────────────────────────────────────────────────────────────────────────
# HVCB data
# ─────────────────────────────────────────────────────────────────────────────

HV_BREAKERS = [
    {"ID": "CB-HV-001", "kV": 11.0, "Type": "VCB",  "Cfactor": 1.0,
     "Bus": "HV-BUS-001", "Rated ip": 62.5, "Rated Ib Sym": 25.0, "Rated Ib asym": 25.5,
     'I"k': 12.5, "ip": 28.0, "Ib Sym": 12.0, "Ib asym": 12.3,
     "Idc": 2.0, "Ith": 12.8, "Standard": "IEC"},
    {"ID": "CB-HV-002", "kV": 11.0, "Type": "VCB",  "Cfactor": 1.0,
     "Bus": "HV-BUS-002", "Rated ip": 62.5, "Rated Ib Sym": 25.0, "Rated Ib asym": 25.5,
     'I"k': 22.0, "ip": 60.0, "Ib Sym": 21.5, "Ib asym": 22.0,
     "Idc": 4.2, "Ith": 22.5, "Standard": "IEC"},       # Borderline
    {"ID": "CB-HV-003", "kV": 33.0, "Type": "SF6",  "Cfactor": 1.0,
     "Bus": "HV-BUS-003", "Rated ip": 50.0, "Rated Ib Sym": 20.0, "Rated Ib asym": 20.4,
     'I"k': 7.0,  "ip": 15.5, "Ib Sym": 6.8,  "Ib asym": 6.9,
     "Idc": 1.0, "Ith": 7.2, "Standard": "IEC"},
    {"ID": "CB-HV-004", "kV": 33.0, "Type": "SF6",  "Cfactor": 1.0,
     "Bus": "HV-BUS-004", "Rated ip": 50.0, "Rated Ib Sym": 20.0, "Rated Ib asym": 20.4,
     'I"k': 21.0, "ip": 53.0, "Ib Sym": 20.5, "Ib asym": 21.0,
     "Idc": 4.0, "Ith": 21.5, "Standard": "IEC"},       # FAIL
    {"ID": "CB-HV-005", "kV": 132.0, "Type": "SF6", "Cfactor": 1.0,
     "Bus": "HV-BUS-005", "Rated ip": 40.0, "Rated Ib Sym": 16.0, "Rated Ib asym": 16.3,
     'I"k': 7.5,  "ip": 16.5, "Ib Sym": 7.2,  "Ib asym": 7.4,
     "Idc": 1.0, "Ith": 7.8, "Standard": "IEC"},
]

HVCB_COLUMNS = LVCB_COLUMNS  # same structure


def make_hvcb_df(breakers, noise: float = 0.0) -> pd.DataFrame:
    return make_lvcb_df(breakers, noise=noise)


# ─────────────────────────────────────────────────────────────────────────────
# Write Excel files
# ─────────────────────────────────────────────────────────────────────────────

def write_scenario(filename: str, noise: float = 0.0) -> None:
    bus_df  = make_bus_df(LV_BUSES + HV_BUSES, noise=noise)
    lvcb_df = make_lvcb_df(LV_BREAKERS, noise=noise)
    hvcb_df = make_hvcb_df(HV_BREAKERS, noise=noise)

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        bus_df.to_excel(writer,  sheet_name="Bus Duty",   index=False)
        lvcb_df.to_excel(writer, sheet_name="LVCB Duty",  index=False)
        hvcb_df.to_excel(writer, sheet_name="HVCB Duty",  index=False)

    print(f"  ✅ Written: {filename}")


if __name__ == "__main__":
    print("Generating sample Short Circuit Excel files…")
    write_scenario("sample_scenario_1.xlsx", noise=0.00)   # base case
    write_scenario("sample_scenario_2.xlsx", noise=0.08)   # +/- 8% variation
    write_scenario("sample_scenario_3.xlsx", noise=0.15)   # +/- 15% variation
    print("\nDone. Upload these files to the SC Platform to test the workflow.")
