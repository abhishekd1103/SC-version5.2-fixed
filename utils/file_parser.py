"""
utils/file_parser.py
────────────────────
ETAP Excel file ingestion for actual ETAP exports.

ETAP exports each equipment type (Bus / LVCB / HVCB) as a SEPARATE Excel
file with ONE sheet named 'Short Circuit Duty Analyzer'.

Public API
----------
parse_etap_file(file_bytes) -> pd.DataFrame
detect_file_type(df) -> str   ('bus' | 'lvcb' | 'hvcb' | 'unknown')
validate_dataframe(df, required_cols, name) -> list[str]
"""

from __future__ import annotations
import io
import pandas as pd
import numpy as np
from typing import BinaryIO

def parse_etap_file(
    file_bytes: bytes | BinaryIO,
    filename: str = "upload.xlsx",
) -> pd.DataFrame:
    """
    Parse a single ETAP Short Circuit Excel export.
    - Strips trailing/leading spaces from all column names
    - Replaces string sentinels ('-', '') with NaN
    - Coerces numeric columns
    - Drops all-empty rows
    """
    if isinstance(file_bytes, bytes):
        file_bytes = io.BytesIO(file_bytes)

    df = pd.read_excel(file_bytes, sheet_name=0, header=0)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.replace({'-': np.nan, '': np.nan, ' ': np.nan, 'N/A': np.nan})

    NUMERIC_COLS = [
        'Nominal kV', 'kV', 'Cfactor', 'Rated ip',
        'Rated Ib Sym', 'Rated Ib asym',
        'I"k', 'ip', 'Ib Sym', 'Ib asym',
        'Idc', 'Ith', 'Thermal Energy', 'Ik',
    ]
    for col in NUMERIC_COLS:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors='coerce')

    df = df.dropna(how='all').reset_index(drop=True)
    return df


def detect_file_type(df: pd.DataFrame) -> str:
    """Identify 'bus' | 'lvcb' | 'hvcb' | 'unknown' from column structure."""
    cols = set(df.columns)
    if 'Nominal kV' in cols:
        return 'bus'
    if 'Bus' in cols and 'kV' in cols and 'Rated Ib Sym' in cols:
        try:
            max_kv = pd.to_numeric(df['kV'], errors='coerce').max()
            if max_kv is not None and not np.isnan(float(max_kv)):
                return 'lvcb' if float(max_kv) < 1.5 else 'hvcb'
        except Exception:
            pass
    return 'unknown'


def validate_dataframe(
    df, required_cols: list, name: str = "DataFrame"
) -> list:
    errors = []
    if df is None or (hasattr(df, 'empty') and df.empty):
        errors.append(f"{name}: No data found.")
        return errors
    missing = [c for c in required_cols if c not in df.columns]
    if missing:
        errors.append(f"{name}: Missing columns {missing}. Found: {list(df.columns)[:8]}")
    return errors
