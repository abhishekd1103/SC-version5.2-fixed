"""
utils/helpers.py — shared utilities used across UI modules.
"""
from __future__ import annotations
import io
import pandas as pd
import numpy as np
import streamlit as st


def compute_summary(df: pd.DataFrame | None) -> dict:
    if df is None or df.empty or 'overall_status' not in df.columns:
        return {"total": 0, "pass": 0, "fail": 0, "conditional": 0, "excluded": 0, "rate": 0.0}
    total    = len(df)
    pass_    = int((df.overall_status == 'PASS').sum())
    fail_    = int((df.overall_status == 'FAIL').sum())
    cond     = int(df.overall_status.str.contains('Conditional', na=False).sum())
    excl     = int((df.overall_status == 'EXCLUDED').sum())
    eval_    = total - excl
    rate     = round((pass_ + cond) / eval_ * 100, 1) if eval_ > 0 else 0.0
    return {"total": total, "pass": pass_, "fail": fail_,
            "conditional": cond, "excluded": excl, "rate": rate}


def excel_download_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    df.to_excel(buf, index=False, engine='openpyxl')
    return buf.getvalue()
