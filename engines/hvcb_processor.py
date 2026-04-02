"""
engines/hvcb_processor.py
─────────────────────────
HVCB uses identical logic to LVCB (PS Processor Section 7).
Delegates directly to lvcb_processor.
"""
from __future__ import annotations
import pandas as pd
from engines.lvcb_processor import process_lvcb, apply_forced_pass_cb

def process_hvcb(df: pd.DataFrame, enable_ib_checks: bool = False) -> pd.DataFrame:
    """Process HVCB data — identical logic to LVCB."""
    return process_lvcb(df, enable_ib_checks=enable_ib_checks)

__all__ = ['process_hvcb', 'apply_forced_pass_cb']
