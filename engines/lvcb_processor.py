"""
engines/lvcb_processor.py
─────────────────────────
LVCB/HVCB Duty Evaluation Engine for actual ETAP SC exports.

ETAP CB Export Columns (after stripping spaces):
  ID, kV, Type, Cfactor, Bus, Rated ip, Rated Ib Sym, Rated Ib asym,
  I"k, ip, Ib Sym, Ib asym, Idc, Ith, Thermal Energy, Standard

Evaluation Logic (PS Processor Sections 4, 7):
  - Rated I"k  = Rated Ib Sym
  - Rated Ip   = Rated ip
  - PASS if Sim I"k <= Rated I"k AND Sim ip <= Rated ip
  - Optional: Sim Ib Sym vs Rated Ib Sym, Sim Ib Asym vs Rated Ib Asym

Public API
----------
process_lvcb(df, enable_ib_checks=False) -> pd.DataFrame
apply_forced_pass_cb(df, cb_id_col, cb_ids, remark) -> pd.DataFrame
"""

from __future__ import annotations
import pandas as pd
import numpy as np

SEVER_WARNING  = 90.0
SEVER_CRITICAL = 99.0


def _severity(util):
    if util is None or (isinstance(util, float) and np.isnan(util)):
        return '—'
    u = float(util)
    if u > SEVER_CRITICAL:
        return 'Critical'
    if u > SEVER_WARNING:
        return 'Warning'
    return 'Safe'


def _util(sim, rated):
    try:
        s, r = float(sim), float(rated)
        if r == 0 or np.isnan(r):
            return 999.0
        return round(s / r * 100, 2)
    except Exception:
        return np.nan


def process_lvcb(df: pd.DataFrame, enable_ib_checks: bool = False) -> pd.DataFrame:
    """
    Process raw ETAP LVCB or HVCB SC results.

    Expects columns (after stripping spaces):
        ID, kV, Type, Cfactor, Bus, Rated ip, Rated Ib Sym, Rated Ib asym,
        I"k, ip, Ib Sym, Ib asym, Idc, Ith, Thermal Energy

    Returns enriched DataFrame.
    """
    df = df.copy()

    # ── Rename to canonical names ─────────────────────────────────────────────
    rename = {
        'ID':             'cb_id',
        'kV':             'kv',
        'Type':           'cb_type',
        'Cfactor':        'cfactor',
        'Bus':            'bus',
        'Rated ip':       'rated_ip',
        'Rated Ib Sym':   'rated_ib_sym',
        'Rated Ib asym':  'rated_ib_asym',
        'I"k':            'sim_ik',
        'ip':             'sim_ip',
        'Ib Sym':         'sim_ib_sym',
        'Ib asym':        'sim_ib_asym',
        'Idc':            'sim_idc',
        'Ith':            'sim_ith',
        'Thermal Energy': 'thermal_energy',
        'Standard':       'standard',
    }
    df = df.rename(columns={k: v for k, v in rename.items() if k in df.columns})

    # ── Validate ──────────────────────────────────────────────────────────────
    if 'cb_id' not in df.columns:
        raise ValueError(f"CB data missing 'ID' column. Found: {list(df.columns)}")
    if 'rated_ib_sym' not in df.columns:
        raise ValueError(f"CB data missing 'Rated Ib Sym' column. Found: {list(df.columns)}")

    # ── Coerce numeric ────────────────────────────────────────────────────────
    for c in ('kv', 'rated_ip', 'rated_ib_sym', 'rated_ib_asym',
              'sim_ik', 'sim_ip', 'sim_ib_sym', 'sim_ib_asym'):
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors='coerce')

    # ── Derived: Rated I"k = Rated Ib Sym ────────────────────────────────────
    df['rated_ik'] = df['rated_ib_sym']

    # ── Evaluate each row ─────────────────────────────────────────────────────
    def _eval_row(row):
        sim_ik  = row.get('sim_ik',  np.nan)
        sim_ip  = row.get('sim_ip',  np.nan)
        rat_ik  = row.get('rated_ik', np.nan)
        rat_ip  = row.get('rated_ip', np.nan)

        # I"k check
        if pd.notna(sim_ik) and pd.notna(rat_ik) and float(rat_ik) > 0:
            ik_pass = 'PASS' if float(sim_ik) <= float(rat_ik) else 'FAIL'
            ik_util = _util(sim_ik, rat_ik)
        else:
            ik_pass, ik_util = 'N/A', np.nan

        # Ip check
        if pd.notna(sim_ip) and pd.notna(rat_ip) and float(rat_ip) > 0:
            ip_pass = 'PASS' if float(sim_ip) <= float(rat_ip) else 'FAIL'
            ip_util = _util(sim_ip, rat_ip)
        else:
            ip_pass, ip_util = 'N/A', np.nan

        checks = [s for s in (ik_pass, ip_pass) if s != 'N/A']

        # Optional Ib checks
        ib_sym_pass, ib_asym_pass = 'N/A', 'N/A'
        if enable_ib_checks:
            s_ib_sym  = row.get('sim_ib_sym',  np.nan)
            r_ib_sym  = row.get('rated_ib_sym', np.nan)
            s_ib_asym = row.get('sim_ib_asym', np.nan)
            r_ib_asym = row.get('rated_ib_asym', np.nan)

            if pd.notna(s_ib_sym) and pd.notna(r_ib_sym) and float(r_ib_sym) > 0:
                ib_sym_pass = 'PASS' if float(s_ib_sym) <= float(r_ib_sym) else 'FAIL'
                checks.append(ib_sym_pass)
            if pd.notna(s_ib_asym) and pd.notna(r_ib_asym) and float(r_ib_asym) > 0:
                ib_asym_pass = 'PASS' if float(s_ib_asym) <= float(r_ib_asym) else 'FAIL'
                checks.append(ib_asym_pass)

        overall = 'PASS' if all(s == 'PASS' for s in checks) else ('FAIL' if checks else 'N/A')

        return pd.Series({
            'ik_status':       ik_pass,
            'ip_status':       ip_pass,
            'ib_sym_status':   ib_sym_pass,
            'ib_asym_status':  ib_asym_pass,
            'ik_utilization':  ik_util,
            'ip_utilization':  ip_util,
            'ik_severity':     _severity(ik_util),
            'ip_severity':     _severity(ip_util),
            'overall_status':  overall,
            'engineer_remark': '',
            'review_comment':  '',
            'forced_pass':     False,
        })

    eval_cols = df.apply(_eval_row, axis=1)
    df = pd.concat([df, eval_cols], axis=1)

    if 'bus' not in df.columns:
        df['bus'] = 'Unknown'

    return df


def apply_forced_pass_cb(df, cb_id_col, cb_ids, remark):
    df = df.copy()
    mask = df[cb_id_col].isin(cb_ids)
    df.loc[mask, 'overall_status']  = 'PASS (Conditional)'
    df.loc[mask, 'forced_pass']     = True
    df.loc[mask, 'engineer_remark'] = remark
    return df
