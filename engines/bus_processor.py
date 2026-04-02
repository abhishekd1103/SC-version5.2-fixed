"""
engines/bus_processor.py
────────────────────────
Bus Duty Evaluation Engine for actual ETAP SC exports.

ETAP Bus Export Columns (after stripping spaces):
  ID, Nominal kV, Type, Cfactor, Rated ip, I"k, ip, Ik, Standard

Evaluation Logic (PS Processor Sections 1-3):
  - Nominal kV < 1   → LV Bus  → Rated I"k via discrete lookup table
  - Nominal kV >= 1  → HV Bus  → Rated I"k = Rated ip / 2.5
  - Type = 'Other'   → EXCLUDED (equipment/load terminals, NaN rated_ip)
  - Type = 'Switchgear' | 'Switchboard' → EVALUATED

Public API
----------
process_bus(df, enable_ib_checks=False) -> pd.DataFrame
apply_forced_pass(df, bus_id_col, bus_ids, remark) -> pd.DataFrame
"""

from __future__ import annotations
import pandas as pd
import numpy as np

# LV lookup: Rated Ip (kA) → Rated I"k (kA)
LV_IP_TO_IK: list[tuple[float, float]] = [
    (143.0, 65.0),
    (110.0, 50.0),
    (105.0, 50.0),
    ( 75.6, 36.0),
    ( 52.5, 25.0),
    ( 32.0, 16.0),
    ( 20.0, 10.0),
    ( 10.0,  5.0),
]

SEVER_WARNING  = 90.0
SEVER_CRITICAL = 99.0


def _lv_rated_ik(rated_ip: float) -> float | None:
    """Return Rated I"k from lookup; picks nearest-above Rated Ip entry."""
    for ip_thresh, ik_val in sorted(LV_IP_TO_IK, key=lambda x: x[0], reverse=True):
        if rated_ip >= ip_thresh * 0.98:
            return ik_val
    # Below lowest entry — use smallest entry
    if LV_IP_TO_IK:
        return min(LV_IP_TO_IK, key=lambda x: x[0])[1]
    return None


def _hv_rated_ik(rated_ip: float) -> float:
    return rated_ip / 2.5


def _severity(util: float | None) -> str:
    if util is None or np.isnan(float(util)):
        return '—'
    if util > SEVER_CRITICAL:
        return 'Critical'
    if util > SEVER_WARNING:
        return 'Warning'
    return 'Safe'


def _util(sim: float, rated: float) -> float:
    if rated == 0 or np.isnan(rated):
        return 999.0
    return round(sim / rated * 100, 2)


def process_bus(df: pd.DataFrame, enable_ib_checks: bool = False) -> pd.DataFrame:
    """
    Process raw ETAP Bus SC results.

    Expects columns (after stripping spaces):
        ID, Nominal kV, Type, Cfactor, Rated ip, I"k, ip, Ik, Standard

    Returns enriched DataFrame with evaluation columns.
    """
    df = df.copy()

    # ── Rename to canonical names ─────────────────────────────────────────────
    rename = {
        'ID':         'bus_id',
        'Nominal kV': 'nominal_kv',
        'Type':       'bus_type',
        'Cfactor':    'cfactor',
        'Rated ip':   'rated_ip',
        'I"k':        'sim_ik',
        'ip':         'sim_ip',
        'Ik':         'sim_ik_steady',
        'Standard':   'standard',
    }
    df = df.rename(columns={k: v for k, v in rename.items() if k in df.columns})

    # ── Ensure required columns exist ─────────────────────────────────────────
    for col in ('bus_id', 'nominal_kv'):
        if col not in df.columns:
            raise ValueError(f"Bus data missing required column: '{col}'. Available: {list(df.columns)}")

    # ── Coerce numeric ────────────────────────────────────────────────────────
    for c in ('nominal_kv', 'rated_ip', 'sim_ik', 'sim_ip'):
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors='coerce')

    # ── Voltage classification ────────────────────────────────────────────────
    df['voltage_class'] = np.where(df['nominal_kv'] < 1.0, 'LV', 'HV')

    # ── Exclusion: Type='Other' or no Rated ip ────────────────────────────────
    if 'bus_type' in df.columns:
        df['_excluded'] = (
            df['bus_type'].str.strip().str.lower() == 'other'
        ) | df['rated_ip'].isna()
    else:
        df['_excluded'] = df['rated_ip'].isna()

    # ── Derive Rated I"k ──────────────────────────────────────────────────────
    def _get_rated_ik(row):
        if row['_excluded'] or pd.isna(row.get('rated_ip')):
            return np.nan
        rip = float(row['rated_ip'])
        if row['voltage_class'] == 'LV':
            v = _lv_rated_ik(rip)
            return v if v is not None else np.nan
        else:
            return _hv_rated_ik(rip)

    df['rated_ik'] = df.apply(_get_rated_ik, axis=1)

    # ── Evaluate each row ─────────────────────────────────────────────────────
    def _eval_row(row):
        if row['_excluded']:
            return pd.Series({
                'ip_status': 'EXCLUDED', 'ik_status': 'EXCLUDED',
                'ip_utilization': np.nan, 'ik_utilization': np.nan,
                'ip_severity': '—', 'ik_severity': '—',
                'overall_status': 'EXCLUDED',
                'engineer_remark': '', 'review_comment': '', 'forced_pass': False,
            })

        sim_ip  = row.get('sim_ip',  np.nan)
        sim_ik  = row.get('sim_ik',  np.nan)
        rat_ip  = row.get('rated_ip', np.nan)
        rat_ik  = row.get('rated_ik', np.nan)

        # IP check
        if pd.notna(sim_ip) and pd.notna(rat_ip) and rat_ip > 0:
            ip_pass = 'PASS' if sim_ip <= rat_ip else 'FAIL'
            ip_util = _util(sim_ip, rat_ip)
        else:
            ip_pass, ip_util = 'N/A', np.nan

        # I"k check
        if pd.notna(sim_ik) and pd.notna(rat_ik) and rat_ik > 0:
            ik_pass = 'PASS' if sim_ik <= rat_ik else 'FAIL'
            ik_util = _util(sim_ik, rat_ik)
        else:
            ik_pass, ik_util = 'N/A', np.nan

        checks = [s for s in (ip_pass, ik_pass) if s not in ('N/A',)]
        overall = 'PASS' if all(s == 'PASS' for s in checks) else ('FAIL' if checks else 'N/A')

        return pd.Series({
            'ip_status':       ip_pass,
            'ik_status':       ik_pass,
            'ip_utilization':  ip_util,
            'ik_utilization':  ik_util,
            'ip_severity':     _severity(ip_util),
            'ik_severity':     _severity(ik_util),
            'overall_status':  overall,
            'engineer_remark': '',
            'review_comment':  '',
            'forced_pass':     False,
        })

    eval_cols = df.apply(_eval_row, axis=1)
    df = pd.concat([df, eval_cols], axis=1)

    # ── Top-10 highest fault buses (by sim_ik, excluding 'Other') ────────────
    valid = df[~df['_excluded'] & df['sim_ik'].notna()]
    top10_idx = valid.nlargest(min(10, len(valid)), 'sim_ik').index
    df['top10_fault_bus'] = df.index.isin(top10_idx)

    df = df.drop(columns=['_excluded'])
    return df


def apply_forced_pass(df, bus_id_col, bus_ids, remark):
    df = df.copy()
    mask = df[bus_id_col].isin(bus_ids)
    df.loc[mask, 'overall_status']  = 'PASS (Conditional)'
    df.loc[mask, 'forced_pass']     = True
    df.loc[mask, 'engineer_remark'] = remark
    return df
