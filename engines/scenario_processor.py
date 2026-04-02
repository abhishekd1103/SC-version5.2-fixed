"""
engines/scenario_processor.py
──────────────────────────────
Multi-Scenario Comparison Engine (Sections 8–12).
Supports up to 5 scenarios.  Missing equipment → status = 'OFF'.

Public API
----------
compare_scenarios(processed_scenarios, equipment_type, id_col, compare_params) -> pd.DataFrame
summary_table(processed_scenarios, equipment_type) -> pd.DataFrame
get_failed_devices(processed_scenarios, equipment_type, id_col) -> pd.DataFrame
"""

from __future__ import annotations
import pandas as pd
import numpy as np

MAX_SCENARIOS = 5

_PARAM_LABELS = {
    'sim_ik':          'I"k (kA)',
    'sim_ip':          'Ip (kA)',
    'sim_ib_sym':      'Ib Sym (kA)',
    'sim_ib_asym':     'Ib Asym (kA)',
    'ik_utilization':  'I"k Util%',
    'ip_utilization':  'Ip Util%',
}

_RATED_FOR = {
    'sim_ik':     'rated_ik',
    'sim_ip':     'rated_ip',
    'sim_ib_sym': 'rated_ib_sym',
    'sim_ib_asym':'rated_ib_asym',
}


def compare_scenarios(
    processed_scenarios: dict,
    equipment_type: str,
    id_col: str,
    compare_params: list | None = None,
) -> pd.DataFrame:
    """
    Build a wide comparison table across all scenarios.

    Returns DataFrame with columns:
      [id_col, rated_col(s), S1_param, S2_param, ..., worst_val, worst_scenario, worst_status]
    """
    if compare_params is None:
        compare_params = ['sim_ik', 'sim_ip']

    scenario_names = list(processed_scenarios.keys())[:MAX_SCENARIOS]

    # Collect all equipment IDs across all scenarios
    all_ids: set = set()
    for s_name in scenario_names:
        df_s = processed_scenarios[s_name].get(equipment_type, pd.DataFrame())
        if not df_s.empty and id_col in df_s.columns:
            all_ids.update(df_s[id_col].dropna().astype(str).tolist())

    if not all_ids:
        return pd.DataFrame()

    rows = []
    for eq_id in sorted(all_ids):
        row: dict = {id_col: eq_id}

        # Get rated values from first scenario that has this equipment
        for s_name in scenario_names:
            df_s = processed_scenarios[s_name].get(equipment_type, pd.DataFrame())
            if df_s.empty or id_col not in df_s.columns:
                continue
            match = df_s[df_s[id_col].astype(str) == eq_id]
            if not match.empty:
                for param in compare_params:
                    rc = _RATED_FOR.get(param)
                    if rc and rc in match.columns:
                        v = match.iloc[0][rc]
                        if pd.notna(v):
                            row[f'Rated {_PARAM_LABELS.get(param, param)}'] = round(float(v), 3)
                break

        # Per-scenario values
        numeric_vals: dict[str, dict[str, float]] = {p: {} for p in compare_params}

        for s_name in scenario_names:
            df_s = processed_scenarios[s_name].get(equipment_type, pd.DataFrame())
            if df_s.empty or id_col not in df_s.columns:
                for param in compare_params:
                    col_name = f"{s_name} — {_PARAM_LABELS.get(param, param)}"
                    row[col_name] = 'OFF'
                continue

            match = df_s[df_s[id_col].astype(str) == eq_id]
            if match.empty:
                for param in compare_params:
                    col_name = f"{s_name} — {_PARAM_LABELS.get(param, param)}"
                    row[col_name] = 'OFF'
            else:
                for param in compare_params:
                    col_name = f"{s_name} — {_PARAM_LABELS.get(param, param)}"
                    if param in match.columns:
                        v = match.iloc[0][param]
                        if pd.notna(v):
                            try:
                                fv = float(v)
                                row[col_name] = round(fv, 3)
                                numeric_vals[param][s_name] = fv
                            except Exception:
                                row[col_name] = str(v)
                        else:
                            row[col_name] = '—'
                    else:
                        row[col_name] = '—'

        # Worst-case detection across scenarios
        for param in compare_params:
            vals = numeric_vals[param]
            if not vals:
                continue
            worst_s = max(vals, key=vals.get)
            worst_v = vals[worst_s]
            plabel  = _PARAM_LABELS.get(param, param)

            row[f'Worst {plabel}'] = round(worst_v, 3)
            row[f'Worst Scenario'] = worst_s

            rc  = _RATED_FOR.get(param)
            rk  = f'Rated {plabel}'
            if rc and rk in row:
                rated = row[rk]
                try:
                    status = 'PASS' if worst_v <= float(rated) else 'FAIL'
                    row[f'Worst Status ({plabel})'] = status
                except Exception:
                    pass

        rows.append(row)

    return pd.DataFrame(rows)


def summary_table(processed_scenarios: dict, equipment_type: str) -> pd.DataFrame:
    """Pass/fail summary per scenario for one equipment type."""
    rows = []
    for s_name, data in processed_scenarios.items():
        df = data.get(equipment_type, pd.DataFrame())
        if df.empty or 'overall_status' not in df.columns:
            rows.append({'Scenario': s_name, 'Equipment': equipment_type.upper(),
                         'Total': 0, 'Pass': 0, 'Fail': 0, 'Conditional': 0, 'Pass Rate': '—'})
            continue
        total = len(df)
        excl  = int((df.overall_status == 'EXCLUDED').sum())
        eval_ = total - excl
        pass_ = int((df.overall_status == 'PASS').sum())
        fail_ = int((df.overall_status == 'FAIL').sum())
        cond  = int(df.overall_status.str.contains('Conditional', na=False).sum())
        rate  = f"{round((pass_+cond)/eval_*100,1)}%" if eval_ > 0 else '—'
        rows.append({'Scenario': s_name, 'Equipment': equipment_type.upper(),
                     'Total': total, 'Pass': pass_, 'Fail': fail_,
                     'Conditional': cond, 'Pass Rate': rate})
    return pd.DataFrame(rows)


def get_failed_devices(processed_scenarios: dict, equipment_type: str, id_col: str) -> pd.DataFrame:
    """Consolidated FAIL + Conditional items across all scenarios."""
    frames = []
    for s_name, data in processed_scenarios.items():
        df = data.get(equipment_type, pd.DataFrame())
        if df.empty or 'overall_status' not in df.columns:
            continue
        failed = df[df.overall_status.isin(['FAIL', 'PASS (Conditional)'])].copy()
        if not failed.empty:
            failed.insert(0, 'scenario', s_name)
            frames.append(failed)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
