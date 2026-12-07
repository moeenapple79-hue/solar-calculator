from collections import Counter
from io import BytesIO
import json
import math
from pathlib import Path
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CU_RHO = 0.0215
AL_RHO = 0.0350

PV_CABLE_AMPACITY = {4.0: 35.0, 6.0: 45.0, 10.0: 65.0, 16.0: 85.0}
CU_POWER_AMPACITY = {
    1.5: 14.0,
    2.5: 19.0,
    4.0: 25.0,
    6.0: 32.0,
    10.0: 44.0,
    16.0: 59.0,
    25.0: 77.0,
    35.0: 96.0,
    50.0: 117.0,
    70.0: 149.0,
    95.0: 180.0,
}
AL_POWER_AMPACITY = {k: round(v * 0.78, 1) for k, v in CU_POWER_AMPACITY.items() if k >= 16.0}

GPV_FUSE_RATINGS = [10, 12, 15, 16, 20, 25, 30, 32]
DC_SPD_VOLTAGES = [500, 600, 800, 1000, 1200, 1500]
AC_BREAKER_RATINGS = [10, 16, 20, 25, 32, 40, 50, 63, 80, 100, 125, 160, 200, 250, 315, 400]
DC_BATT_BREAKER_RATINGS = [32, 40, 50, 63, 80, 100, 125, 160, 200, 250, 315, 400, 500, 630, 800]
RCD_RATINGS = [25, 40, 63, 80, 100, 125, 160, 200, 250]
STANDARD_INVERTER_KW = [3, 5, 6, 8, 10, 12, 15, 20, 25, 30, 40, 50, 60, 80, 100]

USAGE_WINDOWS = [
    "Day Only (PV)",
    "Mixed (Day + Evening)",
    "Evening (18-24)",
    "Overnight (18-06)",
    "24h Base (Day + Night)",
]


def load_catalog_data(json_path: Path) -> dict:
    with json_path.open("r", encoding="utf-8") as f:
        return json.load(f)


def get_default_meters() -> pd.DataFrame:
    return pd.DataFrame([
        {"Meter": "Meter 1 (Main Villa)", "Phase": "3P", "Amps": 25, "ATS": True},
        {"Meter": "Meter 2 (Pool / Yard)", "Phase": "1P", "Amps": 32, "ATS": False},
    ])


def get_default_meters_for_template(template_key: str) -> pd.DataFrame:
    if template_key == "villa":
        return pd.DataFrame([
            {"Meter": "Meter 1 (3P Main / ATS)", "Phase": "3P", "Amps": 40, "ATS": True},
            {"Meter": "Meter 2 (1P Lighting / Rooms)", "Phase": "1P", "Amps": 25, "ATS": True},
            {"Meter": "Meter 3 (1P Pool & Garden)", "Phase": "1P", "Amps": 25, "ATS": False},
        ])
    if template_key == "standard_house":
        return pd.DataFrame([
            {"Meter": "Meter 1 (Main)", "Phase": "1P", "Amps": 32, "ATS": True},
        ])
    return get_default_meters()


def infer_default_usage_window(appliance_name: str, hours_per_day: float = 0.0) -> str:
    s = str(appliance_name).lower()
    if any(k in s for k in ("refrigerat", "fridge", "freezer", "cctv", "modem", "router", "server")):
        return "24h Base (Day + Night)"
    if any(k in s for k in ("outdoor", "landscape", "yard", "garden light", "security")):
        return "Overnight (18-06)"
    if any(k in s for k in ("pool", "laundry", "washing", "dishwasher", "iron")):
        return "Day Only (PV)"
    if any(k in s for k in ("light", "media", "tv", "leisure", "room", "study")):
        return "Evening (18-24)"
    if hours_per_day >= 12.0:
        return "24h Base (Day + Night)"
    return "Mixed (Day + Evening)"


def _single_night_split_hours(daily_h: float, window: str, night_duration_h: float) -> tuple[float, float, float]:
    """Return (day_h, evening_h, late_night_h) for a single-day cycle with night_duration_h <= 12h."""
    d_h = max(0.0, min(24.0, float(daily_h)))
    n_cap = max(0.0, min(12.0, float(night_duration_h)))
    eve_cap = min(6.0, n_cap)

    if window == "Day Only (PV)":
        eve_h = 0.0
        late_h = 0.0
    elif window == "Mixed (Day + Evening)":
        eve_h = min(d_h * 0.5, eve_cap)
        late_h = 0.0
    elif window == "Evening (18-24)":
        eve_h = min(d_h, eve_cap)
        late_h = 0.0
    elif window == "Overnight (18-06)":
        night_h = min(d_h, n_cap)
        eve_h = min(night_h, eve_cap)
        late_h = max(0.0, night_h - eve_h)
    elif window == "24h Base (Day + Night)":
        night_h = d_h * (n_cap / 24.0)
        eve_h = night_h * (eve_cap / n_cap) if n_cap > 0 else 0.0
        late_h = max(0.0, night_h - eve_h)
    else:
        eve_h = min(d_h * 0.5, eve_cap)
        late_h = 0.0

    day_h = max(0.0, d_h - (eve_h + late_h))
    return day_h, eve_h, late_h


def calc_load_energy_split(
    active_df: pd.DataFrame,
    storage_hours: float,
    system_mode: str,
    cloud_buffer_pct: float = 15.0,
) -> dict:
    """
    Split daily load energy into Daytime (PV), Evening (18-24), Late Night (00-06),
    Multi-Day Autonomy extra energy, and Daytime Cloud/Shade Buffer.
    """
    is_no_pv = system_mode == "Backup Only / UPS (No PV)"
    is_off_grid = system_mode == "Off-Grid (All Loads)"
    is_on_grid = system_mode == "On-Grid (No Battery)"

    total_day_kwh = 0.0
    total_evening_kwh = 0.0
    total_late_night_kwh = 0.0

    backed_day_kwh = 0.0
    backed_evening_kwh = 0.0
    backed_late_night_kwh = 0.0
    backed_extra_autonomy_kwh = 0.0
    backed_single_night_kwh = 0.0
    backed_total_battery_kwh = 0.0

    if active_df is None or active_df.empty:
        return {
            "total_day_kwh": 0.0,
            "total_evening_kwh": 0.0,
            "total_late_night_kwh": 0.0,
            "backed_day_kwh": 0.0,
            "backed_evening_kwh": 0.0,
            "backed_late_night_kwh": 0.0,
            "backed_extra_autonomy_kwh": 0.0,
            "backed_single_night_kwh": 0.0,
            "cloud_buffer_kwh": 0.0,
            "backup_required_kwh_raw": 0.0,
        }

    s_hours = max(0.0, float(storage_hours))

    for _, row in active_df.iterrows():
        qty = float(row.get("Qty", 1.0))
        power_kw = (qty * float(row.get("Power (W)", 0.0))) / 1000.0
        if power_kw <= 0:
            continue

        daily_h = max(0.0, min(24.0, float(row.get("Hours/Day", 0.0))))
        cap_h = max(0.0, float(row.get("Backup Max Hours", 0.0)))
        window = str(row.get("Usage Window", "Mixed (Day + Evening)"))
        if window not in USAGE_WINDOWS:
            window = infer_default_usage_window(str(row.get("Appliance", "")), daily_h)
        is_crit = bool(row.get("Critical", True))
        is_backed = (not is_on_grid) and (is_off_grid or is_crit)

        # Standard 1-day (12h night) split for daily energy & PV recharge accounting
        day_h_std, eve_h_std, late_h_std = _single_night_split_hours(daily_h, window, 12.0)
        total_day_kwh += power_kw * day_h_std
        total_evening_kwh += power_kw * eve_h_std
        total_late_night_kwh += power_kw * late_h_std

        if not is_backed:
            continue

        backed_day_kwh += power_kw * day_h_std
        backed_single_night_kwh += power_kw * (eve_h_std + late_h_std)

        if is_no_pv:
            # UPS / No-PV mode: no daytime solar offset; battery covers outage duration directly
            outage_h = min(cap_h, s_hours) if cap_h > 0 else min(daily_h, s_hours)
            eve_h = min(outage_h, min(6.0, s_hours))
            late_h = max(0.0, outage_h - eve_h)
            backed_evening_kwh += power_kw * eve_h
            backed_late_night_kwh += power_kw * late_h
            backed_total_battery_kwh += power_kw * outage_h
        elif cap_h > 0:
            # Explicit user override for per-load backup hours
            eff_h = min(cap_h, s_hours)
            eve_h = min(eff_h, min(6.0, s_hours))
            late_h = max(0.0, eff_h - eve_h)
            backed_evening_kwh += power_kw * eve_h
            backed_late_night_kwh += power_kw * late_h
            backed_total_battery_kwh += power_kw * eff_h
        elif s_hours <= 12.0:
            # Standard night backup (up to 12h) using Usage Window
            _, eve_h, late_h = _single_night_split_hours(daily_h, window, s_hours)
            backed_evening_kwh += power_kw * eve_h
            backed_late_night_kwh += power_kw * late_h
            backed_total_battery_kwh += power_kw * (eve_h + late_h)
        else:
            # Multi-day / >12h autonomy: full 24h days + smooth remainder across night/day
            full_days = int(s_hours // 24.0)
            rem_h = s_hours % 24.0
            night_12_h = eve_h_std + late_h_std
            day_12_h = max(0.0, daily_h - night_12_h)

            if rem_h <= 12.0:
                _, rem_eve, rem_late = _single_night_split_hours(daily_h, window, rem_h)
                rem_total = rem_eve + rem_late
            else:
                rem_total = night_12_h + ((rem_h - 12.0) / 12.0) * day_12_h

            total_batt_h = full_days * daily_h + rem_total
            extra_h = max(0.0, total_batt_h - night_12_h)

            backed_evening_kwh += power_kw * eve_h_std
            backed_late_night_kwh += power_kw * late_h_std
            backed_extra_autonomy_kwh += power_kw * extra_h
            backed_total_battery_kwh += power_kw * total_batt_h

    # Cloud / shade buffer applies only to PV-assisted daytime portion not already covered by >12h autonomy
    if is_no_pv or is_on_grid or cloud_buffer_pct <= 0:
        cloud_buffer_kwh = 0.0
    else:
        uncovered_day_kwh = max(0.0, backed_day_kwh - backed_extra_autonomy_kwh)
        cloud_buffer_kwh = uncovered_day_kwh * (float(cloud_buffer_pct) / 100.0)

    backup_required_kwh_raw = backed_total_battery_kwh + cloud_buffer_kwh

    return {
        "total_day_kwh": total_day_kwh,
        "total_evening_kwh": total_evening_kwh,
        "total_late_night_kwh": total_late_night_kwh,
        "backed_day_kwh": backed_day_kwh,
        "backed_evening_kwh": backed_evening_kwh,
        "backed_late_night_kwh": backed_late_night_kwh,
        "backed_extra_autonomy_kwh": backed_extra_autonomy_kwh,
        "backed_single_night_kwh": backed_single_night_kwh,
        "cloud_buffer_kwh": cloud_buffer_kwh,
        "backup_required_kwh_raw": backup_required_kwh_raw,
    }


def phase_max_kw(amps: float, pf: float, v_ln: float = 230.0) -> float:
    return (v_ln * amps * pf) / 1000.0


def kw_to_amps(kw: float, pf: float, v_ln: float = 230.0) -> float:
    return (kw * 1000.0) / (v_ln * pf) if pf > 0 else 0.0


def calc_imbalance_pct(phase_loads: dict) -> float:
    values = [phase_loads["R"], phase_loads["S"], phase_loads["T"]]
    avg = sum(values) / 3.0
    if avg <= 0:
        return 0.0
    max_dev = max(abs(v - avg) for v in values)
    return (max_dev / avg) * 100.0


def format_load_list(items: list) -> str:
    if not items:
        return "-"
    counts = Counter(items)
    parts = [f"{name} x{cnt}" if cnt > 1 else name for name, cnt in counts.items()]
    return ", ".join(parts)


def pick_standard_rating(required_val: float, ratings: list) -> int:
    for r in ratings:
        if r + 1e-9 >= required_val:
            return int(r)
    return int(math.ceil(required_val / 50.0) * 50)


def pick_standard_inverter_kw(required_kw: float) -> float:
    if required_kw <= 0:
        return 0.0
    for rating in STANDARD_INVERTER_KW:
        if rating + 1e-9 >= required_kw:
            return float(rating)
    return float(math.ceil(required_kw / 10.0) * 10)


def match_auto_inverter_mppt(
    proposed_inv_kw: float,
    inverter_presets: list,
    ac_is_3p: bool = True,
) -> dict:
    """Match realistic MPPT specs for an auto-sized commercial inverter rating."""
    rated_presets = [
        p for p in inverter_presets
        if float(p.get("rated_kw", 0.0)) > 0
    ]
    phase_matched = [p for p in rated_presets if bool(p.get("is_3p", True)) == ac_is_3p]
    candidates = phase_matched if phase_matched else rated_presets

    ge_cands = sorted(
        [p for p in candidates if float(p.get("rated_kw", 0.0)) + 1e-9 >= proposed_inv_kw],
        key=lambda p: float(p.get("rated_kw", 0.0)),
    )
    if ge_cands:
        chosen = dict(ge_cands[0])
        chosen["_matched_label"] = f"Auto-matched to {chosen['name']} MPPT limits"
        return chosen

    if proposed_inv_kw <= 12.0:
        num_mppts, imp_max, isc_max = 2, 26.0, 40.0
    elif proposed_inv_kw <= 25.0:
        num_mppts, imp_max, isc_max = 3, 36.0, 48.0
    elif proposed_inv_kw <= 45.0:
        num_mppts, imp_max, isc_max = 4, 36.0, 48.0
    elif proposed_inv_kw <= 75.0:
        num_mppts, imp_max, isc_max = 6, 40.0, 50.0
    else:
        num_mppts, imp_max, isc_max = 8, 40.0, 50.0

    return {
        "name": f"Auto Scaled {proposed_inv_kw:g}kW",
        "is_3p": ac_is_3p,
        "rated_kw": proposed_inv_kw,
        "vdc_max": 1000.0 if ac_is_3p else 550.0,
        "mppt_vmin": 200.0 if ac_is_3p else 125.0,
        "mppt_vmax": 850.0 if ac_is_3p else 480.0,
        "num_mppts": num_mppts,
        "max_str_per_mppt": 2,
        "imp_max": imp_max,
        "isc_max": isc_max,
        "phase_share_pct": 50.0 if ac_is_3p else 100.0,
        "surge_factor": 1.5,
        "max_dc_ac_ratio": 1.25,
        "_matched_label": f"Auto-scaled MPPT limits for {proposed_inv_kw:g} kW ({num_mppts} MPPTs)",
    }


def select_cable(min_s_vd: float, req_amps: float, ampacity_map: dict, max_single_size: float = 95.0):
    sizes = sorted(s for s in ampacity_map if s <= max_single_size)
    for runs in range(1, 7):
        for s in sizes:
            if (runs * s) >= min_s_vd and (runs * ampacity_map[s]) >= req_amps:
                return runs, s, runs * ampacity_map[s]
    largest = sizes[-1]
    runs = max(1, math.ceil(max(min_s_vd / largest, req_amps / ampacity_map[largest])))
    return runs, largest, runs * ampacity_map[largest]


def format_cable_label(runs: int, size_mm2: float, cores_desc: str, material: str) -> str:
    size_str = f"{size_mm2:g}"
    prefix = f"{runs} x " if runs > 1 else ""
    return f"{prefix}({cores_desc} x {size_str} mm2) {material}"


def balance_loads(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    diversity: float,
    pf: float,
    phase_share_ratio: float,
    selected_3p_inv_kw: float,
    safety_margin: float,
    off_grid_mode: bool,
    inv_surge_factor: float = 1.5,
):
    meters = []
    for _, row in meters_df.iterrows():
        phase_type = str(row["Phase"])
        amps = float(row["Amps"])
        is_ats = bool(row["ATS"])
        p_breaker_max = phase_max_kw(amps, pf)
        phases = ["R", "S", "T"] if phase_type == "3P" else ["L"]

        has_3p_inv_constraint = (phase_type == "3P") and (is_ats or off_grid_mode) and (selected_3p_inv_kw > 0)
        inv_phase_cap = (selected_3p_inv_kw * phase_share_ratio) if has_3p_inv_constraint else None
        inv_total_cap = selected_3p_inv_kw if has_3p_inv_constraint else None
        effective_phase_cap = min(p_breaker_max, inv_phase_cap) if inv_phase_cap is not None else p_breaker_max

        meters.append({
            "Meter": str(row["Meter"]),
            "Phase": phase_type,
            "Amps": amps,
            "ATS": is_ats,
            "Breaker Phase Max kW": p_breaker_max,
            "Effective Phase Max kW": effective_phase_cap,
            "Inv Phase Cap kW": inv_phase_cap,
            "Inv Total Cap kW": inv_total_cap,
            "Total Breaker Max kW": p_breaker_max * len(phases),
            "Phase kW": {p: 0.0 for p in phases},
            "Phase Surge Delta kW": {p: 0.0 for p in phases},
            "Phase Items": {p: [] for p in phases},
            "3P Items": [],
        })

    if not meters:
        return pd.DataFrame(), pd.DataFrame(), [], 0.0

    meters_by_name = {m["Meter"]: m for m in meters}
    active = loads_df[loads_df["Select"]].copy()
    unassigned = []
    free_loads_3p = []
    free_units_1p = []

    for _, item in active.iterrows():
        app_name = str(item["Appliance"])
        load_phase = str(item["Load Phase"])
        qty = max(1, int(round(float(item["Qty"]))))
        power_w = float(item["Power (W)"])
        surge = max(1.0, float(item.get("Surge", 1.0)))
        is_crit = bool(item["Critical"])
        pin_meter = str(item["Pin Meter"]) if "Pin Meter" in item and pd.notna(item["Pin Meter"]) else "Auto"
        pin_phase = str(item["Pin Phase"]) if "Pin Phase" in item and pd.notna(item["Pin Phase"]) else "Auto"
        is_pinned = (pin_meter != "Auto") or (pin_phase != "Auto")

        single_unit_surge_delta_kw = (power_w * max(0.0, surge - 1.0)) / 1000.0

        if load_phase == "3P":
            total_kw = (qty * power_w * diversity) / 1000.0
            if total_kw <= 0:
                continue
            per_phase_surge_delta = single_unit_surge_delta_kw / 3.0

            if is_pinned:
                if pin_phase not in ("Auto", "3P"):
                    unassigned.append(f"{app_name}: invalid Pin Phase '{pin_phase}' for 3P load")
                    continue
                target_3p = None
                if pin_meter != "Auto":
                    m_obj = meters_by_name.get(pin_meter)
                    if m_obj is None or m_obj["Phase"] != "3P":
                        unassigned.append(f"{app_name}: pinned meter '{pin_meter}' is missing or not 3P")
                        continue
                    target_3p = m_obj
                else:
                    m_3p = [m for m in meters if m["Phase"] == "3P"]
                    cands = [m for m in m_3p if m["ATS"]] if is_crit else m_3p
                    if not cands:
                        cands = m_3p
                    if not cands:
                        unassigned.append(f"{app_name} ({total_kw:.2f} kW, 3P): no 3P meter available")
                        continue
                    target_3p = min(
                        cands,
                        key=lambda m: max(m["Phase kW"].values()) / m["Effective Phase Max kW"]
                        if m["Effective Phase Max kW"] > 0
                        else float("inf"),
                    )

                per_p = total_kw / 3.0
                for p in ("R", "S", "T"):
                    target_3p["Phase kW"][p] += per_p
                    target_3p["Phase Surge Delta kW"][p] = max(
                        target_3p["Phase Surge Delta kW"][p], per_phase_surge_delta
                    )
                target_3p["3P Items"].append(f"[Pinned] {app_name} ({total_kw:.2f} kW)")
            else:
                free_loads_3p.append({
                    "Appliance": app_name,
                    "Total kW": total_kw,
                    "PerPhaseSurgeDelta": per_phase_surge_delta,
                    "Critical": is_crit,
                })
        else:
            unit_kw = (power_w * diversity) / 1000.0
            if unit_kw <= 0:
                continue

            if is_pinned:
                pinned_done = 0
                for _ in range(qty):
                    chosen_m = None
                    chosen_p = None

                    if pin_meter != "Auto":
                        m_obj = meters_by_name.get(pin_meter)
                        if m_obj is None:
                            continue
                        if pin_phase == "Auto":
                            chosen_m = m_obj
                            chosen_p = min(
                                m_obj["Phase kW"].keys(),
                                key=lambda p: (
                                    m_obj["Phase kW"][p] / m_obj["Effective Phase Max kW"]
                                    if m_obj["Effective Phase Max kW"] > 0
                                    else float("inf")
                                ),
                            )
                        elif pin_phase in m_obj["Phase kW"]:
                            chosen_m = m_obj
                            chosen_p = pin_phase
                    else:
                        if pin_phase == "L":
                            cands = [m for m in meters if "L" in m["Phase kW"]]
                        elif pin_phase in ("R", "S", "T"):
                            cands = [m for m in meters if pin_phase in m["Phase kW"]]
                        else:
                            cands = meters

                        if is_crit:
                            ats_cands = [m for m in cands if m["ATS"]]
                            if ats_cands:
                                cands = ats_cands

                        if cands:
                            p_key = "L" if pin_phase == "L" else pin_phase
                            chosen_m = min(
                                cands,
                                key=lambda m: (
                                    m["Phase kW"][p_key] / m["Effective Phase Max kW"]
                                    if m["Effective Phase Max kW"] > 0
                                    else float("inf")
                                ),
                            )
                            chosen_p = p_key

                    if chosen_m is not None and chosen_p is not None:
                        chosen_m["Phase kW"][chosen_p] += unit_kw
                        chosen_m["Phase Surge Delta kW"][chosen_p] = max(
                            chosen_m["Phase Surge Delta kW"][chosen_p], single_unit_surge_delta_kw
                        )
                        chosen_m["Phase Items"][chosen_p].append(f"[Pin] {app_name}")
                        pinned_done += 1

                if pinned_done < qty:
                    unassigned.append(
                        f"{app_name} ({qty - pinned_done}/{qty} units): incompatible Pin Meter '{pin_meter}' / Pin Phase '{pin_phase}'"
                    )
            else:
                for _ in range(qty):
                    free_units_1p.append({
                        "Appliance": app_name,
                        "Unit kW": unit_kw,
                        "SurgeDelta": single_unit_surge_delta_kw,
                        "Critical": is_crit,
                    })

    free_loads_3p.sort(key=lambda x: (x["Critical"], x["Total kW"]), reverse=True)
    for item in free_loads_3p:
        load_kw = item["Total kW"]
        per_phase_kw = load_kw / 3.0
        m_3p = [m for m in meters if m["Phase"] == "3P"]
        if not m_3p:
            unassigned.append(f"{item['Appliance']} ({load_kw:.2f} kW, 3P)")
            continue

        candidates = [m for m in m_3p if m["ATS"]] if item["Critical"] else m_3p
        if not candidates:
            candidates = m_3p

        def score_3p(m):
            new_max_phase = max(m["Phase kW"].values()) + per_phase_kw
            new_total = sum(m["Phase kW"].values()) + load_kw
            breaker_ov = new_max_phase > m["Breaker Phase Max kW"]
            inv_phase_ov = (m["Inv Phase Cap kW"] is not None) and (new_max_phase > m["Inv Phase Cap kW"])
            inv_total_ov = (m["Inv Total Cap kW"] is not None) and (new_total > m["Inv Total Cap kW"])
            util = new_max_phase / m["Effective Phase Max kW"] if m["Effective Phase Max kW"] > 0 else float("inf")
            return (breaker_ov, inv_phase_ov, inv_total_ov, util)

        target = min(candidates, key=score_3p)
        for p in ("R", "S", "T"):
            target["Phase kW"][p] += per_phase_kw
            target["Phase Surge Delta kW"][p] = max(
                target["Phase Surge Delta kW"][p], item["PerPhaseSurgeDelta"]
            )
        target["3P Items"].append(f"{item['Appliance']} ({load_kw:.2f} kW)")

    free_units_1p.sort(key=lambda x: (x["Critical"], x["Unit kW"] + 0.5 * x["SurgeDelta"]), reverse=True)
    for unit in free_units_1p:
        u_kw = unit["Unit kW"]
        u_surge = unit["SurgeDelta"]
        candidates = [m for m in meters if m["ATS"]] if unit["Critical"] else meters
        if not candidates:
            candidates = meters

        best_choice = None
        best_score = None

        for m in candidates:
            current_total = sum(m["Phase kW"].values())
            for p, current_kw in m["Phase kW"].items():
                new_kw = current_kw + u_kw
                new_total = current_total + u_kw

                breaker_ov = new_kw > m["Breaker Phase Max kW"]
                inv_phase_ov = (m["Inv Phase Cap kW"] is not None) and (new_kw > m["Inv Phase Cap kW"])
                inv_total_ov = (m["Inv Total Cap kW"] is not None) and (new_total > m["Inv Total Cap kW"])
                util_ratio = new_kw / m["Effective Phase Max kW"] if m["Effective Phase Max kW"] > 0 else float("inf")
                new_peak_surge = new_kw + max(m["Phase Surge Delta kW"][p], u_surge)

                if m["Phase"] == "3P":
                    sim = dict(m["Phase kW"])
                    sim[p] = new_kw
                    imb = calc_imbalance_pct(sim)
                else:
                    imb = 0.0

                score = (inv_phase_ov, inv_total_ov, breaker_ov, util_ratio, imb, new_peak_surge)
                if best_score is None or score < best_score:
                    best_score = score
                    best_choice = (m, p)

        target_m, target_p = best_choice
        target_m["Phase kW"][target_p] += u_kw
        target_m["Phase Surge Delta kW"][target_p] = max(target_m["Phase Surge Delta kW"][target_p], u_surge)
        target_m["Phase Items"][target_p].append(unit["Appliance"])

    summary_rows = []
    phase_rows = []
    max_req_inv_kva = 0.0
    total_backed_up_kw = 0.0
    safe_pf = pf if pf > 0 else 1.0
    safe_surge = inv_surge_factor if inv_surge_factor > 0 else 1.5

    for m in meters:
        total_kw = sum(m["Phase kW"].values())
        max_phase_kw = max(m["Phase kW"].values())
        max_phase_amps = kw_to_amps(max_phase_kw, safe_pf)
        total_util = (total_kw / m["Total Breaker Max kW"] * 100.0) if m["Total Breaker Max kW"] > 0 else 0.0
        is_backed_up = m["ATS"] or off_grid_mode

        if is_backed_up:
            total_backed_up_kw += total_kw

        if m["Phase"] == "3P":
            imb_pct = calc_imbalance_pct(m["Phase kW"])
            imb_display = f"{imb_pct:.1f}%"

            req_steady_kva = (
                max(total_kw, max_phase_kw / phase_share_ratio) / safe_pf * safety_margin
                if phase_share_ratio > 0
                else 0.0
            )
            worst_phase_surge_peak_kw = max(
                m["Phase kW"][p] + m["Phase Surge Delta kW"][p] for p in ("R", "S", "T")
            )
            req_phase_surge_kva = (
                (worst_phase_surge_peak_kw / (phase_share_ratio * safe_surge)) / safe_pf * safety_margin
                if phase_share_ratio > 0
                else 0.0
            )
            req_inv_unbal_kva = max(req_steady_kva, req_phase_surge_kva)

            if is_backed_up:
                max_req_inv_kva = max(max_req_inv_kva, req_inv_unbal_kva)

            inv_phase_exceeded = (m["Inv Phase Cap kW"] is not None) and (max_phase_kw > m["Inv Phase Cap kW"])
            inv_total_exceeded = (m["Inv Total Cap kW"] is not None) and (total_kw > m["Inv Total Cap kW"])

            if inv_phase_exceeded:
                status = "Inv Phase Overload"
            elif inv_total_exceeded:
                status = "Inv Total Overload"
            elif max_phase_amps > m["Amps"]:
                status = "Breaker Overload"
            elif imb_pct > 15.0:
                status = "High Imbalance"
            else:
                status = "OK"

            min_inv_display = f"{req_inv_unbal_kva:.2f} kVA" if is_backed_up else "-"

            for p in ("R", "S", "T"):
                p_kw = m["Phase kW"][p]
                p_surge_peak = p_kw + m["Phase Surge Delta kW"][p]
                p_amps = kw_to_amps(p_kw, safe_pf)
                p_util = (p_amps / m["Amps"] * 100.0) if m["Amps"] > 0 else 0.0
                items_str = format_load_list(m["Phase Items"][p])
                if m["3P Items"]:
                    shared = " + [3P: " + ", ".join(m["3P Items"]) + "]"
                    items_str = shared.strip(" + ") if items_str == "-" else items_str + shared
                inv_cap_str = f"{m['Inv Phase Cap kW']:.2f}" if m["Inv Phase Cap kW"] is not None else "Auto"
                phase_rows.append({
                    "Meter": m["Meter"],
                    "Phase": p,
                    "Load (kW)": round(p_kw, 2),
                    "Peak w/ Surge (kW)": round(p_surge_peak, 2),
                    "Current (A)": round(p_amps, 1),
                    "Breaker Limit (A)": m["Amps"],
                    "Inv Phase Cap (kW)": inv_cap_str,
                    "Breaker Util (%)": round(p_util, 1),
                    "Assigned Loads": items_str,
                })
        else:
            imb_display = "-"
            p_kw = m["Phase kW"]["L"]
            p_surge_peak = p_kw + m["Phase Surge Delta kW"]["L"]
            req_1p_kva = max(
                (p_kw / safe_pf) * safety_margin,
                (p_surge_peak / (safe_pf * safe_surge)) * safety_margin,
            )
            if is_backed_up:
                max_req_inv_kva = max(max_req_inv_kva, req_1p_kva)
            min_inv_display = f"{req_1p_kva:.2f} kVA" if is_backed_up else "-"
            status = "Breaker Overload" if max_phase_amps > m["Amps"] else "OK"
            p_amps = kw_to_amps(p_kw, safe_pf)
            phase_rows.append({
                "Meter": m["Meter"],
                "Phase": "L (1P)",
                "Load (kW)": round(p_kw, 2),
                "Peak w/ Surge (kW)": round(p_surge_peak, 2),
                "Current (A)": round(p_amps, 1),
                "Breaker Limit (A)": m["Amps"],
                "Inv Phase Cap (kW)": "-",
                "Breaker Util (%)": round((p_amps / m["Amps"] * 100.0) if m["Amps"] > 0 else 0.0, 1),
                "Assigned Loads": format_load_list(m["Phase Items"]["L"]),
            })

        summary_rows.append({
            "Meter": m["Meter"],
            "Type": m["Phase"],
            "ATS": "Yes" if m["ATS"] else "No",
            "Assigned (kW)": round(total_kw, 2),
            "Peak Phase (A)": f"{max_phase_amps:.1f} / {m['Amps']:.0f} A",
            "Total Util (%)": round(total_util, 1),
            "Imbalance": imb_display,
            "Min Inverter (Unbal./Surge)": min_inv_display,
            "Status": status,
        })

    if total_backed_up_kw > 0:
        max_req_inv_kva = max(max_req_inv_kva, (total_backed_up_kw / safe_pf) * safety_margin)

    return pd.DataFrame(summary_rows), pd.DataFrame(phase_rows), unassigned, max_req_inv_kva


def calc_string_voltage_bounds(
    voc_stc: float,
    vmp_stc: float,
    beta_voc_pct: float,
    beta_vmp_pct: float,
    t_amb_min: float,
    t_amb_max: float,
    cell_temp_rise: float,
    inv_vdc_max: float,
    mppt_vmin: float,
    mppt_vmax: float,
):
    voc_cold = voc_stc * (1.0 + (beta_voc_pct / 100.0) * (t_amb_min - 25.0))
    vmp_cold = vmp_stc * (1.0 + (beta_vmp_pct / 100.0) * (t_amb_min - 25.0))
    t_cell_max = t_amb_max + cell_temp_rise
    vmp_hot = vmp_stc * (1.0 + (beta_vmp_pct / 100.0) * (t_cell_max - 25.0))

    n_max_voc = int(math.floor(inv_vdc_max / voc_cold)) if voc_cold > 0 else 0
    n_max_vmp = int(math.floor(mppt_vmax / vmp_cold)) if vmp_cold > 0 else 0
    n_min_vmp = int(math.ceil(mppt_vmin / vmp_hot)) if vmp_hot > 0 else 0

    return {
        "voc_cold": voc_cold,
        "vmp_cold": vmp_cold,
        "vmp_hot": vmp_hot,
        "t_cell_max": t_cell_max,
        "n_max_voc": n_max_voc,
        "n_max_vmp": n_max_vmp,
        "n_min_vmp": n_min_vmp,
    }


def suggest_stringing(
    req_panels: int,
    n_min: int,
    n_max: int,
    num_mppts: int,
    max_str_per_mppt: int,
    panel_imp: float,
    panel_isc: float,
    mppt_imp_max: float,
    mppt_isc_max: float,
):
    if req_panels <= 0 or n_max <= 0 or num_mppts <= 0 or max_str_per_mppt <= 0:
        return 0, 0, True

    if n_min > n_max:
        return 1, max(1, n_max), False

    max_total_strings = num_mppts * max_str_per_mppt
    best = None

    for total_str in range(1, max_total_strings + 1):
        p_per_s = max(n_min, math.ceil(req_panels / total_str))
        if p_per_s > n_max:
            continue
        busiest = math.ceil(total_str / num_mppts)
        isc_viol = (busiest * panel_isc) > mppt_isc_max
        imp_viol = (busiest * panel_imp) > mppt_imp_max
        extra_panels = (total_str * p_per_s) - req_panels
        score = (isc_viol, imp_viol, extra_panels, busiest)
        if best is None or score < best[0]:
            best = (score, total_str, p_per_s)

    if best is None:
        return max_total_strings, n_max, False
    return best[1], best[2], True


def evaluate_mppt_table(
    total_strings: int,
    panels_per_string: int,
    num_mppts: int,
    max_str_per_mppt: int,
    panel_watt: float,
    panel_imp: float,
    panel_isc: float,
    v_bounds: dict,
    inv_vdc_max: float,
    mppt_vmin: float,
    mppt_vmax: float,
    mppt_imp_max: float,
    mppt_isc_max: float,
):
    str_voc_cold = panels_per_string * v_bounds["voc_cold"]
    str_vmp_cold = panels_per_string * v_bounds["vmp_cold"]
    str_vmp_hot = panels_per_string * v_bounds["vmp_hot"]

    base = total_strings // num_mppts if num_mppts > 0 else 0
    rem = total_strings % num_mppts if num_mppts > 0 else 0

    rows = []
    critical_issues = []
    warnings = []

    if total_strings > num_mppts * max_str_per_mppt:
        critical_issues.append(
            f"Total strings ({total_strings}) exceed inverter physical input limit ({num_mppts * max_str_per_mppt})."
        )

    for idx in range(num_mppts):
        n_str = base + (1 if idx < rem else 0)
        mppt_kwp = (n_str * panels_per_string * panel_watt) / 1000.0
        mppt_imp = n_str * panel_imp
        mppt_isc = n_str * panel_isc

        if n_str == 0:
            status = "Unused"
        else:
            flags = []
            if str_voc_cold > inv_vdc_max:
                flags.append("Voc > Vmax")
                critical_issues.append(
                    f"MPPT {idx + 1}: Cold Voc ({str_voc_cold:.1f} V) exceeds inverter max DC voltage ({inv_vdc_max:.0f} V)."
                )
            if mppt_isc > mppt_isc_max:
                flags.append("Isc > Limit")
                critical_issues.append(
                    f"MPPT {idx + 1}: Short-circuit current ({mppt_isc:.1f} A) exceeds MPPT Isc limit ({mppt_isc_max:.1f} A)."
                )
            if n_str > max_str_per_mppt:
                flags.append("Too Many Strings")
            if str_vmp_hot < mppt_vmin:
                flags.append("Vmp Low (Summer)")
                warnings.append(
                    f"MPPT {idx + 1}: Hot Vmp ({str_vmp_hot:.1f} V) drops below MPPT Vmin ({mppt_vmin:.0f} V)."
                )
            if str_vmp_cold > mppt_vmax:
                flags.append("Vmp High (Winter)")
                warnings.append(
                    f"MPPT {idx + 1}: Cold Vmp ({str_vmp_cold:.1f} V) exceeds MPPT Vmax ({mppt_vmax:.0f} V)."
                )
            if mppt_imp > mppt_imp_max:
                flags.append("Imp Clipping")
                warnings.append(
                    f"MPPT {idx + 1}: Operating current ({mppt_imp:.1f} A) exceeds MPPT Imp limit ({mppt_imp_max:.1f} A) - minor clipping."
                )
            status = "OK" if not flags else " | ".join(flags)

        rows.append({
            "MPPT": f"MPPT {idx + 1}",
            "Strings": n_str,
            "Panels / String": panels_per_string if n_str > 0 else 0,
            "DC Power (kWp)": round(mppt_kwp, 2),
            "Cold Voc (V)": round(str_voc_cold, 1) if n_str > 0 else 0.0,
            "Hot Vmp (V)": round(str_vmp_hot, 1) if n_str > 0 else 0.0,
            "Imp (A)": round(mppt_imp, 1),
            "Isc (A)": round(mppt_isc, 1),
            "Status": status,
        })

    return pd.DataFrame(rows), critical_issues, warnings


def calc_cables_and_protection(
    installed_panels: int,
    total_strings: int,
    panels_per_string: int,
    num_mppts: int,
    panel_imp: float,
    panel_isc: float,
    v_bounds: dict,
    dc_len_m: float,
    dc_max_vd_pct: float,
    system_mode: str,
    backup_peak_kw: float,
    inv_eff: float,
    batt_voltage: float,
    batt_len_m: float,
    batt_max_vd_pct: float,
    ref_inv_kw: float,
    ac_is_3p: bool,
    pf: float,
    phase_share_ratio: float,
    ac_len_m: float,
    ac_max_vd_pct: float,
    ac_conductor: str,
    has_lps: bool,
):
    cable_rows = []
    prot_rows = []
    bos_notes = []

    spd_class = "Type 1+2" if has_lps else "Type 2"
    active_mppts = min(total_strings, num_mppts) if installed_panels > 0 else 0
    max_str_on_one_mppt = math.ceil(total_strings / num_mppts) if (installed_panels > 0 and num_mppts > 0) else 0

    if installed_panels > 0 and panels_per_string > 0 and total_strings > 0:
        str_voc_cold = panels_per_string * v_bounds["voc_cold"]
        str_vmp_hot = panels_per_string * v_bounds["vmp_hot"]
        gpv_fuse_a = pick_standard_rating(1.56 * panel_isc, GPV_FUSE_RATINGS)
        gpv_fuse_v = 1500 if str_voc_cold > 1000 else (1000 if str_voc_cold > 550 else 600)
        dc_spd_v = pick_standard_rating(1.1 * str_voc_cold, DC_SPD_VOLTAGES)

        req_dc_ampacity = max(1.25 * panel_isc, float(gpv_fuse_a))
        min_s_dc_vd = (
            (2.0 * dc_len_m * panel_imp * CU_RHO) / ((dc_max_vd_pct / 100.0) * str_vmp_hot)
            if (dc_max_vd_pct > 0 and str_vmp_hot > 0)
            else 4.0
        )
        dc_runs, dc_size, dc_ampacity = select_cable(min_s_dc_vd, req_dc_ampacity, PV_CABLE_AMPACITY, max_single_size=16.0)
        dc_actual_vd = (
            ((2.0 * dc_len_m * panel_imp * CU_RHO) / (dc_runs * dc_size)) / str_vmp_hot * 100.0
            if str_vmp_hot > 0
            else 0.0
        )

        cable_rows.append({
            "Circuit": "PV String DC (Per String)",
            "Voltage": f"{str_vmp_hot:.0f} V DC (Hot)",
            "Design Current (A)": round(panel_imp, 1),
            "Length (m)": dc_len_m,
            "Recommended Cable": format_cable_label(dc_runs, dc_size, "2 x 1", "Cu Solar (H1Z2Z2-K)"),
            "Cable Ampacity (A)": round(dc_ampacity, 1),
            "Actual VD (%)": round(dc_actual_vd, 2),
            "VD Limit (%)": dc_max_vd_pct,
        })

        fuse_req_note = (
            "Mandatory (>=3 parallel strings/MPPT)"
            if max_str_on_one_mppt >= 3
            else "Optional (<=2 strings/MPPT), recommended for isolation"
        )
        prot_rows.append({
            "Device": "DC String Fuse (gPV)",
            "Location": "DC Combiner / String Input",
            "Specification": f"{gpv_fuse_a} A / {gpv_fuse_v} V DC (2-Pole +/-)",
            "Qty": f"{total_strings} sets",
            "Notes": fuse_req_note,
        })

        spd_count = active_mppts * 2 if dc_len_m > 10.0 else active_mppts
        spd_qty_note = f"{spd_count} pcs (Roof + Inverter)" if dc_len_m > 10.0 else f"{spd_count} pcs (Inverter side)"
        if dc_len_m > 10.0:
            bos_notes.append(
                f"DC cable run ({dc_len_m:.0f} m) exceeds 10 m: install a second DC SPD set close to the PV array."
            )

        prot_rows.append({
            "Device": f"DC SPD ({spd_class})",
            "Location": "Each Active MPPT Input",
            "Specification": f"Ucpv >= {dc_spd_v} V DC (3-Pole Y-config)",
            "Qty": spd_qty_note,
            "Notes": f"Sized for Cold Voc = {str_voc_cold:.1f} V",
        })

    batt_design_kw = max(backup_peak_kw, ref_inv_kw)
    if system_mode != "On-Grid (No Battery)" and batt_design_kw > 0 and batt_voltage > 0 and inv_eff > 0:
        batt_max_amps = (batt_design_kw * 1000.0) / (inv_eff * batt_voltage)
        batt_breaker_a = pick_standard_rating(1.25 * batt_max_amps, DC_BATT_BREAKER_RATINGS)
        batt_v_rating = 600 if batt_voltage >= 200 else 80

        if batt_max_amps > 250.0 and batt_voltage < 100.0:
            bos_notes.append(
                f"Battery DC current ({batt_max_amps:.0f} A at {batt_voltage:g} V) is very high: "
                "consider a High-Voltage (200V/400V) battery architecture to reduce cable size and DC losses."
            )

        min_s_batt_vd = (
            (2.0 * batt_len_m * batt_max_amps * CU_RHO) / ((batt_max_vd_pct / 100.0) * batt_voltage)
            if batt_max_vd_pct > 0
            else 16.0
        )
        b_runs, b_size, b_ampacity = select_cable(min_s_batt_vd, float(batt_breaker_a), CU_POWER_AMPACITY, max_single_size=95.0)
        b_actual_vd = ((2.0 * batt_len_m * batt_max_amps * CU_RHO) / (b_runs * b_size)) / batt_voltage * 100.0

        cable_rows.append({
            "Circuit": "Battery to Inverter DC",
            "Voltage": f"{batt_voltage:g} V DC",
            "Design Current (A)": round(batt_max_amps, 1),
            "Length (m)": batt_len_m,
            "Recommended Cable": format_cable_label(b_runs, b_size, "2 x 1", "Cu Flexible"),
            "Cable Ampacity (A)": round(b_ampacity, 1),
            "Actual VD (%)": round(b_actual_vd, 2),
            "VD Limit (%)": batt_max_vd_pct,
        })

        prot_rows.append({
            "Device": "Battery DC Breaker / NH Fuse",
            "Location": "Between Battery Bank & Inverter",
            "Specification": f"{batt_breaker_a} A / {batt_v_rating} V DC (2-Pole)",
            "Qty": "1 pc",
            "Notes": f"Sized for {batt_design_kw:.1f} kW ({batt_max_amps:.1f} A max DC)",
        })

    if ref_inv_kw > 0 and pf > 0:
        ac_rho = CU_RHO if ac_conductor == "Copper" else AL_RHO
        ac_amp_map = CU_POWER_AMPACITY if ac_conductor == "Copper" else AL_POWER_AMPACITY
        mat_short = "Cu" if ac_conductor == "Copper" else "Al"

        if ac_is_3p:
            i_ac_bal = (ref_inv_kw * 1000.0) / (math.sqrt(3) * 400.0 * pf)
            i_ac_unbal = (ref_inv_kw * phase_share_ratio * 1000.0) / (230.0 * pf)
            i_ac_design = max(i_ac_bal, i_ac_unbal)
            ac_mcb_a = pick_standard_rating(1.25 * i_ac_design, AC_BREAKER_RATINGS)

            min_s_ac_vd_3p = (
                (math.sqrt(3) * ac_len_m * i_ac_bal * ac_rho * pf) / ((ac_max_vd_pct / 100.0) * 400.0)
                if ac_max_vd_pct > 0
                else 4.0
            )
            min_s_ac_vd_1p = (
                (2.0 * ac_len_m * i_ac_unbal * ac_rho * pf) / ((ac_max_vd_pct / 100.0) * 230.0)
                if ac_max_vd_pct > 0
                else 4.0
            )
            min_s_ac_vd = max(min_s_ac_vd_3p, min_s_ac_vd_1p)
            ac_runs, ac_size, ac_ampacity = select_cable(min_s_ac_vd, float(ac_mcb_a), ac_amp_map, max_single_size=95.0)
            vd_3p_bal = ((math.sqrt(3) * ac_len_m * i_ac_bal * ac_rho * pf) / (ac_runs * ac_size)) / 400.0 * 100.0
            vd_1p_unbal = ((2.0 * ac_len_m * i_ac_unbal * ac_rho * pf) / (ac_runs * ac_size)) / 230.0 * 100.0
            ac_actual_vd = max(vd_3p_bal, vd_1p_unbal)

            poles_str = "4P (3P+N)"
            cores_desc = "5"
            v_label = "400 V AC (3P)"
            rcd_spec_a = pick_standard_rating(ac_mcb_a, RCD_RATINGS)
        else:
            i_ac_design = (ref_inv_kw * 1000.0) / (230.0 * pf)
            ac_mcb_a = pick_standard_rating(1.25 * i_ac_design, AC_BREAKER_RATINGS)
            min_s_ac_vd = (
                (2.0 * ac_len_m * i_ac_design * ac_rho * pf) / ((ac_max_vd_pct / 100.0) * 230.0)
                if ac_max_vd_pct > 0
                else 2.5
            )
            ac_runs, ac_size, ac_ampacity = select_cable(min_s_ac_vd, float(ac_mcb_a), ac_amp_map, max_single_size=95.0)
            ac_actual_vd = ((2.0 * ac_len_m * i_ac_design * ac_rho * pf) / (ac_runs * ac_size)) / 230.0 * 100.0

            poles_str = "2P (1P+N)"
            cores_desc = "3"
            v_label = "230 V AC (1P)"
            rcd_spec_a = pick_standard_rating(ac_mcb_a, RCD_RATINGS)

        cable_rows.append({
            "Circuit": "Inverter AC Output / Feeder",
            "Voltage": v_label,
            "Design Current (A)": round(i_ac_design, 1),
            "Length (m)": ac_len_m,
            "Recommended Cable": format_cable_label(ac_runs, ac_size, cores_desc, mat_short),
            "Cable Ampacity (A)": round(ac_ampacity, 1),
            "Actual VD (%)": round(ac_actual_vd, 2),
            "VD Limit (%)": ac_max_vd_pct,
        })

        breaker_kind = "MCB (Curve C)" if ac_mcb_a <= 63 else "MCCB"
        mcb_count = 2 if system_mode in ("Hybrid (Backup Critical Loads)", "Backup Only / UPS (No PV)") else 1
        prot_rows.append({
            "Device": f"AC {breaker_kind}",
            "Location": "AC Distribution / Inverter Output",
            "Specification": f"{ac_mcb_a} A / {poles_str}",
            "Qty": f"{mcb_count} pcs" if mcb_count > 1 else "1 pc",
            "Notes": f"Coordinated with cable Iz = {ac_ampacity:.0f} A",
        })

        prot_rows.append({
            "Device": "AC RCD (Inverter Feeder)",
            "Location": "Grid / Inverter AC Side",
            "Specification": f"{rcd_spec_a} A / 100-300 mA / Type A ({poles_str})",
            "Qty": "1 pc",
            "Notes": "Higher sensitivity avoids nuisance trips (Type B if no internal 6mA RCMU)",
        })

        prot_rows.append({
            "Device": "AC RCD (Load / Backup)",
            "Location": "Critical Loads / EPS Sub-Panel",
            "Specification": f"{rcd_spec_a} A / 30 mA / Type A ({poles_str})",
            "Qty": "1 pc",
            "Notes": "30 mA required for personnel electric-shock protection",
        })

        prot_rows.append({
            "Device": f"AC SPD ({spd_class})",
            "Location": "Main AC Distribution Panel",
            "Specification": f"Uc = 275-320 V AC / In >= 20 kA ({poles_str})",
            "Qty": "1 pc",
            "Notes": "Install with short PE grounding lead (<= 0.5 m)",
        })

    return pd.DataFrame(cable_rows), pd.DataFrame(prot_rows), bos_notes


def _evaluate_single_scenario(
    scenario_name: str,
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    system_mode: str,
    panel_spec: dict,
    inverter_presets: list,
    psh: float,
    pr: float,
    diversity: float,
    pf: float,
    inv_eff: float,
    safety_margin: float,
    phase_share_ratio: float,
    inv_surge_factor: float,
    max_dc_ac_ratio: float,
    check_all_active_peak: bool,
    storage_hours: float,
    cloud_buffer_pct: float,
    dod: float,
    batt_eff: float,
    max_c_rate: float,
    batt_voltage: float,
    batt_sizing_mode: str,
    inv_ratio_mult: float,
    inv_ratio_profile: str,
    t_amb_min: float,
    t_amb_max: float,
    cell_temp_rise: float,
    area_factor: float,
    ac_phase_override: str = "Auto (from Meters)",
) -> dict:
    is_no_pv = system_mode == "Backup Only / UPS (No PV)"
    is_no_batt = system_mode == "On-Grid (No Battery)"
    off_grid_mode = system_mode == "Off-Grid (All Loads)"

    active = loads_df[loads_df["Select"]].copy() if not loads_df.empty else pd.DataFrame()
    running_kw = (active["Qty"] * active["Power (W)"]).sum() / 1000.0 if not active.empty else 0.0
    effective_kw = running_kw * diversity
    max_surge_delta_kw = (
        ((active["Power (W)"] * (active["Surge"] - 1.0)).clip(lower=0)).max() / 1000.0
        if not active.empty
        else 0.0
    )
    peak_surge_kw = effective_kw + max_surge_delta_kw
    daily_kwh = (active["Qty"] * active["Power (W)"] * active["Hours/Day"]).sum() / 1000.0 if not active.empty else 0.0

    panel_watt = float(panel_spec.get("watt", 580.0))
    panel_voc = float(panel_spec.get("voc", 51.4))
    panel_vmp = float(panel_spec.get("vmp", 43.2))
    panel_imp = float(panel_spec.get("imp", 13.43))
    panel_isc = float(panel_spec.get("isc", 14.30))
    beta_voc = float(panel_spec.get("beta_voc", -0.26))
    beta_vmp = float(panel_spec.get("beta_vmp", -0.32))
    panel_len = float(panel_spec.get("length_m", 2.278))
    panel_wid = float(panel_spec.get("width_m", 1.134))

    if is_no_pv:
        pv_kwp = 0.0
        req_panels = 0
    else:
        pv_kwp = (daily_kwh / (psh * pr)) * safety_margin if (psh * pr) > 0 else 0.0
        req_panels = math.ceil((pv_kwp * 1000.0) / panel_watt) if (pv_kwp > 0 and panel_watt > 0) else 0

    if ac_phase_override == "3P (400V)":
        ac_is_3p = True
    elif ac_phase_override == "1P (230V)":
        ac_is_3p = False
    else:
        ats_3p = not meters_df[(meters_df["Phase"] == "3P") & (meters_df["ATS"])].empty if not meters_df.empty else False
        any_3p = not meters_df[meters_df["Phase"] == "3P"].empty if not meters_df.empty else False
        ac_is_3p = ats_3p if system_mode in ("Hybrid (Backup Critical Loads)", "Backup Only / UPS (No PV)") else any_3p

    _, _, _, max_req_meter_inv_kva = balance_loads(
        loads_df,
        meters_df,
        diversity,
        pf,
        phase_share_ratio,
        0.0,
        safety_margin,
        off_grid_mode,
        inv_surge_factor=inv_surge_factor,
    )

    safe_pf = pf if pf > 0 else 1.0
    motor_loads_df = active[active["Surge"] > 1.5].copy() if not active.empty else pd.DataFrame()
    max_motor_surge_kw = (
        (motor_loads_df["Power (W)"] * motor_loads_df["Surge"]).max() / 1000.0
        if not motor_loads_df.empty
        else 0.0
    )

    req_inv_cont_kva = (effective_kw / safe_pf) * safety_margin
    req_inv_full_peak_kva = (running_kw / safe_pf) if check_all_active_peak else 0.0
    req_inv_sys_surge_kva = (peak_surge_kw / (safe_pf * inv_surge_factor)) * safety_margin
    req_inv_motor_surge_kva = (
        (max_motor_surge_kw / (safe_pf * inv_surge_factor)) * safety_margin
        if max_motor_surge_kw > 0
        else 0.0
    )
    req_inv_pv_kva = (
        (pv_kwp / max_dc_ac_ratio)
        if (not is_no_pv and pv_kwp > 0 and max_dc_ac_ratio > 0)
        else 0.0
    )

    inv_criteria = {
        "Diversified Continuous Load": req_inv_cont_kva,
        "Full Connected Peak Floor": req_inv_full_peak_kva,
        f"System Surge Peak ({inv_surge_factor:g}x)": req_inv_sys_surge_kva,
        f"Heavy Motor Starting ({max_motor_surge_kw:.1f} kW)": req_inv_motor_surge_kva,
        "3P Unbalance / Phase Surge": max_req_meter_inv_kva,
        f"PV DC/AC Headroom (<= {max_dc_ac_ratio:.2f})": req_inv_pv_kva,
    }
    inv_driver, rec_inv_kva = max(inv_criteria.items(), key=lambda kv: kv[1])
    proposed_inv_kw = pick_standard_inverter_kw(rec_inv_kva)

    matched_inv = match_auto_inverter_mppt(proposed_inv_kw, inverter_presets, ac_is_3p=ac_is_3p)
    v_bounds = calc_string_voltage_bounds(
        panel_voc,
        panel_vmp,
        beta_voc,
        beta_vmp,
        t_amb_min,
        t_amb_max,
        cell_temp_rise,
        float(matched_inv["vdc_max"]),
        float(matched_inv["mppt_vmin"]),
        float(matched_inv["mppt_vmax"]),
    )

    if is_no_pv:
        total_strings, panels_per_string, feasible = 0, 0, True
    else:
        total_strings, panels_per_string, feasible = suggest_stringing(
            req_panels,
            v_bounds["n_min_vmp"],
            v_bounds["n_max_voc"],
            int(matched_inv["num_mppts"]),
            int(matched_inv["max_str_per_mppt"]),
            panel_imp,
            panel_isc,
            float(matched_inv["imp_max"]),
            float(matched_inv["isc_max"]),
        )
        auto_inst_pv_kwp = (total_strings * panels_per_string * panel_watt / 1000.0) if req_panels > 0 else 0.0
        if auto_inst_pv_kwp > 0 and max_dc_ac_ratio > 0:
            post_pv_req_kva = auto_inst_pv_kwp / max_dc_ac_ratio
            if post_pv_req_kva > proposed_inv_kw + 1e-9:
                inv_criteria[f"Installed PV DC/AC (<= {max_dc_ac_ratio:.2f})"] = post_pv_req_kva
                inv_driver, rec_inv_kva = max(inv_criteria.items(), key=lambda kv: kv[1])
                proposed_inv_kw = pick_standard_inverter_kw(rec_inv_kva)
                matched_inv = match_auto_inverter_mppt(proposed_inv_kw, inverter_presets, ac_is_3p=ac_is_3p)
                v_bounds = calc_string_voltage_bounds(
                    panel_voc,
                    panel_vmp,
                    beta_voc,
                    beta_vmp,
                    t_amb_min,
                    t_amb_max,
                    cell_temp_rise,
                    float(matched_inv["vdc_max"]),
                    float(matched_inv["mppt_vmin"]),
                    float(matched_inv["mppt_vmax"]),
                )
                total_strings, panels_per_string, feasible = suggest_stringing(
                    req_panels,
                    v_bounds["n_min_vmp"],
                    v_bounds["n_max_voc"],
                    int(matched_inv["num_mppts"]),
                    int(matched_inv["max_str_per_mppt"]),
                    panel_imp,
                    panel_isc,
                    float(matched_inv["imp_max"]),
                    float(matched_inv["isc_max"]),
                )

    installed_panels = total_strings * panels_per_string if (not is_no_pv and req_panels > 0) else 0
    installed_pv_kwp = (installed_panels * panel_watt) / 1000.0
    req_roof_m2 = installed_panels * panel_len * panel_wid * area_factor
    pv_daily_gen_kwh = 0.0 if is_no_pv else (installed_pv_kwp * psh * pr)
    dc_ac_ratio = (installed_pv_kwp / proposed_inv_kw) if (not is_no_pv and proposed_inv_kw > 0) else 0.0

    eff_cloud_buf = 0.0 if is_no_pv else cloud_buffer_pct
    sp = calc_load_energy_split(active, storage_hours, system_mode, cloud_buffer_pct=eff_cloud_buf)

    if is_no_batt:
        req_batt_kwh = 0.0
        req_batt_ah = 0.0
        batt_kwh_energy = 0.0
        batt_kwh_power = 0.0
        batt_kwh_inv_ratio = 0.0
        batt_driver = "On-Grid (No Battery)"
        pv_balance_delta = pv_daily_gen_kwh - sp["total_day_kwh"]
    else:
        b_items = active.copy() if off_grid_mode else active[active["Critical"]].copy()
        backup_peak_kw = ((b_items["Qty"] * b_items["Power (W)"]).sum() / 1000.0) * diversity if not b_items.empty else 0.0
        denom = dod * batt_eff * inv_eff
        batt_kwh_energy = sp["backup_required_kwh_raw"] / denom if denom > 0 else 0.0
        req_dc_discharge_kw = (backup_peak_kw / inv_eff) if inv_eff > 0 else backup_peak_kw
        batt_kwh_power = (req_dc_discharge_kw / max_c_rate) if max_c_rate > 0 else 0.0
        batt_kwh_inv_ratio = (proposed_inv_kw * inv_ratio_mult) if (proposed_inv_kw > 0 and inv_ratio_mult > 0) else 0.0

        if batt_sizing_mode.startswith("Direct Inverter Ratio") and batt_kwh_inv_ratio > 0:
            if batt_kwh_inv_ratio >= batt_kwh_power:
                req_batt_kwh = batt_kwh_inv_ratio
                batt_driver = f"Direct Package ({inv_ratio_profile})"
            else:
                req_batt_kwh = batt_kwh_power
                batt_driver = f"C-Rate Floor ({max_c_rate:g}C)"
        else:
            batt_criteria = {
                "Night/Outage Energy": batt_kwh_energy,
                f"C-Rate ({max_c_rate:g}C)": batt_kwh_power,
                f"Inv. Ratio ({inv_ratio_mult:g}x)": batt_kwh_inv_ratio,
            }
            batt_driver, req_batt_kwh = max(batt_criteria.items(), key=lambda kv: kv[1])
            if req_batt_kwh <= 0:
                batt_driver = "None"

        req_batt_ah = (req_batt_kwh * 1000.0) / batt_voltage if batt_voltage > 0 else 0.0
        pv_need = sp["total_day_kwh"] + (sp["backed_single_night_kwh"] / batt_eff if batt_eff > 0 else 0.0)
        pv_balance_delta = 0.0 if is_no_pv else (pv_daily_gen_kwh - pv_need)

    return {
        "name": scenario_name,
        "system_mode": system_mode,
        "running_kw": running_kw,
        "effective_kw": effective_kw,
        "peak_surge_kw": peak_surge_kw,
        "max_motor_surge_kw": max_motor_surge_kw,
        "daily_kwh": daily_kwh,
        "day_kwh": sp["total_day_kwh"],
        "evening_kwh": sp["backed_evening_kwh"],
        "late_night_kwh": sp["backed_late_night_kwh"],
        "cloud_buffer_kwh": sp["cloud_buffer_kwh"],
        "rec_inv_kva": rec_inv_kva,
        "proposed_inv_kw": proposed_inv_kw,
        "inv_driver": inv_driver,
        "installed_panels": installed_panels,
        "panel_watt": panel_watt,
        "installed_pv_kwp": installed_pv_kwp,
        "dc_ac_ratio": dc_ac_ratio,
        "pv_daily_gen_kwh": pv_daily_gen_kwh,
        "req_roof_m2": req_roof_m2,
        "mppt_feasible": feasible,
        "batt_kwh_energy": batt_kwh_energy,
        "batt_kwh_power": batt_kwh_power,
        "batt_15x": proposed_inv_kw * 1.5,
        "batt_20x": proposed_inv_kw * 2.0,
        "req_batt_kwh": req_batt_kwh,
        "req_batt_ah": req_batt_ah,
        "batt_voltage": batt_voltage,
        "batt_driver": batt_driver,
        "pv_balance_delta": pv_balance_delta,
        "is_no_pv": is_no_pv,
        "storage_hours": float(storage_hours),
        "raw_backup_kwh": float(sp["backup_required_kwh_raw"]),
        "est_grid_charge_h": (
            (req_batt_kwh * dod / min(proposed_inv_kw * 0.6, req_batt_kwh * 0.4))
            if (is_no_pv and req_batt_kwh > 0 and proposed_inv_kw > 0 and min(proposed_inv_kw * 0.6, req_batt_kwh * 0.4) > 0)
            else 0.0
        ),
    }


def detect_default_heavy_loads(
    loads_df: pd.DataFrame,
    heavy_kw_threshold: float = 3.0,
    heavy_surge_threshold: float = 2.5,
) -> list:
    if loads_df is None or loads_df.empty:
        return []
    heavy = []
    for _, row in loads_df.iterrows():
        name = str(row.get("Appliance", "")).strip()
        if not name:
            continue
        is_selected = bool(row.get("Select", False))
        unit_kw = float(row.get("Power (W)", 0.0)) / 1000.0
        surge = float(row.get("Surge", 1.0))
        is_chiller = "chiller" in name.lower()
        if (not is_selected) or is_chiller or (unit_kw >= heavy_kw_threshold and surge >= heavy_surge_threshold):
            if name not in heavy:
                heavy.append(name)
    return heavy


def build_scenario_comparison(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    heavy_load_names: list,
    vfd_surge_cap: float,
    include_ups_scenario: bool,
    ups_outage_hours: float,
    base_system_mode: str,
    panel_spec: dict,
    inverter_presets: list,
    psh: float,
    pr: float,
    diversity: float,
    pf: float,
    inv_eff: float,
    safety_margin: float,
    phase_share_ratio: float,
    inv_surge_factor: float,
    max_dc_ac_ratio: float,
    check_all_active_peak: bool,
    storage_hours: float,
    cloud_buffer_pct: float,
    dod: float,
    batt_eff: float,
    max_c_rate: float,
    batt_voltage: float,
    batt_sizing_mode: str,
    inv_ratio_mult: float,
    inv_ratio_profile: str,
    t_amb_min: float,
    t_amb_max: float,
    cell_temp_rise: float,
    area_factor: float,
    ac_phase_override: str = "Auto (from Meters)",
    include_vfd_scenario: bool = False,
) -> tuple[pd.DataFrame, list[dict], dict]:
    heavy_set = {str(x).strip() for x in (heavy_load_names or [])}
    pv_mode = "Off-Grid (All Loads)" if base_system_mode == "Off-Grid (All Loads)" else "Hybrid (Backup Critical Loads)"

    # Scenario A: Optimized / Essential Backup (heavy loads kept on Grid-Only)
    df_a = loads_df.copy()
    if heavy_set and not df_a.empty:
        mask_h = df_a["Appliance"].astype(str).str.strip().isin(heavy_set)
        df_a.loc[mask_h, "Select"] = False
        df_a.loc[mask_h, "Critical"] = False

    # Scenario B: Full Load - Direct-On-Line (DOL) starting
    df_b = loads_df.copy()
    if heavy_set and not df_b.empty:
        mask_h = df_b["Appliance"].astype(str).str.strip().isin(heavy_set)
        df_b.loc[mask_h, "Select"] = True
        df_b.loc[mask_h, "Critical"] = True

    common_kwargs = dict(
        meters_df=meters_df,
        panel_spec=panel_spec,
        inverter_presets=inverter_presets,
        psh=psh,
        pr=pr,
        diversity=diversity,
        pf=pf,
        inv_eff=inv_eff,
        safety_margin=safety_margin,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
        max_dc_ac_ratio=max_dc_ac_ratio,
        check_all_active_peak=check_all_active_peak,
        cloud_buffer_pct=cloud_buffer_pct,
        dod=dod,
        batt_eff=batt_eff,
        max_c_rate=max_c_rate,
        batt_voltage=batt_voltage,
        batt_sizing_mode=batt_sizing_mode,
        inv_ratio_mult=inv_ratio_mult,
        inv_ratio_profile=inv_ratio_profile,
        t_amb_min=t_amb_min,
        t_amb_max=t_amb_max,
        cell_temp_rise=cell_temp_rise,
        area_factor=area_factor,
        ac_phase_override=ac_phase_override,
    )

    res_a = _evaluate_single_scenario(
        scenario_name="Scenario A: Optimized (Grid-Only Heavy)",
        loads_df=df_a,
        system_mode=pv_mode,
        storage_hours=storage_hours,
        **common_kwargs,
    )
    res_b = _evaluate_single_scenario(
        scenario_name="Scenario B: Full Load (DOL Start)",
        loads_df=df_b,
        system_mode=pv_mode,
        storage_hours=storage_hours,
        **common_kwargs,
    )

    results = [res_a, res_b]
    res_c = None

    if include_vfd_scenario:
        df_c = df_b.copy()
        if not df_c.empty:
            mask_vfd = (
                df_c["Appliance"].astype(str).str.strip().isin(heavy_set)
                | ((df_c["Power (W)"] >= 1500.0) & (df_c["Surge"] > vfd_surge_cap))
            )
            df_c.loc[mask_vfd, "Surge"] = df_c.loc[mask_vfd, "Surge"].clip(upper=vfd_surge_cap)

        res_c = _evaluate_single_scenario(
            scenario_name=f"Scenario C: Full Load (Soft-Start/VFD <= {vfd_surge_cap:g}x)",
            loads_df=df_c,
            system_mode=pv_mode,
            storage_hours=storage_hours,
            **common_kwargs,
        )
        results.append(res_c)

    # Prioritized order: key executive sizing KPIs on top
    metric_specs = [
        ("Proposed Commercial Inverter (kW)", lambda r: f"{r['proposed_inv_kw']:g} kW (Min: {r['rec_inv_kva']:.2f} kVA)"),
        ("Installed PV Array", lambda r: f"{r['installed_panels']} x {r['panel_watt']:g}W = {r['installed_pv_kwp']:.2f} kWp"),
        ("Recommended Battery Capacity", lambda r: f"{r['req_batt_kwh']:.1f} kWh ({r['req_batt_ah']:.0f} Ah @ {r['batt_voltage']:g}V)"),
        ("Daily Energy Consumption (kWh/d)", lambda r: f"{r['daily_kwh']:.1f} kWh/day"),
        ("PV Daily Generation & DC/AC", lambda r: f"{r['pv_daily_gen_kwh']:.1f} kWh/d (DC/AC: {r['dc_ac_ratio']:.2f})"),
        ("Required Roof Area (m2)", lambda r: f"{r['req_roof_m2']:.1f} m2"),
        ("Connected / Diversified Load (kW)", lambda r: f"{r['running_kw']:.2f} / {r['effective_kw']:.2f} kW"),
        ("System Peak w/ Surge (kW)", lambda r: f"{r['peak_surge_kw']:.2f} kW (Motor Max: {r['max_motor_surge_kw']:.1f} kW)"),
        ("Inverter Governing Criterion", lambda r: r["inv_driver"]),
        ("Battery Governing Criterion", lambda r: r["batt_driver"]),
        ("Battery Energy vs. 1.5x / 2x Inv.", lambda r: f"E={r['batt_kwh_energy']:.1f} | 1.5x={r['batt_15x']:.1f} | 2x={r['batt_20x']:.1f} kWh"),
        ("Day / Evening(18-24) / Late(00-06)", lambda r: f"{r['day_kwh']:.1f} / {r['evening_kwh']:.1f} / {r['late_night_kwh']:.1f} kWh"),
        ("PV Day + Recharge Balance", lambda r: f"{r['pv_balance_delta']:+.1f} kWh/d"),
        ("MPPT String Layout Status", lambda r: "Feasible" if r["mppt_feasible"] else "Check MPPT Limits"),
        ("System Architecture", lambda r: r["system_mode"]),
    ]

    matrix_rows = []
    for label, fn in metric_specs:
        row = {"Design Metric": label}
        for r in results:
            row[r["name"]] = fn(r)
        matrix_rows.append(row)

    comparison_df = pd.DataFrame(matrix_rows)

    summary_parts = [
        f"Opt(A)={res_a['proposed_inv_kw']:g}kW / {res_a['installed_pv_kwp']:.1f}kWp / {res_a['req_batt_kwh']:.1f}kWh",
        f"Full-DOL(B)={res_b['proposed_inv_kw']:g}kW / {res_b['installed_pv_kwp']:.1f}kWp / {res_b['req_batt_kwh']:.1f}kWh",
    ]
    if res_c is not None:
        summary_parts.append(
            f"Full-VFD(C)={res_c['proposed_inv_kw']:g}kW / {res_c['installed_pv_kwp']:.1f}kWp / {res_c['req_batt_kwh']:.1f}kWh"
        )

    meta = {
        "heavy_loads": sorted(heavy_set),
        "include_vfd": bool(include_vfd_scenario),
        "inv_saved_a_vs_b_kw": res_b["proposed_inv_kw"] - res_a["proposed_inv_kw"],
        "inv_saved_c_vs_b_kw": (res_b["proposed_inv_kw"] - res_c["proposed_inv_kw"]) if res_c is not None else 0.0,
        "batt_saved_a_vs_b_kwh": res_b["req_batt_kwh"] - res_a["req_batt_kwh"],
        "pv_saved_a_vs_b_kwp": res_b["installed_pv_kwp"] - res_a["installed_pv_kwp"],
        "b_inv_driver": res_b["inv_driver"],
        "summary_line": " | ".join(summary_parts),
    }
    return comparison_df, results, meta


def build_ups_scenario_comparison(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    heavy_load_names: list,
    ups_short_hours: float,
    ups_long_hours: float,
    include_vfd_scenario: bool,
    vfd_surge_cap: float,
    panel_spec: dict,
    inverter_presets: list,
    psh: float,
    pr: float,
    diversity: float,
    pf: float,
    inv_eff: float,
    safety_margin: float,
    phase_share_ratio: float,
    inv_surge_factor: float,
    max_dc_ac_ratio: float,
    check_all_active_peak: bool,
    dod: float,
    batt_eff: float,
    max_c_rate: float,
    batt_voltage: float,
    batt_sizing_mode: str,
    inv_ratio_mult: float,
    inv_ratio_profile: str,
    t_amb_min: float,
    t_amb_max: float,
    cell_temp_rise: float,
    area_factor: float,
    ac_phase_override: str = "Auto (from Meters)",
) -> tuple[pd.DataFrame, list[dict], dict]:
    """Build 3 to 4 independent UPS-Only (No PV, Grid-Charged) scenarios."""
    heavy_set = {str(x).strip() for x in (heavy_load_names or [])}
    ups_mode = "Backup Only / UPS (No PV)"

    # Essential loads (heavy loads remain on grid only)
    df_ess = loads_df.copy()
    if heavy_set and not df_ess.empty:
        mask_h = df_ess["Appliance"].astype(str).str.strip().isin(heavy_set)
        df_ess.loc[mask_h, "Select"] = False
        df_ess.loc[mask_h, "Critical"] = False

    # Full loads (including heavy loads on UPS)
    df_full_dol = loads_df.copy()
    if heavy_set and not df_full_dol.empty:
        mask_h = df_full_dol["Appliance"].astype(str).str.strip().isin(heavy_set)
        df_full_dol.loc[mask_h, "Select"] = True
        df_full_dol.loc[mask_h, "Critical"] = True

    common_kwargs = dict(
        meters_df=meters_df,
        system_mode=ups_mode,
        panel_spec=panel_spec,
        inverter_presets=inverter_presets,
        psh=psh,
        pr=pr,
        diversity=diversity,
        pf=pf,
        inv_eff=inv_eff,
        safety_margin=safety_margin,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
        max_dc_ac_ratio=max_dc_ac_ratio,
        check_all_active_peak=check_all_active_peak,
        cloud_buffer_pct=0.0,
        dod=dod,
        batt_eff=batt_eff,
        max_c_rate=max_c_rate,
        batt_voltage=batt_voltage,
        batt_sizing_mode=batt_sizing_mode,
        inv_ratio_mult=inv_ratio_mult,
        inv_ratio_profile=inv_ratio_profile,
        t_amb_min=t_amb_min,
        t_amb_max=t_amb_max,
        cell_temp_rise=cell_temp_rise,
        area_factor=area_factor,
        ac_phase_override=ac_phase_override,
    )

    u1 = _evaluate_single_scenario(
        scenario_name=f"UPS-1: Economy Essential ({ups_short_hours:g}h)",
        loads_df=df_ess,
        storage_hours=ups_short_hours,
        **common_kwargs,
    )
    u2 = _evaluate_single_scenario(
        scenario_name=f"UPS-2: Comfort Essential ({ups_long_hours:g}h)",
        loads_df=df_ess,
        storage_hours=ups_long_hours,
        **common_kwargs,
    )
    u3 = _evaluate_single_scenario(
        scenario_name=f"UPS-3: Full Load DOL ({ups_short_hours:g}h)",
        loads_df=df_full_dol,
        storage_hours=ups_short_hours,
        **common_kwargs,
    )

    results = [u1, u2, u3]
    u4 = None

    if include_vfd_scenario:
        df_full_vfd = df_full_dol.copy()
        if not df_full_vfd.empty:
            mask_vfd = (
                df_full_vfd["Appliance"].astype(str).str.strip().isin(heavy_set)
                | ((df_full_vfd["Power (W)"] >= 1500.0) & (df_full_vfd["Surge"] > vfd_surge_cap))
            )
            df_full_vfd.loc[mask_vfd, "Surge"] = df_full_vfd.loc[mask_vfd, "Surge"].clip(upper=vfd_surge_cap)

        u4 = _evaluate_single_scenario(
            scenario_name=f"UPS-4: Full Load Soft-Start/VFD ({ups_short_hours:g}h)",
            loads_df=df_full_vfd,
            storage_hours=ups_short_hours,
            **common_kwargs,
        )
        results.append(u4)

    # Prioritized order: top KPIs first
    ups_metric_specs = [
        ("Proposed Commercial Inverter (kW)", lambda r: f"{r['proposed_inv_kw']:g} kW (Min: {r['rec_inv_kva']:.2f} kVA)"),
        ("Recommended Battery Capacity", lambda r: f"{r['req_batt_kwh']:.1f} kWh ({r['req_batt_ah']:.0f} Ah @ {r['batt_voltage']:g}V)"),
        ("Outage Duration Covered (h)", lambda r: f"{r['storage_hours']:g} hours (Grid-Charged, No PV)"),
        ("Daily Energy Consumption (kWh/d)", lambda r: f"{r['daily_kwh']:.1f} kWh/day"),
        ("Outage Energy Need (Raw AC)", lambda r: f"{r['raw_backup_kwh']:.1f} kWh"),
        ("Connected / Diversified Load (kW)", lambda r: f"{r['running_kw']:.2f} / {r['effective_kw']:.2f} kW"),
        ("System Peak w/ Surge (kW)", lambda r: f"{r['peak_surge_kw']:.2f} kW (Motor Max: {r['max_motor_surge_kw']:.1f} kW)"),
        ("Inverter Governing Criterion", lambda r: r["inv_driver"]),
        ("Battery Governing Criterion", lambda r: r["batt_driver"]),
        ("Battery Energy vs. 1.5x / 2x Inv.", lambda r: f"E={r['batt_kwh_energy']:.1f} | 1.5x={r['batt_15x']:.1f} | 2x={r['batt_20x']:.1f} kWh"),
        ("Est. Grid Recharge Time", lambda r: f"~{r['est_grid_charge_h']:.1f} h" if r["est_grid_charge_h"] > 0 else "-"),
        ("System Architecture", lambda r: r["system_mode"]),
    ]

    rows = []
    for label, fn in ups_metric_specs:
        row = {"Design Metric": label}
        for r in results:
            row[r["name"]] = fn(r)
        rows.append(row)

    ups_df = pd.DataFrame(rows)
    summary_parts = [
        f"UPS-1({ups_short_hours:g}h)={u1['proposed_inv_kw']:g}kW/{u1['req_batt_kwh']:.1f}kWh",
        f"UPS-2({ups_long_hours:g}h)={u2['proposed_inv_kw']:g}kW/{u2['req_batt_kwh']:.1f}kWh",
        f"UPS-3(Full-DOL)={u3['proposed_inv_kw']:g}kW/{u3['req_batt_kwh']:.1f}kWh",
    ]
    if u4 is not None:
        summary_parts.append(f"UPS-4(Full-VFD)={u4['proposed_inv_kw']:g}kW/{u4['req_batt_kwh']:.1f}kWh")

    ups_meta = {
        "short_hours": float(ups_short_hours),
        "long_hours": float(ups_long_hours),
        "include_vfd": bool(include_vfd_scenario),
        "inv_saved_u1_vs_u3_kw": u3["proposed_inv_kw"] - u1["proposed_inv_kw"],
        "inv_saved_u4_vs_u3_kw": (u3["proposed_inv_kw"] - u4["proposed_inv_kw"]) if u4 is not None else 0.0,
        "batt_saved_u1_vs_u3_kwh": u3["req_batt_kwh"] - u1["req_batt_kwh"],
        "summary_line": " | ".join(summary_parts),
    }
    return ups_df, results, ups_meta


def build_excel_report(
    summary_metrics_df: pd.DataFrame,
    loads_df: pd.DataFrame,
    mppt_df: pd.DataFrame,
    meter_summary_df: pd.DataFrame,
    phase_df: pd.DataFrame,
    cable_df: pd.DataFrame,
    prot_df: pd.DataFrame,
    scenario_df: pd.DataFrame | None = None,
    chart_images: dict[str, bytes] | None = None,
    ups_scenario_df: pd.DataFrame | None = None,
) -> bytes:
    output = BytesIO()
    sheets = {
        "Design Summary": summary_metrics_df,
        "Scenario Comparison": scenario_df,
    }
    if ups_scenario_df is not None and not ups_scenario_df.empty:
        sheets["UPS Scenarios (No PV)"] = ups_scenario_df
    sheets.update({
        "Loads & PinLock": loads_df,
        "MPPT Stringing": mppt_df,
        "Meters & Phases": meter_summary_df,
        "Per-Phase (R-S-T)": phase_df,
        "Cables": cable_df,
        "Protection (BoS)": prot_df,
    })

    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_name = sheet_name[:31]
            out_df = pd.DataFrame({"Info": ["No data"]}) if (df is None or df.empty) else df
            out_df.to_excel(writer, sheet_name=safe_name, index=False)

            ws = writer.sheets[safe_name]
            ws.freeze_panes = "A2"
            for col_idx, col_name in enumerate(out_df.columns, start=1):
                cell = ws.cell(row=1, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                max_len = max(
                    [len(str(col_name))] + [len(str(v)) for v in out_df[col_name].tolist()]
                )
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 48)

        if chart_images:
            try:
                from openpyxl.drawing.image import Image as XLImage
                ws_charts = writer.book.create_sheet(title="Visual Charts", index=1)
                ws_charts.views.sheetView[0].showGridLines = False
                ws_charts.column_dimensions["A"].width = 4
                ws_charts.column_dimensions["B"].width = 115

                cur_row = 2
                for chart_title, png_bytes in chart_images.items():
                    if not png_bytes:
                        continue
                    title_cell = ws_charts.cell(row=cur_row, column=2, value=str(chart_title))
                    title_cell.fill = header_fill
                    title_cell.font = Font(color="FFFFFF", bold=True, size=11)
                    title_cell.alignment = Alignment(horizontal="left", vertical="center")
                    ws_charts.row_dimensions[cur_row].height = 24

                    img = XLImage(BytesIO(png_bytes))
                    target_w = 760
                    if img.width and img.width > target_w:
                        scale = target_w / float(img.width)
                        img.width = int(round(img.width * scale))
                        img.height = int(round(img.height * scale))
                    ws_charts.add_image(img, f"B{cur_row + 1}")
                    rows_used = max(18, int(math.ceil((img.height or 360) / 19.5)) + 3)
                    cur_row += rows_used
            except Exception:
                pass

    output.seek(0)
    return output.getvalue()
