from collections import Counter
from io import BytesIO
import json
import math
from pathlib import Path
import pandas as pd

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
AC_BREAKER_RATINGS = [10, 16, 20, 25, 32, 40, 50, 63, 80, 100, 125, 160, 200, 250]
DC_BATT_BREAKER_RATINGS = [32, 40, 50, 63, 80, 100, 125, 160, 200, 250, 315, 400]
RCD_RATINGS = [25, 40, 63, 80, 100, 125]


def load_catalog_data(json_path: Path) -> dict:
    with json_path.open("r", encoding="utf-8") as f:
        return json.load(f)


def get_default_meters() -> pd.DataFrame:
    return pd.DataFrame([
        {"Meter": "Meter 1 (Main Villa)", "Phase": "3P", "Amps": 25, "ATS": True},
        {"Meter": "Meter 2 (Pool / Yard)", "Phase": "1P", "Amps": 32, "ATS": False},
    ])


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
        if r >= required_val:
            return r
    return ratings[-1]


def select_cable(min_s_vd: float, req_amps: float, ampacity_map: dict, max_single_size: float = 95.0):
    sizes = sorted(s for s in ampacity_map if s <= max_single_size)
    for runs in range(1, 5):
        for s in sizes:
            if (runs * s) >= min_s_vd and (runs * ampacity_map[s]) >= req_amps:
                return runs, s, runs * ampacity_map[s]
    largest = sizes[-1]
    runs = max(1, math.ceil(max(min_s_vd / largest, req_amps / ampacity_map[largest])))
    return runs, largest, runs * ampacity_map[largest]


def format_cable_label(runs: int, size_mm2: float, cores_desc: str, material: str) -> str:
    size_str = f"{size_mm2:g}"
    prefix = f"{runs} x " if runs > 1 else ""
    return f"{prefix}({cores_desc} x {size_str} mm²) {material}"


def balance_loads(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    diversity: float,
    pf: float,
    phase_share_ratio: float,
    selected_3p_inv_kw: float,
    safety_margin: float,
    off_grid_mode: bool,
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
        is_crit = bool(item["Critical"])
        pin_meter = str(item["Pin Meter"]) if "Pin Meter" in item and pd.notna(item["Pin Meter"]) else "Auto"
        pin_phase = str(item["Pin Phase"]) if "Pin Phase" in item and pd.notna(item["Pin Phase"]) else "Auto"
        is_pinned = (pin_meter != "Auto") or (pin_phase != "Auto")

        if load_phase == "3P":
            total_kw = (qty * power_w * diversity) / 1000.0
            if total_kw <= 0:
                continue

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
                target_3p["3P Items"].append(f"[Pinned] {app_name} ({total_kw:.2f} kW)")
            else:
                free_loads_3p.append({
                    "Appliance": app_name,
                    "Total kW": total_kw,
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
        target["3P Items"].append(f"{item['Appliance']} ({load_kw:.2f} kW)")

    free_units_1p.sort(key=lambda x: (x["Critical"], x["Unit kW"]), reverse=True)
    for unit in free_units_1p:
        u_kw = unit["Unit kW"]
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

                if m["Phase"] == "3P":
                    sim = dict(m["Phase kW"])
                    sim[p] = new_kw
                    imb = calc_imbalance_pct(sim)
                else:
                    imb = 0.0

                score = (inv_phase_ov, inv_total_ov, breaker_ov, util_ratio, imb)
                if best_score is None or score < best_score:
                    best_score = score
                    best_choice = (m, p)

        target_m, target_p = best_choice
        target_m["Phase kW"][target_p] += u_kw
        target_m["Phase Items"][target_p].append(unit["Appliance"])

    summary_rows = []
    phase_rows = []
    max_req_3p_inv_kw = 0.0

    for m in meters:
        total_kw = sum(m["Phase kW"].values())
        max_phase_kw = max(m["Phase kW"].values())
        max_phase_amps = kw_to_amps(max_phase_kw, pf)
        total_util = (total_kw / m["Total Breaker Max kW"] * 100.0) if m["Total Breaker Max kW"] > 0 else 0.0

        if m["Phase"] == "3P":
            imb_pct = calc_imbalance_pct(m["Phase kW"])
            imb_display = f"{imb_pct:.1f}%"
            req_inv_unbal = max(total_kw, max_phase_kw / phase_share_ratio) * safety_margin if phase_share_ratio > 0 else 0.0
            if m["ATS"] or off_grid_mode:
                max_req_3p_inv_kw = max(max_req_3p_inv_kw, req_inv_unbal)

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

            min_inv_display = f"{req_inv_unbal:.2f} kW" if (m["ATS"] or off_grid_mode) else "-"

            for p in ("R", "S", "T"):
                p_kw = m["Phase kW"][p]
                p_amps = kw_to_amps(p_kw, pf)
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
                    "Current (A)": round(p_amps, 1),
                    "Breaker Limit (A)": m["Amps"],
                    "Inv Phase Cap (kW)": inv_cap_str,
                    "Breaker Util (%)": round(p_util, 1),
                    "Assigned Loads": items_str,
                })
        else:
            imb_display = "-"
            min_inv_display = f"{(total_kw * safety_margin):.2f} kW" if (m["ATS"] or off_grid_mode) else "-"
            status = "Breaker Overload" if max_phase_amps > m["Amps"] else "OK"
            p_kw = m["Phase kW"]["L"]
            p_amps = kw_to_amps(p_kw, pf)
            phase_rows.append({
                "Meter": m["Meter"],
                "Phase": "L (1P)",
                "Load (kW)": round(p_kw, 2),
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
            "Min Inverter (Unbal.)": min_inv_display,
            "Status": status,
        })

    return pd.DataFrame(summary_rows), pd.DataFrame(phase_rows), unassigned, max_req_3p_inv_kw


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
        return 1, max(1, req_panels), False

    max_total_strings = num_mppts * max_str_per_mppt
    effective_min = min(n_min, n_max)
    best = None

    for total_str in range(1, max_total_strings + 1):
        p_per_s = max(effective_min, math.ceil(req_panels / total_str))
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
                critical_issues.append(f"MPPT {idx + 1}: Cold Voc ({str_voc_cold:.1f} V) exceeds inverter max DC voltage ({inv_vdc_max:.0f} V).")
            if mppt_isc > mppt_isc_max:
                flags.append("Isc > Limit")
                critical_issues.append(f"MPPT {idx + 1}: Short-circuit current ({mppt_isc:.1f} A) exceeds MPPT Isc limit ({mppt_isc_max:.1f} A).")
            if n_str > max_str_per_mppt:
                flags.append("Too Many Strings")
            if str_vmp_hot < mppt_vmin:
                flags.append("Vmp Low (Summer)")
                warnings.append(f"MPPT {idx + 1}: Hot Vmp ({str_vmp_hot:.1f} V) drops below MPPT Vmin ({mppt_vmin:.0f} V).")
            if str_vmp_cold > mppt_vmax:
                flags.append("Vmp High (Winter)")
                warnings.append(f"MPPT {idx + 1}: Cold Vmp ({str_vmp_cold:.1f} V) exceeds MPPT Vmax ({mppt_vmax:.0f} V).")
            if mppt_imp > mppt_imp_max:
                flags.append("Imp Clipping")
                warnings.append(f"MPPT {idx + 1}: Operating current ({mppt_imp:.1f} A) exceeds MPPT Imp limit ({mppt_imp_max:.1f} A) — minor clipping.")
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

    if installed_panels > 0 and panels_per_string > 0:
        str_voc_cold = panels_per_string * v_bounds["voc_cold"]
        str_vmp_hot = panels_per_string * v_bounds["vmp_hot"]
        gpv_fuse_a = pick_standard_rating(1.5 * panel_isc, GPV_FUSE_RATINGS)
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
            "Parallel Runs": dc_runs,
            "Circuit Multiplier": total_strings,
            "Recommended Cable": format_cable_label(dc_runs, dc_size, "2 x 1", "Cu Solar (H1Z2Z2-K)"),
            "Cable Ampacity (A)": round(dc_ampacity, 1),
            "Actual VD (%)": round(dc_actual_vd, 2),
            "VD Limit (%)": dc_max_vd_pct,
        })

        fuse_req_note = "Mandatory (>=3 parallel strings/MPPT)" if max_str_on_one_mppt >= 3 else "Optional (<=2 strings/MPPT), good for isolation"
        prot_rows.append({
            "Device": "DC String Fuse (gPV)",
            "Location": "DC Combiner / String Input",
            "Specification": f"{gpv_fuse_a} A / {gpv_fuse_v} V DC (2-Pole +/-)",
            "Qty": f"{total_strings} sets",
            "Unit Count": total_strings,
            "Notes": fuse_req_note,
        })

        spd_count = active_mppts * 2 if dc_len_m > 10.0 else active_mppts
        spd_qty_note = f"{spd_count} pcs (Roof + Inverter)" if dc_len_m > 10.0 else f"{spd_count} pcs (Inverter side)"
        if dc_len_m > 10.0:
            bos_notes.append(f"DC cable run ({dc_len_m:.0f} m) exceeds 10 m: install a second DC SPD set close to the PV array.")

        prot_rows.append({
            "Device": f"DC SPD ({spd_class})",
            "Location": "Each Active MPPT Input",
            "Specification": f"Ucpv >= {dc_spd_v} V DC (3-Pole Y-config)",
            "Qty": spd_qty_note,
            "Unit Count": spd_count,
            "Notes": f"Sized for Cold Voc = {str_voc_cold:.1f} V",
        })

    if system_mode != "On-Grid (No Battery)" and backup_peak_kw > 0 and batt_voltage > 0 and inv_eff > 0:
        batt_max_amps = (backup_peak_kw * 1000.0) / (inv_eff * batt_voltage)
        batt_breaker_a = pick_standard_rating(1.25 * batt_max_amps, DC_BATT_BREAKER_RATINGS)
        batt_v_rating = 600 if batt_voltage >= 200 else 80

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
            "Parallel Runs": b_runs,
            "Circuit Multiplier": 1,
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
            "Unit Count": 1,
            "Notes": f"Max continuous discharge: {batt_max_amps:.1f} A",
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
            ac_actual_vd = ((math.sqrt(3) * ac_len_m * i_ac_bal * ac_rho * pf) / (ac_runs * ac_size)) / 400.0 * 100.0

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
            "Parallel Runs": ac_runs,
            "Circuit Multiplier": 1,
            "Recommended Cable": format_cable_label(ac_runs, ac_size, cores_desc, mat_short),
            "Cable Ampacity (A)": round(ac_ampacity, 1),
            "Actual VD (%)": round(ac_actual_vd, 2),
            "VD Limit (%)": ac_max_vd_pct,
        })

        breaker_kind = "MCB (Curve C)" if ac_mcb_a <= 63 else "MCCB"
        mcb_count = 2 if system_mode == "Hybrid (Backup Critical Loads)" else 1
        prot_rows.append({
            "Device": f"AC {breaker_kind}",
            "Location": "AC Distribution / Inverter Output",
            "Specification": f"{ac_mcb_a} A / {poles_str}",
            "Qty": f"{mcb_count} pcs" if mcb_count > 1 else "1 pc",
            "Unit Count": mcb_count,
            "Notes": f"Coordinated with cable Iz = {ac_ampacity:.0f} A",
        })

        prot_rows.append({
            "Device": "AC RCD (Inverter Feeder)",
            "Location": "Grid / Inverter AC Side",
            "Specification": f"{rcd_spec_a} A / 100–300 mA / Type A ({poles_str})",
            "Qty": "1 pc",
            "Unit Count": 1,
            "Notes": "Higher sensitivity avoids PV leakage nuisance trips (Type B if no internal 6mA RCMU)",
        })

        prot_rows.append({
            "Device": "AC RCD (Load / Backup)",
            "Location": "Critical Loads / EPS Sub-Panel",
            "Specification": f"{rcd_spec_a} A / 30 mA / Type A ({poles_str})",
            "Qty": "1 pc",
            "Unit Count": 1,
            "Notes": "30 mA required for personnel electric-shock protection",
        })

        prot_rows.append({
            "Device": f"AC SPD ({spd_class})",
            "Location": "Main AC Distribution Panel",
            "Specification": f"Uc = 275–320 V AC / In >= 20 kA ({poles_str})",
            "Qty": "1 pc",
            "Unit Count": 1,
            "Notes": "Install with short PE grounding lead (<= 0.5 m)",
        })

    return pd.DataFrame(cable_rows), pd.DataFrame(prot_rows), bos_notes


def calc_cost_and_roi(
    installed_panels: int,
    installed_pv_kwp: float,
    price_per_panel: float,
    selected_3p_inv_kw: float,
    rec_inv_kva: float,
    pf: float,
    inv_base_cost: float,
    inv_cost_per_kw: float,
    system_mode: str,
    num_packs: int,
    price_per_batt_module: float,
    cable_df: pd.DataFrame,
    price_pv_cable_m: float,
    price_batt_cable_m: float,
    price_ac_cable_m: float,
    prot_df: pd.DataFrame,
    price_fuse: float,
    price_spd: float,
    price_breaker: float,
    price_rcd: float,
    structure_install_pct: float,
    panel_panel_misc_cost: float,
    psh: float,
    pr: float,
    degradation_pct: float,
    tariff_per_kwh: float,
    export_tariff_per_kwh: float,
    self_consumption_pct: float,
    backup_daily_kwh: float,
    design_daily_kwh: float,
    tariff_escalation_pct: float,
    discount_rate_pct: float,
    project_years: int,
):
    pv_cost = installed_panels * price_per_panel
    effective_inv_kw = selected_3p_inv_kw if selected_3p_inv_kw > 0 else (rec_inv_kva * pf)
    inv_cost = (inv_base_cost + effective_inv_kw * inv_cost_per_kw) if effective_inv_kw > 0 else 0.0
    batt_cost = (num_packs * price_per_batt_module) if system_mode != "On-Grid (No Battery)" else 0.0

    total_cable_cost = 0.0
    if not cable_df.empty:
        for _, r in cable_df.iterrows():
            circuit = str(r["Circuit"])
            run_len = float(r["Length (m)"]) * 2.0
            parallel_runs = int(r["Parallel Runs"])
            mult = int(r["Circuit Multiplier"])
            total_meters = run_len * parallel_runs * mult
            if "PV String" in circuit:
                rate = price_pv_cable_m
            elif "Battery" in circuit:
                rate = price_batt_cable_m
            else:
                rate = price_ac_cable_m
            total_cable_cost += total_meters * rate

    total_prot_cost = 0.0
    if not prot_df.empty:
        for _, r in prot_df.iterrows():
            dev = str(r["Device"])
            cnt = int(r["Unit Count"])
            if "Fuse" in dev:
                rate = price_fuse
            elif "SPD" in dev:
                rate = price_spd
            elif "RCD" in dev:
                rate = price_rcd
            else:
                rate = price_breaker
            total_prot_cost += cnt * rate

    equip_subtotal = pv_cost + inv_cost + batt_cost + total_cable_cost + total_prot_cost
    struct_install_cost = equip_subtotal * (structure_install_pct / 100.0)
    total_capex = equip_subtotal + struct_install_cost + panel_panel_misc_cost

    bom_rows = [
        {"Category": "PV Modules", "Basis": f"{installed_panels} panels ({installed_pv_kwp:.2f} kWp)", "Cost": round(pv_cost, 2)},
        {"Category": "Inverter", "Basis": f"~{effective_inv_kw:.2f} kW rated", "Cost": round(inv_cost, 2)},
        {"Category": "Battery Bank", "Basis": f"{num_packs if system_mode != 'On-Grid (No Battery)' else 0} modules", "Cost": round(batt_cost, 2)},
        {"Category": "DC & AC Cables", "Basis": f"{len(cable_df)} circuit groups (round-trip)", "Cost": round(total_cable_cost, 2)},
        {"Category": "Protection & BoS", "Basis": f"{int(prot_df['Unit Count'].sum()) if not prot_df.empty else 0} protection units", "Cost": round(total_prot_cost, 2)},
        {"Category": "Mounting & Installation", "Basis": f"{structure_install_pct:.0f}% of equipment subtotal", "Cost": round(struct_install_cost, 2)},
        {"Category": "Combiner Box & Misc.", "Basis": "Fixed BoS allowance", "Cost": round(panel_panel_misc_cost, 2)},
    ]
    bom_df = pd.DataFrame(bom_rows)

    annual_gen_y1_kwh = installed_pv_kwp * psh * pr * 365.0

    if system_mode == "Off-Grid (All Loads)":
        eff_self_cons = 1.0
    elif system_mode == "Hybrid (Backup Critical Loads)":
        ratio_est = (backup_daily_kwh / design_daily_kwh) if design_daily_kwh > 0 else 0.5
        eff_self_cons = min(0.95, max(self_consumption_pct / 100.0, 0.35 + 0.50 * min(1.0, ratio_est)))
    else:
        eff_self_cons = self_consumption_pct / 100.0

    self_kwh_y1 = annual_gen_y1_kwh * eff_self_cons
    export_kwh_y1 = annual_gen_y1_kwh * (1.0 - eff_self_cons)
    annual_savings_y1 = (self_kwh_y1 * tariff_per_kwh) + (export_kwh_y1 * export_tariff_per_kwh)
    monthly_savings_y1 = annual_savings_y1 / 12.0

    simple_payback_yrs = (total_capex / annual_savings_y1) if annual_savings_y1 > 0 else float("inf")

    deg_rate = degradation_pct / 100.0
    esc_rate = tariff_escalation_pct / 100.0
    disc_rate = discount_rate_pct / 100.0

    cum_simple = -total_capex
    cum_disc = -total_capex
    disc_payback_yrs = None
    prev_cum_disc = -total_capex

    cashflow_rows = []
    for yr in range(1, project_years + 1):
        gen_yr = annual_gen_y1_kwh * ((1.0 - deg_rate) ** (yr - 1))
        tariff_yr = tariff_per_kwh * ((1.0 + esc_rate) ** (yr - 1))
        exp_tariff_yr = export_tariff_per_kwh * ((1.0 + esc_rate) ** (yr - 1))
        sav_yr = (gen_yr * eff_self_cons * tariff_yr) + (gen_yr * (1.0 - eff_self_cons) * exp_tariff_yr)
        disc_sav_yr = sav_yr / ((1.0 + disc_rate) ** yr)

        cum_simple += sav_yr
        cum_disc += disc_sav_yr

        if disc_payback_yrs is None and cum_disc >= 0 and disc_sav_yr > 0:
            frac = (-prev_cum_disc) / disc_sav_yr
            disc_payback_yrs = (yr - 1) + min(1.0, max(0.0, frac))
        prev_cum_disc = cum_disc

        cashflow_rows.append({
            "Year": yr,
            "Generation (kWh)": round(gen_yr, 0),
            "Annual Savings": round(sav_yr, 2),
            "Cumulative Savings": round(cum_simple, 2),
            "Discounted Cum. CF": round(cum_disc, 2),
        })

    total_lifetime_savings = sum(r["Annual Savings"] for r in cashflow_rows)
    net_profit_lifetime = total_lifetime_savings - total_capex
    roi_pct = (net_profit_lifetime / total_capex * 100.0) if total_capex > 0 else 0.0

    return {
        "total_capex": total_capex,
        "bom_df": bom_df,
        "annual_gen_y1_kwh": annual_gen_y1_kwh,
        "eff_self_cons_pct": eff_self_cons * 100.0,
        "monthly_savings_y1": monthly_savings_y1,
        "annual_savings_y1": annual_savings_y1,
        "simple_payback_yrs": simple_payback_yrs,
        "disc_payback_yrs": disc_payback_yrs,
        "total_lifetime_savings": total_lifetime_savings,
        "net_profit_lifetime": net_profit_lifetime,
        "roi_pct": roi_pct,
        "cashflow_df": pd.DataFrame(cashflow_rows),
    }


def evaluate_scenario(
    name: str,
    mode: str,
    autonomy_d: float,
    fixed_packs: int,
    fixed_3p_inv: float,
    self_cons_override: float,
    active_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    diversity: float,
    pf: float,
    phase_share_ratio: float,
    safety_margin: float,
    design_daily_kwh: float,
    effective_kw: float,
    peak_surge_kw: float,
    psh: float,
    pr: float,
    panel_watt: float,
    panel_imp: float,
    panel_isc: float,
    v_bounds: dict,
    num_mppts_int: int,
    max_str_int: int,
    mppt_imp_max: float,
    mppt_isc_max: float,
    dod: float,
    batt_eff: float,
    inv_eff: float,
    batt_voltage: float,
    pack_kwh: float,
    max_c_rate: float,
    dc_len_m: float,
    dc_max_vd_pct: float,
    batt_len_m: float,
    batt_max_vd_pct: float,
    ac_is_3p: bool,
    ac_len_m: float,
    ac_max_vd_pct: float,
    ac_conductor: str,
    has_lps: bool,
    price_per_panel: float,
    inv_base_cost: float,
    inv_cost_per_kw: float,
    price_per_batt_module: float,
    price_pv_cable_m: float,
    price_batt_cable_m: float,
    price_ac_cable_m: float,
    price_fuse: float,
    price_spd: float,
    price_breaker: float,
    price_rcd: float,
    structure_install_pct: float,
    panel_panel_misc_cost: float,
    degradation_pct: float,
    tariff_per_kwh: float,
    export_tariff_per_kwh: float,
    tariff_escalation_pct: float,
    discount_rate_pct: float,
    project_years_int: int,
):
    sc_off_grid = mode == "Off-Grid (All Loads)"
    _, _, _, sc_max_3p_kw = balance_loads(
        active_df.assign(Select=True) if not active_df.empty else active_df,
        meters_df,
        diversity,
        pf,
        phase_share_ratio,
        fixed_3p_inv,
        safety_margin,
        sc_off_grid,
    )
    sc_base_kva = max(effective_kw / pf, peak_surge_kw / 2.0) * safety_margin
    sc_rec_kva = max(sc_base_kva, sc_max_3p_kw / pf)
    sc_ref_inv_kw = fixed_3p_inv if fixed_3p_inv > 0 else (sc_rec_kva * pf)

    sc_pv_kwp = (design_daily_kwh / (psh * pr)) * safety_margin if (psh * pr) > 0 else 0.0
    sc_req_panels = math.ceil((sc_pv_kwp * 1000.0) / panel_watt) if (sc_pv_kwp > 0 and panel_watt > 0) else 0
    sc_str, sc_pps, _ = suggest_stringing(
        sc_req_panels,
        v_bounds["n_min_vmp"],
        v_bounds["n_max_voc"],
        num_mppts_int,
        max_str_int,
        panel_imp,
        panel_isc,
        mppt_imp_max,
        mppt_isc_max,
    )
    sc_panels = sc_str * sc_pps if sc_req_panels > 0 else 0
    sc_inst_kwp = (sc_panels * panel_watt) / 1000.0

    crit_df = active_df[active_df["Critical"]] if not active_df.empty else active_df
    crit_daily_kwh = (crit_df["Qty"] * crit_df["Power (W)"] * crit_df["Hours/Day"]).sum() / 1000.0 if not crit_df.empty else 0.0
    crit_peak_kw = (((crit_df["Qty"] * crit_df["Power (W)"]).sum() / 1000.0) * diversity) if not crit_df.empty else 0.0

    if mode == "On-Grid (No Battery)":
        sc_backup_daily = 0.0
        sc_backup_peak = 0.0
        sc_packs = 0
        sc_usable_kwh = 0.0
        resilience_desc = "0% (Grid-only; drops during outage)"
        backup_hours = 0.0
    elif mode == "Hybrid (Backup Critical Loads)":
        sc_backup_daily = crit_daily_kwh
        sc_backup_peak = crit_peak_kw
        if fixed_packs > 0:
            sc_packs = int(fixed_packs)
        else:
            denom = dod * batt_eff * inv_eff
            e_req = (sc_backup_daily * autonomy_d) / denom if denom > 0 else 0.0
            p_req = (sc_backup_peak / inv_eff) / max_c_rate if (inv_eff * max_c_rate) > 0 else 0.0
            req_kwh = max(e_req, p_req)
            sc_packs = math.ceil(req_kwh / pack_kwh) if (req_kwh > 0 and pack_kwh > 0) else 0
        sc_installed_kwh = sc_packs * pack_kwh
        sc_usable_kwh = sc_installed_kwh * dod * batt_eff * inv_eff
        crit_cov = min(100.0, (sc_usable_kwh / sc_backup_daily * 100.0)) if sc_backup_daily > 0 else 100.0
        resilience_desc = f"Critical loads ({crit_cov:.0f}% of {sc_backup_daily:.1f} kWh/d)"
        backup_hours = (sc_usable_kwh / sc_backup_peak) if sc_backup_peak > 0 else 0.0
    else:
        sc_backup_daily = design_daily_kwh
        sc_backup_peak = effective_kw
        if fixed_packs > 0:
            sc_packs = int(fixed_packs)
        else:
            denom = dod * batt_eff * inv_eff
            e_req = (sc_backup_daily * autonomy_d) / denom if denom > 0 else 0.0
            p_req = (sc_backup_peak / inv_eff) / max_c_rate if (inv_eff * max_c_rate) > 0 else 0.0
            req_kwh = max(e_req, p_req)
            sc_packs = math.ceil(req_kwh / pack_kwh) if (req_kwh > 0 and pack_kwh > 0) else 0
        sc_installed_kwh = sc_packs * pack_kwh
        sc_usable_kwh = sc_installed_kwh * dod * batt_eff * inv_eff
        all_cov = min(100.0, (sc_usable_kwh / sc_backup_daily * 100.0)) if sc_backup_daily > 0 else 100.0
        resilience_desc = f"All loads ({all_cov:.0f}% of {sc_backup_daily:.1f} kWh/d)"
        backup_hours = (sc_usable_kwh / sc_backup_peak) if sc_backup_peak > 0 else 0.0

    sc_cable_df, sc_prot_df, _ = calc_cables_and_protection(
        sc_panels,
        sc_str,
        sc_pps,
        num_mppts_int,
        panel_imp,
        panel_isc,
        v_bounds,
        dc_len_m,
        dc_max_vd_pct,
        mode,
        sc_backup_peak,
        inv_eff,
        batt_voltage,
        batt_len_m,
        batt_max_vd_pct,
        sc_ref_inv_kw,
        ac_is_3p,
        pf,
        phase_share_ratio,
        ac_len_m,
        ac_max_vd_pct,
        ac_conductor,
        has_lps,
    )

    sc_fin = calc_cost_and_roi(
        installed_panels=sc_panels,
        installed_pv_kwp=sc_inst_kwp,
        price_per_panel=price_per_panel,
        selected_3p_inv_kw=fixed_3p_inv,
        rec_inv_kva=sc_rec_kva,
        pf=pf,
        inv_base_cost=inv_base_cost,
        inv_cost_per_kw=inv_cost_per_kw,
        system_mode=mode,
        num_packs=sc_packs,
        price_per_batt_module=price_per_batt_module,
        cable_df=sc_cable_df,
        price_pv_cable_m=price_pv_cable_m,
        price_batt_cable_m=price_batt_cable_m,
        price_ac_cable_m=price_ac_cable_m,
        prot_df=sc_prot_df,
        price_fuse=price_fuse,
        price_spd=price_spd,
        price_breaker=price_breaker,
        price_rcd=price_rcd,
        structure_install_pct=structure_install_pct,
        panel_panel_misc_cost=panel_panel_misc_cost,
        psh=psh,
        pr=pr,
        degradation_pct=degradation_pct,
        tariff_per_kwh=tariff_per_kwh,
        export_tariff_per_kwh=export_tariff_per_kwh,
        self_consumption_pct=self_cons_override,
        backup_daily_kwh=sc_backup_daily,
        design_daily_kwh=design_daily_kwh,
        tariff_escalation_pct=tariff_escalation_pct,
        discount_rate_pct=discount_rate_pct,
        project_years=project_years_int,
    )

    return {
        "name": name,
        "mode": mode,
        "installed_kwh": sc_packs * pack_kwh if mode != "On-Grid (No Battery)" else 0.0,
        "num_packs": sc_packs if mode != "On-Grid (No Battery)" else 0,
        "resilience_desc": resilience_desc,
        "backup_hours": backup_hours,
        "fin": sc_fin,
    }


def build_excel_report(
    summary_metrics_df: pd.DataFrame,
    bom_df: pd.DataFrame,
    cmp_df: pd.DataFrame,
    cashflow_df: pd.DataFrame,
    loads_df: pd.DataFrame,
    meter_summary_df: pd.DataFrame,
    phase_df: pd.DataFrame,
    cable_df: pd.DataFrame,
    prot_df: pd.DataFrame,
) -> bytes:
    output = BytesIO()
    sheets = {
        "Design Summary": summary_metrics_df,
        "BoM & CAPEX": bom_df,
        "Scenario Comparison": cmp_df,
        "Cashflow & ROI": cashflow_df,
        "Loads & PinLock": loads_df,
        "Meters & Phases": meter_summary_df,
        "Per-Phase (R-S-T)": phase_df,
        "Cables & Protection": pd.concat(
            [
                cable_df.assign(Section="Cable") if not cable_df.empty else pd.DataFrame(),
                prot_df.assign(Section="Protection") if not prot_df.empty else pd.DataFrame(),
            ],
            ignore_index=True,
        ),
    }

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_name = sheet_name[:31]
            if df is None or df.empty:
                pd.DataFrame({"Info": ["No data"]}).to_excel(writer, sheet_name=safe_name, index=False)
            else:
                df.to_excel(writer, sheet_name=safe_name, index=False)

    output.seek(0)
    return output.getvalue()

def get_default_meters_for_template(template_key: str) -> pd.DataFrame:
    if template_key == "luxury_villa":
        return pd.DataFrame([
            {"Meter": "Meter 1 (3P Main / ATS)", "Phase": "3P", "Amps": 32, "ATS": True},
            {"Meter": "Meter 2 (1P Lighting / Rooms)", "Phase": "1P", "Amps": 32, "ATS": True},
            {"Meter": "Meter 3 (1P Pool & Garden)", "Phase": "1P", "Amps": 32, "ATS": False},
            {"Meter": "Meter 4 (1P Parking & Gym)", "Phase": "1P", "Amps": 32, "ATS": False},
        ])
    return get_default_meters()
