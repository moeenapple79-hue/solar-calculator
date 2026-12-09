import hashlib
import json
import math
from pathlib import Path
import pandas as pd
import streamlit as st

from charts import (
    MATPLOTLIB_AVAILABLE,
    build_24h_energy_flow_chart,
    build_energy_share_donut_chart,
    build_phase_balance_chart,
    build_scenario_comparison_chart,
    build_ups_scenario_chart,
)
from cloud_storage import (
    delete_project,
    is_cloud_configured,
    list_projects,
    load_project,
    save_project,
    test_connection,
)
from engine import (
    USAGE_WINDOWS,
    balance_loads,
    build_detailed_audit_df,
    build_excel_report,
    build_scenario_comparison,
    build_simultaneous_load_matrix,
    build_ups_scenario_comparison,
    calc_cables_and_protection,
    calc_load_energy_split,
    calc_string_voltage_bounds,
    detect_default_heavy_loads,
    evaluate_mppt_table,
    get_default_meters_for_template,
    infer_default_usage_window,
    load_catalog_data,
    match_auto_inverter_mppt,
    pick_standard_inverter_kw,
    recalc_package_downstream,
    suggest_stringing,
)
from i18n import (
    get_theme_css,
    localize_dataframe,
    localize_scenario_col,
    localize_text_snippet,
    opt_label,
    t,
)
from proposal_docx import build_persian_proposal_docx

st.set_page_config(page_title="Solar PV, Battery & Proposal Generator", layout="wide")

# Language state & theme-aware RTL/LTR CSS (Dark & Light Mode safe)
if "ui_lang" not in st.session_state or st.session_state["ui_lang"] not in ("fa", "en"):
    st.session_state["ui_lang"] = "fa"

with st.sidebar:
    _lang_choice = st.radio(
        "زبان / Language",
        options=["fa", "en"],
        format_func=lambda x: "فارسی (FA)" if x == "fa" else "English (EN)",
        horizontal=True,
        key="ui_lang",
    )
lang = _lang_choice if _lang_choice in ("fa", "en") else "fa"
if st.session_state.get("_prev_ui_lang") != lang:
    for _wk_old in list(st.session_state.keys()):
        if _wk_old.startswith("__w_"):
            st.session_state.pop(_wk_old, None)
    st.session_state["_prev_ui_lang"] = lang
st.markdown(get_theme_css(lang), unsafe_allow_html=True)

DEFAULT_TEMPLATE_KEY = "standard_house"
APPLIANCE_BANK_CLOUD_KEY = "__SYSTEM_APPLIANCE_BANK__"
APPLIANCE_BANK_SORT_MODES = [
    "Content Type (HVAC / Motors / Kitchen / Lighting / Base)",
    "Alphabetical (A -> Z)",
    "Power (W) - High to Low",
    "Category + Power (W)",
]
CONTENT_GROUP_ORDER = [
    "HVAC & Cooling",
    "Motors, Pumps & Elevator",
    "Kitchen & Refrigeration",
    "Lighting & Media",
    "Base & General",
]
FIXED_FONT_NAME = "Tahoma"
FIXED_PROPOSAL_SUBTITLE_EN = "TECHNICAL PROPOSAL"
FIXED_PROVIDER_WEBSITE = "www.payesh.energy"
FIXED_PROVIDER_EMAIL = "info@payesh.energy"
FIXED_PROVIDER_PHONE = "+98 21 91 07 0148"

TAB_LOADS = "1. Loads & Meters"
TAB_PV = "2. PV, MPPT & Roof"
TAB_BATT = "3. Battery & Day/Night"
TAB_PHASE = "4. Meters & 3-Phase"
TAB_BOS = "5. Cables & Protection"
TAB_SCENARIOS = "6. Scenario Comparison"
TAB_PROPOSAL = "7. Proposal (DOCX)"
TAB_REPORT = "8. Technical Reports"

NAV_TABS = [
    TAB_LOADS,
    TAB_PV,
    TAB_BATT,
    TAB_PHASE,
    TAB_BOS,
    TAB_SCENARIOS,
    TAB_PROPOSAL,
    TAB_REPORT,
]

SYSTEM_MODES = [
    "Hybrid (Backup Critical Loads)",
    "Off-Grid (All Loads)",
    "Backup Only / UPS (No PV)",
    "On-Grid (No Battery)",
]

BATT_SIZING_MODES = [
    "Auto Max (Energy + C-Rate + Inv. Ratio)",
    "Direct Inverter Ratio Package (1x / 1.5x / 2x / 3x)",
]

INV_RATIO_PROFILES = {
    "1x Inverter (Emergency)": 1.0,
    "1.5x Inverter (Cautious)": 1.5,
    "2x Inverter (Standard)": 2.0,
    "3x Inverter (Heavy User)": 3.0,
    "Energy & C-Rate Only (No Inv. Lock)": 0.0,
}

VOLT_OPTIONS = [24.0, 48.0, 51.2, 200.0, 400.0]

LOAD_COLUMNS = [
    "Select",
    "Appliance",
    "Category",
    "Load Phase",
    "Qty",
    "Power (W)",
    "Hours/Day",
    "Usage Window",
    "Backup Max Hours",
    "Surge",
    "Critical",
    "Pin Meter",
    "Pin Phase",
]


# -------------------- CACHED ENGINE WRAPPERS (FAST REACTIVITY) --------------------
@st.cache_data(show_spinner=False)
def _cached_load_catalog(path_str: str) -> dict:
    return load_catalog_data(Path(path_str))


@st.cache_data(show_spinner=False, max_entries=64)
def _cached_balance_loads(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    diversity: float,
    pf: float,
    phase_share_ratio: float,
    selected_3p_inv_kw: float,
    safety_margin: float,
    off_grid_mode: bool,
    inv_surge_factor: float,
):
    return balance_loads(
        loads_df,
        meters_df,
        diversity,
        pf,
        phase_share_ratio,
        selected_3p_inv_kw,
        safety_margin,
        off_grid_mode,
        inv_surge_factor=inv_surge_factor,
    )


@st.cache_data(show_spinner=False, max_entries=64)
def _cached_cables_and_protection(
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
    return calc_cables_and_protection(
        installed_panels,
        total_strings,
        panels_per_string,
        num_mppts,
        panel_imp,
        panel_isc,
        v_bounds,
        dc_len_m,
        dc_max_vd_pct,
        system_mode,
        backup_peak_kw,
        inv_eff,
        batt_voltage,
        batt_len_m,
        batt_max_vd_pct,
        ref_inv_kw,
        ac_is_3p,
        pf,
        phase_share_ratio,
        ac_len_m,
        ac_max_vd_pct,
        ac_conductor,
        has_lps,
    )


@st.cache_data(show_spinner=False, max_entries=48)
def _cached_scenario_comparison(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    heavy_load_names: tuple,
    vfd_surge_cap: float,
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
    ac_phase_override: str,
    include_vfd_scenario: bool,
    manual_proposal: dict | None,
    fixed_total_strings: int = 0,
    fixed_panels_per_string: int = 0,
):
    return build_scenario_comparison(
        loads_df=loads_df,
        meters_df=meters_df,
        heavy_load_names=list(heavy_load_names),
        vfd_surge_cap=vfd_surge_cap,
        include_ups_scenario=False,
        ups_outage_hours=6.0,
        base_system_mode=base_system_mode,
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
        storage_hours=storage_hours,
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
        include_vfd_scenario=include_vfd_scenario,
        manual_proposal=manual_proposal,
        fixed_total_strings=int(fixed_total_strings),
        fixed_panels_per_string=int(fixed_panels_per_string),
    )


@st.cache_data(show_spinner=False, max_entries=48)
def _cached_ups_comparison(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    heavy_load_names: tuple,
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
    ac_phase_override: str,
):
    return build_ups_scenario_comparison(
        loads_df=loads_df,
        meters_df=meters_df,
        heavy_load_names=list(heavy_load_names),
        ups_short_hours=ups_short_hours,
        ups_long_hours=ups_long_hours,
        include_vfd_scenario=include_vfd_scenario,
        vfd_surge_cap=vfd_surge_cap,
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


@st.cache_data(show_spinner=False, max_entries=48)
def _cached_recalc_package_downstream(
    loads_df: pd.DataFrame,
    meters_df: pd.DataFrame,
    system_mode: str,
    inv_kw: float,
    batt_kwh: float,
    panels_count: int,
    panel_watt: float,
    panel_spec: dict,
    inverter_presets: list,
    ac_is_3p: bool,
    psh: float,
    pr: float,
    diversity: float,
    pf: float,
    inv_eff: float,
    safety_margin: float,
    phase_share_ratio: float,
    inv_surge_factor: float,
    storage_hours: float,
    cloud_buffer_pct: float,
    dod: float,
    batt_eff: float,
    max_c_rate: float,
    batt_voltage: float,
    t_amb_min: float,
    t_amb_max: float,
    cell_temp_rise: float,
    area_factor: float,
    dc_len_m: float,
    dc_max_vd_pct: float,
    batt_len_m: float,
    batt_max_vd_pct: float,
    ac_len_m: float,
    ac_max_vd_pct: float,
    ac_conductor: str,
    has_lps: bool,
):
    return recalc_package_downstream(
        loads_df=loads_df,
        meters_df=meters_df,
        system_mode=system_mode,
        inv_kw=inv_kw,
        batt_kwh=batt_kwh,
        panels_count=panels_count,
        panel_watt=panel_watt,
        panel_spec=panel_spec,
        inverter_presets=inverter_presets,
        ac_is_3p=ac_is_3p,
        psh=psh,
        pr=pr,
        diversity=diversity,
        pf=pf,
        inv_eff=inv_eff,
        safety_margin=safety_margin,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
        storage_hours=storage_hours,
        cloud_buffer_pct=cloud_buffer_pct,
        dod=dod,
        batt_eff=batt_eff,
        max_c_rate=max_c_rate,
        batt_voltage=batt_voltage,
        t_amb_min=t_amb_min,
        t_amb_max=t_amb_max,
        cell_temp_rise=cell_temp_rise,
        area_factor=area_factor,
        dc_len_m=dc_len_m,
        dc_max_vd_pct=dc_max_vd_pct,
        batt_len_m=batt_len_m,
        batt_max_vd_pct=batt_max_vd_pct,
        ac_len_m=ac_len_m,
        ac_max_vd_pct=ac_max_vd_pct,
        ac_conductor=ac_conductor,
        has_lps=has_lps,
    )


# -------------------- DATAFRAME NORMALIZATION & EDITOR DELTA HELPERS --------------------
def _is_excluded_chiller(name: str) -> bool:
    return "chiller" in str(name).lower()


def _prepare_loads_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if out.empty:
        return pd.DataFrame(columns=LOAD_COLUMNS)

    if "Select" not in out.columns:
        out["Select"] = True
    out["Select"] = out["Select"].fillna(False).astype(bool)

    if "Appliance" not in out.columns:
        out["Appliance"] = ""
    out["Appliance"] = out["Appliance"].fillna("").astype(str)

    if "Category" not in out.columns:
        out["Category"] = "Other"
    out["Category"] = out["Category"].fillna("Other").astype(str)

    if "Load Phase" not in out.columns:
        out["Load Phase"] = "1P"
    out["Load Phase"] = out["Load Phase"].fillna("1P").astype(str)

    if "Qty" not in out.columns:
        out["Qty"] = 1.0
    out["Qty"] = pd.to_numeric(out["Qty"], errors="coerce").fillna(1.0).astype(float)

    if "Power (W)" not in out.columns:
        out["Power (W)"] = 0.0
    out["Power (W)"] = pd.to_numeric(out["Power (W)"], errors="coerce").fillna(0.0).astype(float)

    if "Hours/Day" not in out.columns:
        out["Hours/Day"] = 0.0
    out["Hours/Day"] = pd.to_numeric(out["Hours/Day"], errors="coerce").fillna(0.0).astype(float)

    if "Usage Window" not in out.columns:
        out["Usage Window"] = out.apply(
            lambda r: infer_default_usage_window(r.get("Appliance", ""), float(r.get("Hours/Day", 0.0))),
            axis=1,
        )
    else:
        out["Usage Window"] = out.apply(
            lambda r: (
                str(r["Usage Window"])
                if pd.notna(r.get("Usage Window")) and str(r["Usage Window"]) in USAGE_WINDOWS
                else infer_default_usage_window(r.get("Appliance", ""), float(r.get("Hours/Day", 0.0)))
            ),
            axis=1,
        )

    if "Backup Max Hours" not in out.columns:
        out["Backup Max Hours"] = 0.0
    out["Backup Max Hours"] = pd.to_numeric(out["Backup Max Hours"], errors="coerce").fillna(0.0).astype(float)

    if "Surge" not in out.columns:
        out["Surge"] = 1.0
    out["Surge"] = pd.to_numeric(out["Surge"], errors="coerce").fillna(1.0).astype(float)

    if "Critical" not in out.columns:
        out["Critical"] = out.apply(
            lambda r: False if _is_excluded_chiller(r.get("Appliance", "")) else True,
            axis=1,
        )
    else:
        out["Critical"] = out["Critical"].fillna(False).astype(bool)

    if "Pin Meter" not in out.columns:
        out["Pin Meter"] = "Auto"
    out["Pin Meter"] = out["Pin Meter"].fillna("Auto").astype(str)

    if "Pin Phase" not in out.columns:
        out["Pin Phase"] = "Auto"
    out["Pin Phase"] = out["Pin Phase"].fillna("Auto").astype(str)

    return out[LOAD_COLUMNS].reset_index(drop=True)


def _prepare_meters_df(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame([
            {"Meter": "Meter 1 (Main)", "Phase": "1P", "Amps": 32.0, "ATS": True},
        ])
    out = df.copy()
    if "Meter" not in out.columns:
        out["Meter"] = "Meter 1 (Main)"
    out["Meter"] = out["Meter"].fillna("").astype(str).str.strip()
    out = out[out["Meter"] != ""].copy()
    if out.empty:
        return pd.DataFrame([
            {"Meter": "Meter 1 (Main)", "Phase": "1P", "Amps": 32.0, "ATS": True},
        ])
    if "Phase" not in out.columns:
        out["Phase"] = "1P"
    out["Phase"] = out["Phase"].fillna("1P").astype(str)
    if "Amps" not in out.columns:
        out["Amps"] = 32.0
    out["Amps"] = pd.to_numeric(out["Amps"], errors="coerce").fillna(25.0).astype(float)
    if "ATS" not in out.columns:
        out["ATS"] = True
    out["ATS"] = out["ATS"].fillna(False).astype(bool)
    return out[["Meter", "Phase", "Amps", "ATS"]].reset_index(drop=True)


def _apply_editor_delta(base_df: pd.DataFrame, delta) -> pd.DataFrame:
    """Apply any uncommitted st.data_editor delta dict cleanly when leaving Tab 1."""
    if not isinstance(delta, dict):
        return base_df.copy()
    out = base_df.copy().reset_index(drop=True)
    edited_rows = delta.get("edited_rows") or {}
    for row_idx_raw, changes in edited_rows.items():
        try:
            r_idx = int(row_idx_raw)
        except Exception:
            continue
        if 0 <= r_idx < len(out) and isinstance(changes, dict):
            for col_name, new_val in changes.items():
                if col_name in out.columns:
                    out.at[r_idx, col_name] = new_val

    deleted_rows = sorted(
        {int(i) for i in (delta.get("deleted_rows") or []) if 0 <= int(i) < len(out)},
        reverse=True,
    )
    if deleted_rows:
        out = out.drop(index=deleted_rows).reset_index(drop=True)

    added_rows = delta.get("added_rows") or []
    if added_rows:
        add_df = pd.DataFrame(added_rows)
        out = pd.concat([out, add_df], ignore_index=True)

    return out


def _meters_for_template(tpl_key: str) -> pd.DataFrame:
    return _prepare_meters_df(get_default_meters_for_template(tpl_key))


def _fingerprint(payload: dict) -> str:
    raw = json.dumps(payload, sort_keys=True, default=str).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:16]


def _clamp_float(val, low: float, high: float, default: float) -> float:
    try:
        x = float(val)
    except Exception:
        return default
    return max(low, min(high, x))


def _clamp_int(val, low: int, high: int, default: int) -> int:
    try:
        x = int(round(float(val)))
    except Exception:
        return default
    return max(low, min(high, x))


# -------------------- LOAD CATALOG (CACHED) --------------------
BASE_DIR = Path(__file__).parent
CATALOG_PATH = BASE_DIR / "data" / "catalog.json"
if not CATALOG_PATH.exists() and (BASE_DIR / "catalog.json").exists():
    CATALOG_PATH = BASE_DIR / "catalog.json"

catalog = _cached_load_catalog(str(CATALOG_PATH))

building_templates = catalog.get("building_templates", {})
default_appliances_df = _prepare_loads_df(pd.DataFrame(catalog.get("appliances", [])))
panel_presets = catalog.get("panels", [])
inverter_presets = catalog.get("inverters", [])
battery_presets = catalog.get("batteries", [])

panel_map = {p["name"]: p for p in panel_presets}
inv_map = {i["name"]: i for i in inverter_presets}
batt_map = {b["name"]: b for b in battery_presets}

panel_names = list(panel_map.keys())
inv_names = list(inv_map.keys())
batt_names = list(batt_map.keys())

tpl_keys = list(building_templates.keys()) if building_templates else ["standard_house", "villa"]
if "standard_house" in tpl_keys and tpl_keys[0] != "standard_house":
    tpl_keys.remove("standard_house")
    tpl_keys.insert(0, "standard_house")

tpl_labels = {
    k: building_templates[k].get("label", k) if k in building_templates else k
    for k in tpl_keys
}

initial_tpl_key = DEFAULT_TEMPLATE_KEY if DEFAULT_TEMPLATE_KEY in tpl_keys else tpl_keys[0]
initial_tpl_apps = building_templates.get(initial_tpl_key, {}).get("appliances", [])
initial_loads_df = _prepare_loads_df(pd.DataFrame(initial_tpl_apps)) if initial_tpl_apps else default_appliances_df.copy()
initial_meters_df = _meters_for_template(initial_tpl_key)


# -------------------- REUSABLE APPLIANCE BANK (AUTO-HARVESTED FROM PROJECTS) --------------------
APPLIANCE_BANK_LOCAL_PATH = (
    (BASE_DIR / "data" / "appliance_bank.json")
    if (BASE_DIR / "data").exists()
    else (BASE_DIR / "appliance_bank.json")
)


def _list_user_cloud_projects() -> list:
    """List user cloud projects while hiding the internal system appliance bank record."""
    rows = list_projects()
    return [
        r for r in (rows or [])
        if isinstance(r, dict) and str(r.get("project_name", "")).strip() != APPLIANCE_BANK_CLOUD_KEY
    ]


def _classify_load_content(item: dict) -> tuple[int, str]:
    """Classify an appliance by its functional content for smart content-based sorting."""
    name = str(item.get("Appliance", "")).lower()
    cat = str(item.get("Category", "")).lower()
    blob = f"{name} {cat}"
    if any(k in blob for k in ("ac", "split", "chiller", "hvac", "cooler", "evap", "heater", "fan", "exhaust")):
        return 0, "HVAC & Cooling"
    if any(k in blob for k in ("elev", "lift", "pump", "booster", "circulat", "grundfos", "burner", "simel", "boiler", "pool", "motor", "gate", "jack", "well")):
        return 1, "Motors, Pumps & Elevator"
    if any(k in blob for k in ("fridge", "freezer", "refrigerat", "kitchen", "oven", "microwave", "kettle", "dishwasher", "washing", "laundry", "dryer")):
        return 2, "Kitchen & Refrigeration"
    if any(k in blob for k in ("light", "led", "lamp", "media", "tv", "audio", "lobby", "stair", "outdoor", "garden", "landscape")):
        return 3, "Lighting & Media"
    return 4, "Base & General"


def _normalize_bank_item(row: dict) -> dict | None:
    if not isinstance(row, dict):
        return None
    name = str(row.get("Appliance", "")).strip()
    if not name:
        return None
    phase = str(row.get("Load Phase", "1P")).strip()
    if phase not in ("1P", "3P"):
        phase = "1P"
    power_w = _clamp_float(row.get("Power (W)", 0.0), 0.0, 500000.0, 0.0)
    hours_d = _clamp_float(row.get("Hours/Day", 0.0), 0.0, 24.0, 0.0)
    qty = _clamp_float(row.get("Qty", 1.0), 1.0, 500.0, 1.0)
    backup_max_h = _clamp_float(row.get("Backup Max Hours", 0.0), 0.0, 72.0, 0.0)
    surge = _clamp_float(row.get("Surge", 1.0), 1.0, 10.0, 1.0)
    win = str(row.get("Usage Window", "")).strip()
    if win not in USAGE_WINDOWS:
        win = infer_default_usage_window(name, hours_d)
    cat = str(row.get("Category", "Other")).strip() or "Other"
    crit = bool(row.get("Critical", True))
    return {
        "Appliance": name,
        "Category": cat,
        "Load Phase": phase,
        "Qty": float(qty),
        "Power (W)": float(power_w),
        "Hours/Day": float(hours_d),
        "Usage Window": win,
        "Backup Max Hours": float(backup_max_h),
        "Surge": float(surge),
        "Critical": crit,
    }


def _bank_item_signature(item: dict) -> tuple:
    return (
        str(item.get("Category", "Other")).strip().lower(),
        str(item.get("Load Phase", "1P")).strip(),
        round(float(item.get("Power (W)", 0.0)), 1),
        round(float(item.get("Hours/Day", 0.0)), 2),
        str(item.get("Usage Window", "")),
        round(float(item.get("Backup Max Hours", 0.0)), 2),
        round(float(item.get("Surge", 1.0)), 2),
        bool(item.get("Critical", True)),
    )


def _strip_numeric_suffix(name: str) -> str:
    s = str(name).strip()
    if s.endswith(")") and " (" in s:
        head, tail = s.rsplit(" (", 1)
        if tail[:-1].isdigit():
            return head.strip()
    return s


def _load_appliance_bank_persistent() -> list[dict]:
    """Load reusable appliance bank from Cloud DB (if configured) or local JSON, seeded with catalog defaults."""
    items_raw = []
    loaded_remote = False
    if is_cloud_configured():
        try:
            rec = load_project(APPLIANCE_BANK_CLOUD_KEY)
            if rec and isinstance(rec.get("payload"), dict) and isinstance(rec["payload"].get("items"), list):
                items_raw = rec["payload"]["items"]
                loaded_remote = True
        except Exception:
            loaded_remote = False

    if not loaded_remote and APPLIANCE_BANK_LOCAL_PATH.exists():
        try:
            obj = json.loads(APPLIANCE_BANK_LOCAL_PATH.read_text(encoding="utf-8"))
            if isinstance(obj, dict) and isinstance(obj.get("items"), list):
                items_raw = obj["items"]
            elif isinstance(obj, list):
                items_raw = obj
        except Exception:
            items_raw = []

    bank = []
    seen_names = set()
    for raw in items_raw:
        norm = _normalize_bank_item(raw)
        if norm and norm["Appliance"].lower() not in seen_names:
            bank.append(norm)
            seen_names.add(norm["Appliance"].lower())

    if not bank and not default_appliances_df.empty:
        for rec in default_appliances_df.to_dict("records"):
            norm = _normalize_bank_item(rec)
            if norm and norm["Appliance"].lower() not in seen_names:
                bank.append(norm)
                seen_names.add(norm["Appliance"].lower())

    return bank


def _save_appliance_bank_persistent(bank: list[dict]) -> None:
    """Persist appliance bank locally and (when configured) to Supabase cloud storage."""
    payload = {"version": 1, "items": bank}
    try:
        APPLIANCE_BANK_LOCAL_PATH.parent.mkdir(parents=True, exist_ok=True)
        APPLIANCE_BANK_LOCAL_PATH.write_text(
            json.dumps(payload, indent=2, ensure_ascii=False),
            encoding="utf-8",
        )
    except Exception:
        pass
    if is_cloud_configured():
        try:
            save_project(
                project_name=APPLIANCE_BANK_CLOUD_KEY,
                payload=payload,
                client_name="SYSTEM",
                location="APPLIANCE_BANK",
                summary=f"{len(bank)} saved appliances",
            )
        except Exception:
            pass


def _harvest_loads_into_bank(loads_records: list[dict], persist: bool = True) -> int:
    """
    Copy loads from an uploaded/loaded project or table into the reusable Appliance Bank.
    - If same name AND identical electrical specs already exist -> skip (avoid duplicates).
    - If same name exists with DIFFERENT specs -> NEVER overwrite; save with numbered suffix 'Name (2)', 'Name (3)', ...
    """
    if not loads_records:
        return 0
    if "appliance_bank" not in st.session_state:
        st.session_state["appliance_bank"] = _load_appliance_bank_persistent()

    bank = list(st.session_state["appliance_bank"])
    existing_by_lower = {it["Appliance"].lower(): it for it in bank}
    sigs_by_base: dict[str, set] = {}
    for it in bank:
        b_key = _strip_numeric_suffix(it["Appliance"]).lower()
        sigs_by_base.setdefault(b_key, set()).add(_bank_item_signature(it))

    added_count = 0
    for raw in loads_records:
        norm = _normalize_bank_item(raw)
        if norm is None:
            continue
        base_name = _strip_numeric_suffix(norm["Appliance"])
        base_key = base_name.lower()
        sig = _bank_item_signature(norm)

        if sig in sigs_by_base.get(base_key, set()):
            continue

        candidate_name = norm["Appliance"]
        if candidate_name.lower() in existing_by_lower:
            idx = 2
            while f"{base_name} ({idx})".lower() in existing_by_lower:
                idx += 1
            candidate_name = f"{base_name} ({idx})"

        norm["Appliance"] = candidate_name
        bank.append(norm)
        existing_by_lower[candidate_name.lower()] = norm
        sigs_by_base.setdefault(base_key, set()).add(sig)
        added_count += 1

    if added_count > 0:
        st.session_state["appliance_bank"] = bank
        if persist:
            _save_appliance_bank_persistent(bank)
    return added_count


def _sort_bank_items(items: list[dict], sort_mode: str) -> list[dict]:
    if sort_mode.startswith("Alphabetical"):
        return sorted(items, key=lambda x: x["Appliance"].lower())
    if sort_mode.startswith("Power"):
        return sorted(items, key=lambda x: (-float(x.get("Power (W)", 0.0)), x["Appliance"].lower()))
    if sort_mode.startswith("Category"):
        return sorted(
            items,
            key=lambda x: (str(x.get("Category", "")).lower(), -float(x.get("Power (W)", 0.0)), x["Appliance"].lower()),
        )
    return sorted(
        items,
        key=lambda x: (_classify_load_content(x)[0], -float(x.get("Power (W)", 0.0)), x["Appliance"].lower()),
    )


def _format_bank_option(item: dict) -> str:
    _, grp = _classify_load_content(item)
    return (
        f"[{grp}] {item['Appliance']}  |  {item['Load Phase']}  |  "
        f"{item['Power (W)']:g}W  |  {item['Hours/Day']:g}h/d  |  Surge {item['Surge']:g}x"
    )


# -------------------- CANONICAL STATE DEFAULTS (NEVER EVICTED ACROSS TAB SWITCHES) --------------------
_DEFAULT_SIDEBAR_STATE = {
    "w_system_mode": SYSTEM_MODES[0],
    "w_batt_sizing_mode": BATT_SIZING_MODES[0],
    "w_inv_ratio_profile": "2x Inverter (Standard)",
    "w_batt_preset_name": batt_names[0] if batt_names else "",
    "w_batt_len_m": 3.0,
    "w_panel_preset_name": panel_names[0] if panel_names else "",
    "w_t_amb_min": -5.0,
    "w_t_amb_max": 45.0,
    "w_inv_preset_name": inv_names[0] if inv_names else "",
    "w_check_all_active_peak": True,
    "w_dc_len_m": 20.0,
    "w_ac_len_m": 15.0,
    "w_psh": 5.0,
    "w_diversity": 0.75,
    "w_pf": 0.90,
    "w_inv_eff": 0.94,
    "w_safety_margin": 1.15,
    "cloud_buffer_pct_input": 15.0,
}

_DEFAULT_CANON_STATE = {
    "s_tpl_key": initial_tpl_key,
    "s_pv_auto_mode": True,
    "s_pv_manual_strings": 1,
    "s_pv_manual_pps": 1,
    "s_scen_heavy_loads": detect_default_heavy_loads(initial_loads_df, heavy_kw_threshold=3.0, heavy_surge_threshold=2.5),
    "s_scen_include_vfd": False,
    "s_scen_vfd_surge_cap": 1.5,
    "s_scen_include_ups": True,
    "s_scen_ups_short_hours": 2.0,
    "s_scen_ups_long_hours": 6.0,
    "s_prop_client_name": "",
    "s_prop_project_title": "",
    "s_prop_location": "",
    "s_prop_contact": "",
    "s_prop_number": "",
    "s_prop_date": "1405/09/14",
    "s_prop_excluded_fa": "Central Chiller",
    "s_included_solar_cable_m": 50,
    "s_gen_range_pct": 6,
    "s_prepared_by": "",
    "s_include_appendix": False,
    "s_prop_include_scenarios": True,
    "s_prop_include_charts": True,
    "s_prop_theme": "color_hatched",
    "s_prop_manual_override": False,
    "s_prop_manual_inv_kw": 0.0,
    "s_prop_manual_batt_kwh": 0.0,
    "s_prop_manual_panels": 0,
    "s_prop_manual_panel_watt": 700.0,
    "s_sync_report_override": True,
}

for _k, _v in _DEFAULT_SIDEBAR_STATE.items():
    if _k not in st.session_state:
        st.session_state[_k] = _v

for _k, _v in _DEFAULT_CANON_STATE.items():
    if _k not in st.session_state:
        st.session_state[_k] = list(_v) if isinstance(_v, list) else _v

if "loads_base_df" not in st.session_state:
    st.session_state["loads_base_df"] = initial_loads_df.copy()
if "loads_live_df" not in st.session_state:
    st.session_state["loads_live_df"] = initial_loads_df.copy()
if "meters_base_df" not in st.session_state:
    st.session_state["meters_base_df"] = initial_meters_df.copy()
if "meters_live_df" not in st.session_state:
    st.session_state["meters_live_df"] = initial_meters_df.copy()
if "loads_editor_ver" not in st.session_state:
    st.session_state["loads_editor_ver"] = 0
if "meters_editor_ver" not in st.session_state:
    st.session_state["meters_editor_ver"] = 0
if "uploader_ver" not in st.session_state:
    st.session_state["uploader_ver"] = 0
if "active_project_name" not in st.session_state:
    st.session_state["active_project_name"] = ""
if "active_project_source" not in st.session_state:
    st.session_state["active_project_source"] = "new"
if "active_nav_tab" not in st.session_state:
    st.session_state["active_nav_tab"] = TAB_LOADS
if "prev_nav_tab" not in st.session_state:
    st.session_state["prev_nav_tab"] = TAB_LOADS
if "appliance_bank" not in st.session_state:
    st.session_state["appliance_bank"] = _load_appliance_bank_persistent()
if "s_bank_sort_mode" not in st.session_state:
    st.session_state["s_bank_sort_mode"] = APPLIANCE_BANK_SORT_MODES[0]
if "s_bank_group_filter" not in st.session_state:
    st.session_state["s_bank_group_filter"] = "All Content Groups"


def _sync_ui_to_canon(ui_key: str, canon_key: str) -> None:
    if ui_key in st.session_state:
        st.session_state[canon_key] = st.session_state[ui_key]
    if ui_key.startswith("ui_t6_man_"):
        st.session_state.pop("ui_t7_man_" + ui_key[len("ui_t6_man_"):], None)
    elif ui_key.startswith("ui_t7_man_"):
        st.session_state.pop("ui_t6_man_" + ui_key[len("ui_t7_man_"):], None)


def _seed_ui_from_canon(ui_key: str, canon_key: str, fallback=None):
    """Ensure tab-scoped widget key is initialized from persistent canonical state."""
    if ui_key not in st.session_state:
        val = st.session_state.get(canon_key, fallback)
        st.session_state[ui_key] = list(val) if isinstance(val, list) else val


def _lang_selectbox(
    label: str,
    options: list,
    canon_key: str,
    active_lang: str,
    default_val=None,
    format_func=None,
    disabled: bool = False,
    help: str | None = None,
    on_change_extra=None,
):
    """Language-safe selectbox: isolates widget state per language while keeping English canonical state."""
    if not options:
        return default_val
    fallback = default_val if (default_val in options) else options[0]
    cur = st.session_state.get(canon_key, fallback)
    if cur not in options:
        cur = fallback
        st.session_state[canon_key] = cur

    ui_key = f"__w_{canon_key}_{active_lang}"
    if ui_key not in st.session_state or st.session_state.get(ui_key) not in options:
        st.session_state[ui_key] = cur

    def _on_chg():
        val = st.session_state.get(ui_key, fallback)
        if val in options:
            st.session_state[canon_key] = val
        if on_change_extra is not None:
            on_change_extra()

    sb_kwargs = dict(
        label=label,
        options=options,
        key=ui_key,
        disabled=disabled,
        on_change=_on_chg,
    )
    if format_func is not None:
        sb_kwargs["format_func"] = format_func
    if help is not None:
        sb_kwargs["help"] = help

    chosen = st.selectbox(**sb_kwargs)
    if chosen not in options:
        chosen = cur
    st.session_state[canon_key] = chosen
    return chosen


def _lang_radio(
    label: str,
    options: list,
    canon_key: str,
    active_lang: str,
    default_val=None,
    format_func=None,
    horizontal: bool = True,
    label_visibility: str = "collapsed",
):
    """Language-safe radio: prevents format_func/label mismatch when switching FA <-> EN."""
    if not options:
        return default_val
    fallback = default_val if (default_val in options) else options[0]
    cur = st.session_state.get(canon_key, fallback)
    if cur not in options:
        cur = fallback
        st.session_state[canon_key] = cur

    ui_key = f"__w_{canon_key}_{active_lang}"
    if ui_key not in st.session_state or st.session_state.get(ui_key) not in options:
        st.session_state[ui_key] = cur

    def _on_chg():
        val = st.session_state.get(ui_key, fallback)
        if val in options:
            st.session_state[canon_key] = val

    r_kwargs = dict(
        label=label,
        options=options,
        key=ui_key,
        horizontal=horizontal,
        label_visibility=label_visibility,
        on_change=_on_chg,
    )
    if format_func is not None:
        r_kwargs["format_func"] = format_func

    chosen = st.radio(**r_kwargs)
    if chosen not in options:
        chosen = cur
    st.session_state[canon_key] = chosen
    return chosen


def _clear_ui_and_dynamic_keys() -> None:
    prefixes = (
        "__w_",
        "ui_",
        "batt_v_",
        "batt_c_",
        "p_watt_",
        "p_len_",
        "p_wid_",
        "inv_kw_",
        "inv_surge_",
        "inv_dcac_",
        "storage_hours_input_",
    )
    for k in list(st.session_state.keys()):
        if k.startswith(prefixes) and k != "ui_lang":
            st.session_state.pop(k, None)


def _commit_tab1_editors_if_needed() -> None:
    """Persist any pending Tab 1 data_editor changes before leaving Tab 1 or resetting."""
    m_key = f"meters_editor_{st.session_state['meters_editor_ver']}"
    l_key = f"loads_editor_{st.session_state['loads_editor_ver']}"

    m_delta = st.session_state.get(m_key)
    if isinstance(m_delta, dict) and (m_delta.get("edited_rows") or m_delta.get("added_rows") or m_delta.get("deleted_rows")):
        m_df = _prepare_meters_df(_apply_editor_delta(st.session_state["meters_base_df"], m_delta))
        st.session_state["meters_live_df"] = m_df

    l_delta = st.session_state.get(l_key)
    if isinstance(l_delta, dict) and (l_delta.get("edited_rows") or l_delta.get("added_rows") or l_delta.get("deleted_rows")):
        l_df = _prepare_loads_df(_apply_editor_delta(st.session_state["loads_base_df"], l_delta))
        st.session_state["loads_live_df"] = l_df

    st.session_state["meters_base_df"] = st.session_state["meters_live_df"].copy().reset_index(drop=True)
    st.session_state["loads_base_df"] = st.session_state["loads_live_df"].copy().reset_index(drop=True)
    st.session_state["meters_editor_ver"] = int(st.session_state.get("meters_editor_ver", 0)) + 1
    st.session_state["loads_editor_ver"] = int(st.session_state.get("loads_editor_ver", 0)) + 1


def _reset_to_new_project(template_key: str = initial_tpl_key) -> None:
    """Reset the entire workspace to a clean new project BEFORE any widgets are rendered."""
    tpl_use = template_key if template_key in tpl_keys else initial_tpl_key
    tpl_apps = building_templates.get(tpl_use, {}).get("appliances", [])
    if tpl_apps:
        new_loads = _prepare_loads_df(pd.DataFrame(tpl_apps))
    elif not default_appliances_df.empty:
        new_loads = default_appliances_df.copy()
    else:
        new_loads = pd.DataFrame(columns=LOAD_COLUMNS)
    new_meters = _meters_for_template(tpl_use)

    st.session_state["loads_base_df"] = new_loads.copy()
    st.session_state["loads_live_df"] = new_loads.copy()
    st.session_state["meters_base_df"] = new_meters.copy()
    st.session_state["meters_live_df"] = new_meters.copy()
    st.session_state["loads_editor_ver"] = int(st.session_state.get("loads_editor_ver", 0)) + 1
    st.session_state["meters_editor_ver"] = int(st.session_state.get("meters_editor_ver", 0)) + 1
    st.session_state["uploader_ver"] = int(st.session_state.get("uploader_ver", 0)) + 1

    _clear_ui_and_dynamic_keys()
    for _wk, _wv in _DEFAULT_SIDEBAR_STATE.items():
        st.session_state[_wk] = _wv
    for _ck, _cv in _DEFAULT_CANON_STATE.items():
        st.session_state[_ck] = list(_cv) if isinstance(_cv, list) else _cv
    st.session_state["s_tpl_key"] = tpl_use
    st.session_state["s_scen_heavy_loads"] = detect_default_heavy_loads(new_loads, heavy_kw_threshold=3.0, heavy_surge_threshold=2.5)

    st.session_state["active_project_name"] = ""
    st.session_state["active_project_source"] = "new"
    st.session_state["cloud_project_name_input"] = ""
    st.session_state["cloud_confirm_overwrite"] = False
    for stale_key in ("docx_bytes", "docx_fp", "excel_bytes", "excel_fp", "report_charts", "report_charts_fp"):
        st.session_state.pop(stale_key, None)


def _apply_project_payload(payload: dict, project_name: str = "", source: str = "cloud") -> None:
    """Restore a complete saved project into session_state BEFORE any widgets are rendered."""
    if not isinstance(payload, dict):
        return

    _clear_ui_and_dynamic_keys()
    for _wk, _wv in _DEFAULT_SIDEBAR_STATE.items():
        st.session_state[_wk] = _wv
    for _ck, _cv in _DEFAULT_CANON_STATE.items():
        st.session_state[_ck] = list(_cv) if isinstance(_cv, list) else _cv

    tpl_saved = str(payload.get("selected_tpl_key", initial_tpl_key))
    if tpl_saved in tpl_keys:
        st.session_state["s_tpl_key"] = tpl_saved

    saved_loads = payload.get("loads", [])
    saved_meters = payload.get("meters", [])
    loads_restored = _prepare_loads_df(pd.DataFrame(saved_loads)) if saved_loads else default_appliances_df.copy()
    if saved_loads:
        _bank_added = _harvest_loads_into_bank(loads_restored.to_dict("records"), persist=True)
        st.session_state["_last_bank_harvest_added"] = _bank_added
    meters_restored = _prepare_meters_df(pd.DataFrame(saved_meters)) if saved_meters else _meters_for_template(st.session_state["s_tpl_key"])

    st.session_state["loads_base_df"] = loads_restored.copy()
    st.session_state["loads_live_df"] = loads_restored.copy()
    st.session_state["meters_base_df"] = meters_restored.copy()
    st.session_state["meters_live_df"] = meters_restored.copy()
    st.session_state["loads_editor_ver"] = int(st.session_state.get("loads_editor_ver", 0)) + 1
    st.session_state["meters_editor_ver"] = int(st.session_state.get("meters_editor_ver", 0)) + 1

    sb = payload.get("sidebar", {}) if isinstance(payload.get("sidebar"), dict) else {}

    sys_mode = str(sb.get("system_mode", SYSTEM_MODES[0]))
    if sys_mode in SYSTEM_MODES:
        st.session_state["w_system_mode"] = sys_mode
    is_ups = sys_mode == "Backup Only / UPS (No PV)"

    if "storage_hours" in sb:
        sh_val = _clamp_float(sb["storage_hours"], 1.0, 72.0, 6.0 if is_ups else 12.0)
        st.session_state[f"storage_hours_input_{'ups' if is_ups else 'pv'}"] = sh_val
    if "cloud_buffer_pct" in sb:
        st.session_state["cloud_buffer_pct_input"] = _clamp_float(sb["cloud_buffer_pct"], 0.0, 50.0, 15.0)
    if sb.get("batt_sizing_mode") in BATT_SIZING_MODES:
        st.session_state["w_batt_sizing_mode"] = sb["batt_sizing_mode"]
    if sb.get("inv_ratio_profile") in INV_RATIO_PROFILES:
        st.session_state["w_inv_ratio_profile"] = sb["inv_ratio_profile"]

    b_name = str(sb.get("batt_preset_name", batt_names[0] if batt_names else ""))
    if b_name in batt_map:
        st.session_state["w_batt_preset_name"] = b_name
        if "batt_voltage" in sb:
            bv = float(sb["batt_voltage"])
            st.session_state[f"batt_v_{b_name}"] = bv if bv in VOLT_OPTIONS else 51.2
        if "max_c_rate" in sb:
            st.session_state[f"batt_c_{b_name}"] = _clamp_float(sb["max_c_rate"], 0.2, 2.0, 0.5)
    if "batt_len_m" in sb:
        st.session_state["w_batt_len_m"] = _clamp_float(sb["batt_len_m"], 0.5, 200.0, 3.0)

    p_name = str(sb.get("panel_preset_name", panel_names[0] if panel_names else ""))
    if p_name in panel_map:
        st.session_state["w_panel_preset_name"] = p_name
        if "panel_watt" in sb:
            st.session_state[f"p_watt_{p_name}"] = _clamp_float(sb["panel_watt"], 100.0, 2000.0, 580.0)
        if "panel_length_m" in sb:
            st.session_state[f"p_len_{p_name}"] = _clamp_float(sb["panel_length_m"], 0.5, 5.0, 2.278)
        if "panel_width_m" in sb:
            st.session_state[f"p_wid_{p_name}"] = _clamp_float(sb["panel_width_m"], 0.5, 5.0, 1.134)
    if "t_amb_min" in sb:
        st.session_state["w_t_amb_min"] = _clamp_float(sb["t_amb_min"], -40.0, 25.0, -5.0)
    if "t_amb_max" in sb:
        st.session_state["w_t_amb_max"] = _clamp_float(sb["t_amb_max"], 15.0, 60.0, 45.0)

    i_name = str(sb.get("inv_preset_name", inv_names[0] if inv_names else ""))
    if i_name in inv_map:
        st.session_state["w_inv_preset_name"] = i_name
        if "selected_3p_inv_kw" in sb:
            st.session_state[f"inv_kw_{i_name}"] = _clamp_float(sb["selected_3p_inv_kw"], 0.0, 500.0, 0.0)
        if "inv_surge_factor" in sb:
            st.session_state[f"inv_surge_{i_name}"] = _clamp_float(sb["inv_surge_factor"], 1.1, 2.5, 1.5)
        if "max_dc_ac_ratio" in sb:
            st.session_state[f"inv_dcac_{i_name}"] = _clamp_float(sb["max_dc_ac_ratio"], 1.0, 1.6, 1.25)
    if "check_all_active_peak" in sb:
        st.session_state["w_check_all_active_peak"] = bool(sb["check_all_active_peak"])

    if "dc_len_m" in sb:
        st.session_state["w_dc_len_m"] = _clamp_float(sb["dc_len_m"], 1.0, 500.0, 20.0)
    if "ac_len_m" in sb:
        st.session_state["w_ac_len_m"] = _clamp_float(sb["ac_len_m"], 1.0, 500.0, 15.0)
    if "psh" in sb:
        st.session_state["w_psh"] = _clamp_float(sb["psh"], 2.0, 8.0, 5.0)
    if "diversity" in sb:
        st.session_state["w_diversity"] = _clamp_float(sb["diversity"], 0.30, 1.00, 0.75)
    if "pf" in sb:
        st.session_state["w_pf"] = _clamp_float(sb["pf"], 0.75, 1.00, 0.90)
    if "inv_eff" in sb:
        st.session_state["w_inv_eff"] = _clamp_float(sb["inv_eff"], 0.80, 0.99, 0.94)
    if "safety_margin" in sb:
        st.session_state["w_safety_margin"] = _clamp_float(sb["safety_margin"], 1.00, 1.50, 1.15)
    if "pv_auto_mode" in sb:
        st.session_state["s_pv_auto_mode"] = bool(sb["pv_auto_mode"])
    if "pv_manual_strings" in sb:
        st.session_state["s_pv_manual_strings"] = _clamp_int(sb["pv_manual_strings"], 1, 48, 1)
    if "pv_manual_pps" in sb:
        st.session_state["s_pv_manual_pps"] = _clamp_int(sb["pv_manual_pps"], 1, 40, 1)

    sc = payload.get("scenario", {}) if isinstance(payload.get("scenario"), dict) else {}
    if "include_vfd" in sc:
        st.session_state["s_scen_include_vfd"] = bool(sc["include_vfd"])
    if "vfd_surge_cap" in sc:
        st.session_state["s_scen_vfd_surge_cap"] = _clamp_float(sc["vfd_surge_cap"], 1.1, 2.5, 1.5)
    if "include_ups" in sc:
        st.session_state["s_scen_include_ups"] = bool(sc["include_ups"])
    if "ups_short_hours" in sc:
        st.session_state["s_scen_ups_short_hours"] = _clamp_float(sc["ups_short_hours"], 1.0, 48.0, 2.0)
    if "ups_long_hours" in sc:
        st.session_state["s_scen_ups_long_hours"] = _clamp_float(sc["ups_long_hours"], 1.0, 72.0, 6.0)
    elif "ups_hours" in sc:
        st.session_state["s_scen_ups_long_hours"] = _clamp_float(sc["ups_hours"], 1.0, 72.0, 6.0)
    if "heavy_loads" in sc and isinstance(sc["heavy_loads"], list):
        valid_names = set(loads_restored["Appliance"].astype(str).str.strip().tolist())
        st.session_state["s_scen_heavy_loads"] = [str(x).strip() for x in sc["heavy_loads"] if str(x).strip() in valid_names]
    else:
        st.session_state["s_scen_heavy_loads"] = detect_default_heavy_loads(loads_restored, heavy_kw_threshold=3.0, heavy_surge_threshold=2.5)

    pr_meta = payload.get("proposal", {}) if isinstance(payload.get("proposal"), dict) else {}
    for k_src, k_state in [
        ("client_name", "s_prop_client_name"),
        ("project_title", "s_prop_project_title"),
        ("location", "s_prop_location"),
        ("contact", "s_prop_contact"),
        ("number", "s_prop_number"),
        ("date", "s_prop_date"),
        ("excluded_fa", "s_prop_excluded_fa"),
        ("prepared_by", "s_prepared_by"),
    ]:
        if k_src in pr_meta:
            st.session_state[k_state] = str(pr_meta[k_src] or "")
    if "included_solar_cable_m" in pr_meta:
        st.session_state["s_included_solar_cable_m"] = _clamp_int(pr_meta["included_solar_cable_m"], 0, 500, 50)
    if "gen_range_pct" in pr_meta:
        st.session_state["s_gen_range_pct"] = _clamp_int(pr_meta["gen_range_pct"], 0, 25, 6)
    if "include_appendix" in pr_meta:
        st.session_state["s_include_appendix"] = bool(pr_meta["include_appendix"])
    if "include_scenarios" in pr_meta:
        st.session_state["s_prop_include_scenarios"] = bool(pr_meta["include_scenarios"])
    if "include_charts" in pr_meta:
        st.session_state["s_prop_include_charts"] = bool(pr_meta["include_charts"])
    if pr_meta.get("proposal_theme") in ("color_hatched", "color", "bw_hatched"):
        st.session_state["s_prop_theme"] = str(pr_meta["proposal_theme"])
    if "override_specs" in pr_meta:
        st.session_state["s_prop_manual_override"] = bool(pr_meta["override_specs"])
    if "manual_inv_kw" in pr_meta:
        st.session_state["s_prop_manual_inv_kw"] = _clamp_float(pr_meta["manual_inv_kw"], 0.0, 500.0, 0.0)
    if "manual_batt_kwh" in pr_meta:
        st.session_state["s_prop_manual_batt_kwh"] = _clamp_float(pr_meta["manual_batt_kwh"], 0.0, 2000.0, 0.0)
    if "manual_panels" in pr_meta:
        st.session_state["s_prop_manual_panels"] = _clamp_int(pr_meta["manual_panels"], 0, 500, 0)
    if "manual_panel_watt" in pr_meta:
        st.session_state["s_prop_manual_panel_watt"] = _clamp_float(pr_meta["manual_panel_watt"], 100.0, 2000.0, 700.0)

    clean_proj_name = str(project_name or "").strip()
    if source == "cloud":
        st.session_state["active_project_name"] = clean_proj_name
        st.session_state["active_project_source"] = "cloud"
        st.session_state["cloud_project_name_input"] = clean_proj_name
    else:
        existing_cloud = {
            str(r.get("project_name", "")).strip()
            for r in st.session_state.get("cloud_projects_cache", [])
            if isinstance(r, dict)
        }
        suggested_name = clean_proj_name
        if suggested_name and suggested_name in existing_cloud:
            suffix = 2
            while f"{suggested_name}_{suffix}" in existing_cloud:
                suffix += 1
            suggested_name = f"{suggested_name}_{suffix}"
        st.session_state["active_project_name"] = ""
        st.session_state["active_project_source"] = "imported"
        st.session_state["cloud_project_name_input"] = suggested_name
        st.session_state["uploader_ver"] = int(st.session_state.get("uploader_ver", 0)) + 1

    st.session_state["cloud_confirm_overwrite"] = False
    for stale_key in ("docx_bytes", "docx_fp", "excel_bytes", "excel_fp", "report_charts", "report_charts_fp"):
        st.session_state.pop(stale_key, None)


# Apply pending New Project reset or Project Load BEFORE rendering any widgets
if st.session_state.pop("pending_new_project", False):
    _reset_to_new_project(initial_tpl_key)
    st.session_state["cloud_status_notice"] = "Started a new blank project."

if "pending_load_payload" in st.session_state:
    _pending_data = st.session_state.pop("pending_load_payload")
    _pending_name = str(st.session_state.pop("pending_load_name", ""))
    _pending_source = str(st.session_state.pop("pending_load_source", "cloud"))
    _apply_project_payload(_pending_data, _pending_name, source=_pending_source)
    _harvest_n = int(st.session_state.pop("_last_bank_harvest_added", 0))
    _harvest_tag = f" (+{_harvest_n} new loads archived to Appliance Bank)" if _harvest_n > 0 else ""
    if _pending_source == "cloud":
        st.session_state["cloud_status_notice"] = f"Loaded cloud project '{_pending_name}' successfully.{_harvest_tag}"
    else:
        _sug = st.session_state.get("cloud_project_name_input", _pending_name)
        st.session_state["cloud_status_notice"] = (
            f"Imported JSON '{_pending_name}' as a new draft ('{_sug}').{_harvest_tag} Click 'Save to Cloud' to store it separately."
        )


def _on_template_change() -> None:
    tpl_key = st.session_state.get("s_tpl_key", initial_tpl_key)
    if tpl_key not in tpl_keys:
        tpl_key = initial_tpl_key
    st.session_state["s_tpl_key"] = tpl_key
    tpl_apps = building_templates.get(tpl_key, {}).get("appliances", [])
    if tpl_apps:
        new_l = _prepare_loads_df(pd.DataFrame(tpl_apps))
    elif not default_appliances_df.empty:
        new_l = default_appliances_df.copy()
    else:
        new_l = pd.DataFrame(columns=LOAD_COLUMNS)
    new_m = _meters_for_template(tpl_key)
    st.session_state["loads_base_df"] = new_l.copy()
    st.session_state["loads_live_df"] = new_l.copy()
    st.session_state["meters_base_df"] = new_m.copy()
    st.session_state["meters_live_df"] = new_m.copy()
    st.session_state["loads_editor_ver"] += 1
    st.session_state["meters_editor_ver"] += 1
    st.session_state["s_scen_heavy_loads"] = detect_default_heavy_loads(new_l, heavy_kw_threshold=3.0, heavy_surge_threshold=2.5)
    st.session_state.pop("ui_scen_heavy_loads", None)


# -------------------- HEADER --------------------
st.title(t("app_title", lang))
if st.session_state.get("active_project_source") == "cloud" and st.session_state.get("active_project_name"):
    st.caption(t("active_cloud_proj", lang, name=st.session_state["active_project_name"]))
elif st.session_state.get("active_project_source") == "imported":
    st.caption(
        t("imported_draft_proj", lang, name=st.session_state.get("cloud_project_name_input", "Untitled"))
    )
if st.session_state.get("cloud_status_notice"):
    _msg = st.session_state.pop("cloud_status_notice")
    try:
        st.toast(_msg)
    except Exception:
        st.success(_msg)

# Fixed engineering & site constants
cell_temp_rise = 28.0
area_factor = 1.85
soiling = 0.93
temp_factor = 0.88
cloud_factor = 0.95
wiring_factor = 0.97
dc_max_vd_pct = 1.5
batt_max_vd_pct = 1.0
ac_max_vd_pct = 2.0
ac_conductor = "Copper"
ac_phase_override = "Auto (from Meters)"
has_lps = False
use_bill = False
monthly_bill_kwh = 0.0

# Sizing defaults (overridden by active sidebar widgets)
storage_hours = 12.0
cloud_buffer_pct = 15.0
dod = 0.85
batt_eff = 0.95
batt_voltage = 51.2
max_c_rate = 0.5
batt_len_m = 3.0
batt_sizing_mode = BATT_SIZING_MODES[0]
inv_ratio_profile = "2x Inverter (Standard)"
inv_ratio_mult = 2.0
batt_preset_name = st.session_state["w_batt_preset_name"]

# -------------------- SIDEBAR (ALWAYS MOUNTED) --------------------
with st.sidebar:
    cloud_sidebar_box = st.container()

    with st.expander(t("sb_sys_exp", lang), expanded=True):
        system_mode = _lang_selectbox(
            t("sb_sys_mode", lang),
            SYSTEM_MODES,
            canon_key="w_system_mode",
            active_lang=lang,
            default_val=SYSTEM_MODES[0],
            format_func=lambda x: opt_label(x, lang),
        )
        is_no_pv = system_mode == "Backup Only / UPS (No PV)"
        is_no_batt = system_mode == "On-Grid (No Battery)"
        off_grid_mode = system_mode == "Off-Grid (All Loads)"

        if not is_no_batt:
            duration_label = (
                t("sb_dur_ups", lang) if is_no_pv else t("sb_dur_pv", lang)
            )
            dur_key = f"storage_hours_input_{'ups' if is_no_pv else 'pv'}"
            if dur_key not in st.session_state:
                st.session_state[dur_key] = 6.0 if is_no_pv else 12.0
            storage_hours = st.number_input(
                duration_label,
                min_value=1.0,
                max_value=72.0,
                step=1.0,
                key=dur_key,
                help=t("sb_dur_help", lang),
            )

            if not is_no_pv:
                cloud_buffer_pct = st.number_input(
                    t("sb_cloud_buf", lang),
                    min_value=0.0,
                    max_value=50.0,
                    step=5.0,
                    key="cloud_buffer_pct_input",
                    help=t("sb_cloud_buf_help", lang),
                )
            else:
                cloud_buffer_pct = 0.0

            batt_sizing_mode = _lang_selectbox(
                t("sb_batt_method", lang),
                BATT_SIZING_MODES,
                canon_key="w_batt_sizing_mode",
                active_lang=lang,
                default_val=BATT_SIZING_MODES[0],
                format_func=lambda x: opt_label(x, lang),
                help=t("help_batt_method", lang),
            )
            inv_ratio_profile = _lang_selectbox(
                t("sb_batt_rule", lang),
                list(INV_RATIO_PROFILES.keys()),
                canon_key="w_inv_ratio_profile",
                active_lang=lang,
                default_val="2x Inverter (Standard)",
                format_func=lambda x: opt_label(x, lang),
                help=t("help_batt_rule", lang),
            )
            inv_ratio_mult = INV_RATIO_PROFILES.get(inv_ratio_profile, 2.0)

            batt_preset_name = _lang_selectbox(
                t("sb_batt_preset", lang),
                batt_names,
                canon_key="w_batt_preset_name",
                active_lang=lang,
                default_val=batt_names[0] if batt_names else "",
            )
            b_pre = batt_map.get(batt_preset_name, battery_presets[0] if battery_presets else {})

            dod = float(b_pre.get("dod", 0.85))
            batt_eff = float(b_pre.get("eff", 0.95))
            pre_v = float(b_pre.get("voltage", 51.2))
            batt_v_key = f"batt_v_{batt_preset_name}"
            if batt_v_key not in st.session_state or st.session_state.get(batt_v_key) not in VOLT_OPTIONS:
                st.session_state[batt_v_key] = pre_v if pre_v in VOLT_OPTIONS else 51.2
            batt_voltage = _lang_selectbox(
                t("sb_batt_volt", lang),
                VOLT_OPTIONS,
                canon_key=batt_v_key,
                active_lang=lang,
                default_val=pre_v if pre_v in VOLT_OPTIONS else 51.2,
            )

            batt_c_key = f"batt_c_{batt_preset_name}"
            if batt_c_key not in st.session_state:
                st.session_state[batt_c_key] = float(b_pre.get("max_c_rate", 0.5))
            max_c_rate = st.number_input(
                t("sb_batt_crate", lang),
                min_value=0.2,
                max_value=2.0,
                step=0.1,
                key=batt_c_key,
                help=t("help_batt_crate", lang),
            )
            batt_len_m = st.number_input(
                t("sb_batt_len", lang),
                min_value=0.5,
                step=0.5,
                key="w_batt_len_m",
            )

    with st.expander(t("sb_pv_exp", lang), expanded=False):
        panel_preset_name = _lang_selectbox(
            t("sb_panel_preset", lang),
            panel_names,
            canon_key="w_panel_preset_name",
            active_lang=lang,
            default_val=panel_names[0] if panel_names else "",
            disabled=is_no_pv,
        )
        p_pre = panel_map.get(panel_preset_name, panel_presets[0] if panel_presets else {})

        p_watt_key = f"p_watt_{panel_preset_name}"
        if p_watt_key not in st.session_state:
            st.session_state[p_watt_key] = float(p_pre.get("watt", 580.0))
        panel_watt = st.number_input(
            t("sb_panel_watt", lang),
            min_value=100.0,
            step=10.0,
            key=p_watt_key,
            disabled=is_no_pv,
        )
        panel_voc = float(p_pre.get("voc", 51.4))
        panel_vmp = float(p_pre.get("vmp", 43.2))
        panel_imp = float(p_pre.get("imp", 13.43))
        panel_isc = float(p_pre.get("isc", 14.30))
        beta_voc = float(p_pre.get("beta_voc", -0.26))
        beta_vmp = float(p_pre.get("beta_vmp", -0.32))

        p_len_key = f"p_len_{panel_preset_name}"
        if p_len_key not in st.session_state:
            st.session_state[p_len_key] = float(p_pre.get("length_m", 2.278))
        panel_length_m = st.number_input(
            t("sb_panel_len", lang),
            min_value=0.5,
            step=0.01,
            format="%.3f",
            key=p_len_key,
            disabled=is_no_pv,
        )

        p_wid_key = f"p_wid_{panel_preset_name}"
        if p_wid_key not in st.session_state:
            st.session_state[p_wid_key] = float(p_pre.get("width_m", 1.134))
        panel_width_m = st.number_input(
            t("sb_panel_wid", lang),
            min_value=0.5,
            step=0.01,
            format="%.3f",
            key=p_wid_key,
            disabled=is_no_pv,
        )

        t_amb_min = st.number_input(t("sb_tmin", lang), min_value=-40.0, max_value=25.0, step=1.0, key="w_t_amb_min", disabled=is_no_pv)
        t_amb_max = st.number_input(t("sb_tmax", lang), min_value=15.0, max_value=60.0, step=1.0, key="w_t_amb_max", disabled=is_no_pv)

    with st.expander(t("sb_inv_exp", lang), expanded=False):
        inv_preset_name = _lang_selectbox(
            t("sb_inv_preset", lang),
            inv_names,
            canon_key="w_inv_preset_name",
            active_lang=lang,
            default_val=inv_names[0] if inv_names else "",
        )
        i_pre = inv_map.get(inv_preset_name, inverter_presets[0] if inverter_presets else {})

        max_phase_share_pct = float(i_pre.get("phase_share_pct", 50.0))

        inv_kw_key = f"inv_kw_{inv_preset_name}"
        if inv_kw_key not in st.session_state:
            st.session_state[inv_kw_key] = float(i_pre.get("rated_kw", 0.0))
        selected_3p_inv_kw = st.number_input(
            t("sb_inv_fixed", lang),
            min_value=0.0,
            step=1.0,
            key=inv_kw_key,
        )

        inv_surge_key = f"inv_surge_{inv_preset_name}"
        if inv_surge_key not in st.session_state:
            st.session_state[inv_surge_key] = float(i_pre.get("surge_factor", 1.5))
        inv_surge_factor = st.number_input(
            t("sb_inv_surge", lang),
            min_value=1.1,
            max_value=2.5,
            step=0.1,
            key=inv_surge_key,
            help=t("help_inv_surge", lang),
        )

        inv_dcac_key = f"inv_dcac_{inv_preset_name}"
        if inv_dcac_key not in st.session_state:
            st.session_state[inv_dcac_key] = float(i_pre.get("max_dc_ac_ratio", 1.25))
        max_dc_ac_ratio = st.number_input(
            t("sb_inv_dcac", lang),
            min_value=1.00,
            max_value=1.60,
            step=0.05,
            key=inv_dcac_key,
            disabled=is_no_pv,
            help=t("help_inv_dcac", lang),
        )

        check_all_active_peak = st.checkbox(
            t("sb_inv_full_peak", lang),
            key="w_check_all_active_peak",
            help=t("help_inv_full_peak", lang),
        )

        preset_vdc_max = float(i_pre.get("vdc_max", 1000.0))
        preset_mppt_vmin = float(i_pre.get("mppt_vmin", 200.0))
        preset_mppt_vmax = float(i_pre.get("mppt_vmax", 850.0))
        preset_num_mppts = int(i_pre.get("num_mppts", 2))
        preset_max_str_per_mppt = int(i_pre.get("max_str_per_mppt", 2))
        preset_mppt_imp_max = float(i_pre.get("imp_max", 26.0))
        preset_mppt_isc_max = float(i_pre.get("isc_max", 34.0))

    with st.expander(t("sb_cab_exp", lang), expanded=False):
        dc_len_m = st.number_input(t("sb_dc_len", lang), min_value=1.0, step=1.0, key="w_dc_len_m", disabled=is_no_pv)
        ac_len_m = st.number_input(t("sb_ac_len", lang), min_value=1.0, step=1.0, key="w_ac_len_m")
        psh = st.number_input(t("sb_psh", lang), min_value=2.0, max_value=8.0, step=0.1, key="w_psh", disabled=is_no_pv)
        diversity = st.number_input(t("sb_diversity", lang), min_value=0.30, max_value=1.00, step=0.05, key="w_diversity")
        pf = st.number_input(t("sb_pf", lang), min_value=0.75, max_value=1.00, step=0.01, key="w_pf")
        inv_eff = st.number_input(t("sb_inv_eff", lang), min_value=0.80, max_value=0.99, step=0.01, key="w_inv_eff")
        safety_margin = st.number_input(t("sb_margin", lang), min_value=1.00, max_value=1.50, step=0.05, key="w_safety_margin")


# -------------------- KPI PLACEHOLDER + STATEFUL TAB NAVIGATION BAR --------------------
kpi_container = st.container()

active_tab = _lang_radio(
    "Navigation",
    options=NAV_TABS,
    canon_key="active_nav_tab",
    active_lang=lang,
    default_val=TAB_LOADS,
    format_func=lambda x: opt_label(x, lang),
    horizontal=True,
    label_visibility="collapsed",
)

# If user just navigated away from Tab 1, commit any pending editor edits into base_df cleanly
if st.session_state.get("prev_nav_tab") == TAB_LOADS and active_tab != TAB_LOADS:
    _commit_tab1_editors_if_needed()

selected_tpl = st.session_state["s_tpl_key"]

# -------------------- TAB 1 RENDER (ONLY WHEN ACTIVE) OR FAST READ FROM LIVE STATE --------------------
if active_tab == TAB_LOADS:
    selected_tpl = _lang_selectbox(
        t("t1_bldg_type", lang),
        options=tpl_keys,
        canon_key="s_tpl_key",
        active_lang=lang,
        default_val=initial_tpl_key,
        format_func=lambda k: tpl_labels.get(k, k),
        on_change_extra=_on_template_change,
    )
    st.caption(t("t1_caption", lang))

    col_loads, col_meters = st.columns([2.0, 1.0])

    with col_meters:
        st.subheader(t("t1_meters_hdr", lang))
        edited_meters = st.data_editor(
            st.session_state["meters_base_df"],
            key=f"meters_editor_{st.session_state['meters_editor_ver']}",
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Meter": st.column_config.TextColumn(localize_scenario_col("Meter", lang)),
                "Phase": st.column_config.SelectboxColumn(localize_scenario_col("Phase", lang), options=["1P", "3P"]),
                "Amps": st.column_config.NumberColumn(localize_scenario_col("Amps", lang), min_value=10, step=5),
                "ATS": st.column_config.CheckboxColumn(localize_scenario_col("ATS", lang)),
            },
        )

    meters_clean = _prepare_meters_df(edited_meters)
    st.session_state["meters_live_df"] = meters_clean.copy()

    meter_choices = ["Auto"] + meters_clean["Meter"].tolist()
    phase_choices = ["Auto", "R", "S", "T", "L"]

    with col_loads:
        st.subheader(t("t1_loads_hdr", lang))
        edited_loads = st.data_editor(
            st.session_state["loads_base_df"],
            key=f"loads_editor_{st.session_state['loads_editor_ver']}",
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Select": st.column_config.CheckboxColumn(localize_scenario_col("Select", lang)),
                "Appliance": st.column_config.TextColumn(localize_scenario_col("Appliance", lang)),
                "Category": st.column_config.TextColumn(localize_scenario_col("Category", lang)),
                "Load Phase": st.column_config.SelectboxColumn(localize_scenario_col("Load Phase", lang), options=["1P", "3P"]),
                "Qty": st.column_config.NumberColumn(localize_scenario_col("Qty", lang), min_value=1, step=1),
                "Power (W)": st.column_config.NumberColumn(localize_scenario_col("Power (W)", lang), min_value=0, step=50),
                "Hours/Day": st.column_config.NumberColumn(localize_scenario_col("Hours/Day", lang), min_value=0.0, max_value=24.0, step=0.5),
                "Usage Window": st.column_config.SelectboxColumn(localize_scenario_col("Usage Window", lang), options=USAGE_WINDOWS),
                "Backup Max Hours": st.column_config.NumberColumn(localize_scenario_col("Backup Max Hours", lang), min_value=0.0, max_value=72.0, step=0.5),
                "Surge": st.column_config.NumberColumn(localize_scenario_col("Surge", lang), min_value=1.0, max_value=6.0, step=0.5),
                "Critical": st.column_config.CheckboxColumn(localize_scenario_col("Critical", lang)),
                "Pin Meter": st.column_config.SelectboxColumn(localize_scenario_col("Pin Meter", lang), options=meter_choices),
                "Pin Phase": st.column_config.SelectboxColumn(localize_scenario_col("Pin Phase", lang), options=phase_choices),
            },
        )

        with st.expander(t("t1_quick_exp", lang), expanded=False):
            bank_items = st.session_state.get("appliance_bank", [])
            st.markdown(t("t1_bank_hdr", lang, n=len(bank_items)))

            b_c1, b_c2, b_c3 = st.columns([1.5, 1.3, 1.1])
            with b_c1:
                bank_sort_mode = _lang_selectbox(
                    t("t1_bank_sort", lang),
                    options=APPLIANCE_BANK_SORT_MODES,
                    canon_key="s_bank_sort_mode",
                    active_lang=lang,
                    default_val=APPLIANCE_BANK_SORT_MODES[0],
                    format_func=lambda x: opt_label(x, lang),
                )
            with b_c2:
                bank_group_filter = _lang_selectbox(
                    t("t1_bank_filter", lang),
                    options=["All Content Groups"] + CONTENT_GROUP_ORDER,
                    canon_key="s_bank_group_filter",
                    active_lang=lang,
                    default_val="All Content Groups",
                    format_func=lambda x: opt_label(x, lang),
                )
            with b_c3:
                st.write("")
                st.write("")
                if st.button(t("t1_bank_sync", lang), use_container_width=True, help=t("help_bank_sync", lang)):
                    cur_tbl_recs = _prepare_loads_df(edited_loads).to_dict("records")
                    n_new = _harvest_loads_into_bank(cur_tbl_recs, persist=True)
                    if n_new > 0:
                        st.session_state["cloud_status_notice"] = f"Added {n_new} new load(s) to Appliance Bank."
                    else:
                        st.session_state["cloud_status_notice"] = "All current table loads are already in the Appliance Bank."
                    st.rerun()

            filtered_bank = [
                it for it in bank_items
                if (bank_group_filter == "All Content Groups") or (_classify_load_content(it)[1] == bank_group_filter)
            ]
            sorted_bank = _sort_bank_items(filtered_bank, bank_sort_mode)

            if sorted_bank:
                bank_labels = [_format_bank_option(it) for it in sorted_bank]
                bk1, bk2, bk3 = st.columns([3.0, 0.7, 1.1])
                with bk1:
                    chosen_idx = st.selectbox(
                        t("t1_bank_ribbon", lang),
                        options=list(range(len(sorted_bank))),
                        format_func=lambda idx: bank_labels[idx],
                        key="ui_bank_selected_idx",
                    )
                with bk2:
                    bank_add_qty = st.number_input(t("f_qty", lang), min_value=1, value=1, step=1, key="ui_bank_add_qty")
                with bk3:
                    st.write("")
                    st.write("")
                    if st.button(t("t1_bank_add_btn", lang), type="primary", use_container_width=True, key="btn_add_from_bank"):
                        safe_idx = int(chosen_idx) if (chosen_idx is not None and 0 <= int(chosen_idx) < len(sorted_bank)) else 0
                        picked = dict(sorted_bank[safe_idx])
                        new_bank_row = {
                            "Select": True,
                            "Appliance": picked["Appliance"],
                            "Category": picked["Category"],
                            "Load Phase": picked["Load Phase"],
                            "Qty": float(bank_add_qty),
                            "Power (W)": float(picked["Power (W)"]),
                            "Hours/Day": float(picked["Hours/Day"]),
                            "Usage Window": picked["Usage Window"],
                            "Backup Max Hours": float(picked["Backup Max Hours"]),
                            "Surge": float(picked["Surge"]),
                            "Critical": bool(picked["Critical"]),
                            "Pin Meter": "Auto",
                            "Pin Phase": "Auto",
                        }
                        current_loads = _prepare_loads_df(edited_loads)
                        merged_loads = pd.concat([current_loads, pd.DataFrame([new_bank_row])], ignore_index=True)
                        st.session_state["loads_base_df"] = merged_loads.copy()
                        st.session_state["loads_live_df"] = merged_loads.copy()
                        st.session_state["meters_base_df"] = meters_clean.copy()
                        st.session_state["meters_live_df"] = meters_clean.copy()
                        st.session_state["loads_editor_ver"] += 1
                        st.session_state["meters_editor_ver"] += 1
                        st.rerun()
            else:
                st.caption(t("t1_bank_empty", lang))

            st.divider()
            st.markdown(t("t1_manual_hdr", lang))
            with st.form("quick_add_load_form", clear_on_submit=True):
                q1, q2, q3, q4 = st.columns([2.0, 1.0, 1.0, 1.0])
                new_app_name = q1.text_input(t("f_appliance", lang), placeholder=t("f_appliance_ph", lang))
                new_app_cat = q2.selectbox(t("f_category", lang), ["Building", "Rooms", "Outdoor", "Pool", "Parking", "HVAC", "BoilerRoom", "Common", "Other"], format_func=lambda x: opt_label(x, lang))
                new_app_phase = q3.selectbox(t("f_phase", lang), ["1P", "3P"])
                new_app_qty = q4.number_input(t("f_qty", lang), min_value=1, value=1, step=1)

                q5, q6, q7, q8, q9 = st.columns([1.0, 1.0, 1.6, 0.9, 0.9])
                new_app_w = q5.number_input(t("f_power_w", lang), min_value=0.0, value=1000.0, step=50.0)
                new_app_hrs = q6.number_input(t("f_hours", lang), min_value=0.0, max_value=24.0, value=4.0, step=0.5)
                new_app_win = q7.selectbox(t("f_window", lang), USAGE_WINDOWS, index=1, format_func=lambda x: opt_label(x, lang))
                new_app_surge = q8.number_input(t("f_surge", lang), min_value=1.0, max_value=6.0, value=1.0, step=0.5)
                new_app_crit = q9.checkbox(t("f_critical", lang), value=True)

                save_to_bank_chk = st.checkbox(t("t1_save_bank_chk", lang), value=True)
                submitted_load = st.form_submit_button(t("t1_add_load_btn", lang), use_container_width=True)
                if submitted_load and new_app_name.strip():
                    new_row = {
                        "Select": True,
                        "Appliance": new_app_name.strip(),
                        "Category": new_app_cat,
                        "Load Phase": new_app_phase,
                        "Qty": float(new_app_qty),
                        "Power (W)": float(new_app_w),
                        "Hours/Day": float(new_app_hrs),
                        "Usage Window": new_app_win,
                        "Backup Max Hours": 0.0,
                        "Surge": float(new_app_surge),
                        "Critical": bool(new_app_crit),
                        "Pin Meter": "Auto",
                        "Pin Phase": "Auto",
                    }
                    if save_to_bank_chk:
                        _harvest_loads_into_bank([new_row], persist=True)
                    current_loads = _prepare_loads_df(edited_loads)
                    merged_loads = pd.concat([current_loads, pd.DataFrame([new_row])], ignore_index=True)
                    st.session_state["loads_base_df"] = merged_loads.copy()
                    st.session_state["loads_live_df"] = merged_loads.copy()
                    st.session_state["meters_base_df"] = meters_clean.copy()
                    st.session_state["meters_live_df"] = meters_clean.copy()
                    st.session_state["loads_editor_ver"] += 1
                    st.session_state["meters_editor_ver"] += 1
                    st.rerun()

    loads_clean = _prepare_loads_df(edited_loads)
    loads_clean = loads_clean[loads_clean["Appliance"].str.strip() != ""].copy().reset_index(drop=True)
    st.session_state["loads_live_df"] = loads_clean.copy()
else:
    meters_clean = _prepare_meters_df(st.session_state["meters_live_df"])
    loads_clean = _prepare_loads_df(st.session_state["loads_live_df"])
    loads_clean = loads_clean[loads_clean["Appliance"].str.strip() != ""].copy().reset_index(drop=True)


# -------------------- CORE SIZING ENGINE (FAST & CACHED) --------------------
active = loads_clean[loads_clean["Select"]].copy()

running_kw = (active["Qty"] * active["Power (W)"]).sum() / 1000.0 if not active.empty else 0.0
effective_kw = running_kw * diversity
max_surge_delta_kw = (
    ((active["Power (W)"] * (active["Surge"] - 1.0)).clip(lower=0)).max() / 1000.0
    if not active.empty
    else 0.0
)
peak_surge_kw = effective_kw + max_surge_delta_kw

load_daily_kwh = (active["Qty"] * active["Power (W)"] * active["Hours/Day"]).sum() / 1000.0 if not active.empty else 0.0
bill_daily_kwh = monthly_bill_kwh / 30.0
design_daily_kwh = max(load_daily_kwh, bill_daily_kwh) if use_bill else load_daily_kwh

pr = inv_eff * soiling * temp_factor * cloud_factor * wiring_factor
if is_no_pv:
    pv_kwp = 0.0
    req_panels = 0
else:
    pv_kwp = (design_daily_kwh / (psh * pr)) * safety_margin if (psh * pr) > 0 else 0.0
    req_panels = math.ceil((pv_kwp * 1000.0) / panel_watt) if (pv_kwp > 0 and panel_watt > 0) else 0

phase_share_ratio = max_phase_share_pct / 100.0

if ac_phase_override == "3P (400V)":
    ac_is_3p = True
elif ac_phase_override == "1P (230V)":
    ac_is_3p = False
else:
    ats_3p = not meters_clean[(meters_clean["Phase"] == "3P") & (meters_clean["ATS"])].empty
    any_3p = not meters_clean[meters_clean["Phase"] == "3P"].empty
    ac_is_3p = ats_3p if system_mode in ("Hybrid (Backup Critical Loads)", "Backup Only / UPS (No PV)") else any_3p

summary_df, phase_df, unassigned, max_req_meter_inv_kva = _cached_balance_loads(
    loads_clean,
    meters_clean,
    diversity,
    pf,
    phase_share_ratio,
    selected_3p_inv_kw,
    safety_margin,
    off_grid_mode,
    inv_surge_factor,
)

# Unified Inverter Sizing (6 Criteria)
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
pv_auto_mode = bool(st.session_state.get("s_pv_auto_mode", True))
manual_pv_strings_cur = max(1, int(st.session_state.get("s_pv_manual_strings", 1)))
manual_pv_pps_cur = max(1, int(st.session_state.get("s_pv_manual_pps", 1)))
manual_pv_kwp_cur = (manual_pv_strings_cur * manual_pv_pps_cur * panel_watt) / 1000.0 if not is_no_pv else 0.0
pv_kwp_for_inv = pv_kwp if pv_auto_mode else manual_pv_kwp_cur

req_inv_pv_kva = (
    (pv_kwp_for_inv / max_dc_ac_ratio)
    if (not is_no_pv and pv_kwp_for_inv > 0 and max_dc_ac_ratio > 0)
    else 0.0
)

inv_criteria = {
    "Diversified Continuous Load": req_inv_cont_kva,
    "Full Connected Peak Floor": req_inv_full_peak_kva,
    f"System Surge Peak ({inv_surge_factor:g}x)": req_inv_sys_surge_kva,
    f"Heavy Motor Starting ({max_motor_surge_kw:.1f} kW peak)": req_inv_motor_surge_kva,
    "3-Phase Unbalance / Per-Phase Surge": max_req_meter_inv_kva,
    f"PV Array DC/AC Headroom (<= {max_dc_ac_ratio:.2f})": req_inv_pv_kva,
}

best_criterion_label, rec_inv_kva = max(inv_criteria.items(), key=lambda kv: kv[1])
proposed_inv_kw = (
    selected_3p_inv_kw
    if selected_3p_inv_kw > 0
    else pick_standard_inverter_kw(rec_inv_kva)
)

# Auto-match MPPT limits when inverter rating is Auto (0)
if selected_3p_inv_kw > 0:
    inv_vdc_max = preset_vdc_max
    mppt_vmin = preset_mppt_vmin
    mppt_vmax = preset_mppt_vmax
    num_mppts = preset_num_mppts
    max_str_per_mppt = preset_max_str_per_mppt
    mppt_imp_max = preset_mppt_imp_max
    mppt_isc_max = preset_mppt_isc_max
    mppt_spec_note = f"Fixed preset MPPT limits ({inv_preset_name})"
else:
    matched_inv = match_auto_inverter_mppt(proposed_inv_kw, inverter_presets, ac_is_3p=ac_is_3p)
    inv_vdc_max = float(matched_inv["vdc_max"])
    mppt_vmin = float(matched_inv["mppt_vmin"])
    mppt_vmax = float(matched_inv["mppt_vmax"])
    num_mppts = int(matched_inv["num_mppts"])
    max_str_per_mppt = int(matched_inv["max_str_per_mppt"])
    mppt_imp_max = float(matched_inv["imp_max"])
    mppt_isc_max = float(matched_inv["isc_max"])
    mppt_spec_note = str(matched_inv.get("_matched_label", "Auto MPPT limits"))

v_bounds = calc_string_voltage_bounds(
    panel_voc,
    panel_vmp,
    beta_voc,
    beta_vmp,
    t_amb_min,
    t_amb_max,
    cell_temp_rise,
    inv_vdc_max,
    mppt_vmin,
    mppt_vmax,
)

if is_no_pv:
    auto_strings, auto_p_per_s, feasible = 0, 0, True
else:
    auto_strings, auto_p_per_s, feasible = suggest_stringing(
        req_panels,
        v_bounds["n_min_vmp"],
        v_bounds["n_max_voc"],
        int(num_mppts),
        int(max_str_per_mppt),
        panel_imp,
        panel_isc,
        mppt_imp_max,
        mppt_isc_max,
    )

    auto_installed_pv_kwp = (auto_strings * auto_p_per_s * panel_watt / 1000.0) if req_panels > 0 else 0.0
    if pv_auto_mode and selected_3p_inv_kw == 0 and auto_installed_pv_kwp > 0 and max_dc_ac_ratio > 0:
        post_pv_req_kva = auto_installed_pv_kwp / max_dc_ac_ratio
        if post_pv_req_kva > proposed_inv_kw + 1e-9:
            inv_criteria[f"Installed PV DC/AC Headroom (<= {max_dc_ac_ratio:.2f})"] = post_pv_req_kva
            best_criterion_label, rec_inv_kva = max(inv_criteria.items(), key=lambda kv: kv[1])
            proposed_inv_kw = pick_standard_inverter_kw(rec_inv_kva)
            matched_inv = match_auto_inverter_mppt(proposed_inv_kw, inverter_presets, ac_is_3p=ac_is_3p)
            inv_vdc_max = float(matched_inv["vdc_max"])
            mppt_vmin = float(matched_inv["mppt_vmin"])
            mppt_vmax = float(matched_inv["mppt_vmax"])
            num_mppts = int(matched_inv["num_mppts"])
            max_str_per_mppt = int(matched_inv["max_str_per_mppt"])
            mppt_imp_max = float(matched_inv["imp_max"])
            mppt_isc_max = float(matched_inv["isc_max"])
            mppt_spec_note = str(matched_inv.get("_matched_label", "Auto MPPT limits"))
            v_bounds = calc_string_voltage_bounds(
                panel_voc,
                panel_vmp,
                beta_voc,
                beta_vmp,
                t_amb_min,
                t_amb_max,
                cell_temp_rise,
                inv_vdc_max,
                mppt_vmin,
                mppt_vmax,
            )
            auto_strings, auto_p_per_s, feasible = suggest_stringing(
                req_panels,
                v_bounds["n_min_vmp"],
                v_bounds["n_max_voc"],
                int(num_mppts),
                int(max_str_per_mppt),
                panel_imp,
                panel_isc,
                mppt_imp_max,
                mppt_isc_max,
            )

inv_sizing_driver = (
    f"Fixed User/Preset Rating ({selected_3p_inv_kw:g} kW)"
    if selected_3p_inv_kw > 0
    else best_criterion_label
)

# Resolve PV string layout (auto vs persisted manual Tab 2 roof cap override)
if is_no_pv:
    total_strings = 0
    panels_per_string = 0
    installed_panels = 0
elif not pv_auto_mode:
    total_strings = max(1, int(st.session_state.get("s_pv_manual_strings", max(1, auto_strings))))
    panels_per_string = max(1, int(st.session_state.get("s_pv_manual_pps", max(1, auto_p_per_s))))
    installed_panels = total_strings * panels_per_string
elif req_panels <= 0:
    total_strings = 0
    panels_per_string = 0
    installed_panels = 0
else:
    total_strings = auto_strings
    panels_per_string = auto_p_per_s
    installed_panels = total_strings * panels_per_string

installed_pv_kwp = 0.0 if is_no_pv else (installed_panels * panel_watt) / 1000.0
single_panel_m2 = panel_length_m * panel_width_m
net_area_m2 = 0.0 if is_no_pv else installed_panels * single_panel_m2
req_roof_m2 = net_area_m2 * area_factor
dc_ac_ratio = (installed_pv_kwp / proposed_inv_kw) if (not is_no_pv and proposed_inv_kw > 0) else 0.0

mppt_df = pd.DataFrame()
mppt_criticals = []
mppt_warnings = []
if (not is_no_pv) and installed_panels > 0 and active_tab in (TAB_PV, TAB_PROPOSAL, TAB_REPORT):
    mppt_df, mppt_criticals, mppt_warnings = evaluate_mppt_table(
        total_strings,
        panels_per_string,
        int(num_mppts),
        int(max_str_per_mppt),
        panel_watt,
        panel_imp,
        panel_isc,
        v_bounds,
        inv_vdc_max,
        mppt_vmin,
        mppt_vmax,
        mppt_imp_max,
        mppt_isc_max,
    )

# Day / Night Energy Split & Battery Sizing (fast O(N))
energy_split = calc_load_energy_split(
    active_df=active,
    storage_hours=storage_hours,
    system_mode=system_mode,
    cloud_buffer_pct=cloud_buffer_pct,
)

backup_peak_kw = 0.0
backup_required_kwh_raw = energy_split["backup_required_kwh_raw"]
req_batt_kwh = 0.0
req_batt_ah = 0.0
usable_batt_kwh = 0.0
max_batt_cont_kw = 0.0
batt_kwh_energy = 0.0
batt_kwh_power = 0.0
batt_kwh_inv_ratio = 0.0
batt_sizing_driver = "N/A"
pv_daily_gen_kwh = 0.0 if is_no_pv else (installed_pv_kwp * psh * pr)
pv_day_plus_recharge_kwh = (
    energy_split["total_day_kwh"] + (energy_split["backed_single_night_kwh"] / batt_eff if batt_eff > 0 else 0.0)
    if (not is_no_pv and not is_no_batt)
    else 0.0
)
pv_balance_delta_kwh = pv_daily_gen_kwh - pv_day_plus_recharge_kwh
b_items_empty = False

if not is_no_batt:
    b_items = active.copy() if off_grid_mode else active[active["Critical"]].copy()
    if b_items.empty:
        b_items_empty = True
    else:
        backup_peak_kw = ((b_items["Qty"] * b_items["Power (W)"]).sum() / 1000.0) * diversity

    denom = dod * batt_eff * inv_eff
    batt_kwh_energy = backup_required_kwh_raw / denom if denom > 0 else 0.0

    req_dc_discharge_kw = (backup_peak_kw / inv_eff) if inv_eff > 0 else backup_peak_kw
    batt_kwh_power = (req_dc_discharge_kw / max_c_rate) if max_c_rate > 0 else 0.0

    batt_kwh_inv_ratio = (proposed_inv_kw * inv_ratio_mult) if (proposed_inv_kw > 0 and inv_ratio_mult > 0) else 0.0

    if str(batt_sizing_mode or "").startswith("Direct Inverter Ratio") and batt_kwh_inv_ratio > 0:
        if batt_kwh_inv_ratio >= batt_kwh_power:
            req_batt_kwh = batt_kwh_inv_ratio
            batt_sizing_driver = f"Direct Package ({inv_ratio_profile})"
        else:
            req_batt_kwh = batt_kwh_power
            batt_sizing_driver = f"Backup Load C-Rate Floor ({max_c_rate:g}C)"
    else:
        batt_criteria = {
            "Night/Outage Energy Autonomy": batt_kwh_energy,
            f"Backup Load C-Rate ({max_c_rate:g}C)": batt_kwh_power,
            f"Inverter Ratio ({inv_ratio_profile})": batt_kwh_inv_ratio,
        }
        batt_sizing_driver, req_batt_kwh = max(batt_criteria.items(), key=lambda kv: kv[1])
        if req_batt_kwh <= 0:
            batt_sizing_driver = "None"

    req_batt_ah = (req_batt_kwh * 1000.0) / batt_voltage if batt_voltage > 0 else 0.0
    usable_batt_kwh = req_batt_kwh * dod * batt_eff * inv_eff
    max_batt_cont_kw = req_batt_kwh * max_c_rate

# Populate Top KPI Bar immediately
with kpi_container:
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric(
        t("kpi_daily_energy", lang),
        f"{design_daily_kwh:.1f} kWh/d",
        t("kpi_ups_grid_charged", lang) if is_no_pv else t("kpi_pv_gen", lang, val=f"{pv_daily_gen_kwh:.0f}"),
    )
    k2.metric(
        t("kpi_installed_pv", lang),
        t("kpi_none_ups", lang) if is_no_pv else f"{installed_pv_kwp:.2f} kWp",
        t("kpi_no_solar", lang) if is_no_pv else f"{installed_panels} x {panel_watt:g}W",
    )
    k3.metric(t("kpi_proposed_inv", lang), f"{proposed_inv_kw:g} kW", t("kpi_min_kva", lang, val=f"{rec_inv_kva:.1f}"))
    k4.metric(
        t("kpi_batt_cap", lang),
        f"{req_batt_kwh:.2f} kWh" if not is_no_batt else t("kpi_none", lang),
        f"{req_batt_ah:.0f} Ah @ {batt_voltage:g}V" if not is_no_batt else t("kpi_on_grid", lang),
    )
    k5.metric(
        t("kpi_req_roof", lang),
        "0 m2" if is_no_pv else f"{req_roof_m2:.1f} m2",
        t("kpi_no_pv", lang) if is_no_pv else t("kpi_net_area", lang, val=f"{net_area_m2:.1f}"),
    )


# -------------------- LAZY COMPUTATIONS (ONLY RUN FOR TABS THAT NEED THEM) --------------------
panel_spec_live = {
    "watt": panel_watt,
    "voc": panel_voc,
    "vmp": panel_vmp,
    "imp": panel_imp,
    "isc": panel_isc,
    "beta_voc": beta_voc,
    "beta_vmp": beta_vmp,
    "length_m": panel_length_m,
    "width_m": panel_width_m,
}

all_load_names = []
if not loads_clean.empty:
    for _n in loads_clean["Appliance"].astype(str).str.strip().tolist():
        if _n and _n not in all_load_names:
            all_load_names.append(_n)

# Keep canonical heavy load selection valid against current load table
valid_name_set = set(all_load_names)
st.session_state["s_scen_heavy_loads"] = [
    x for x in st.session_state.get("s_scen_heavy_loads", []) if x in valid_name_set
]
selected_heavy_loads = list(st.session_state["s_scen_heavy_loads"])

# Canonical scenario & proposal settings (always available for Cloud Save/Export even from Tab 1)
scen_include_vfd = bool(st.session_state["s_scen_include_vfd"])
scen_vfd_surge = float(st.session_state["s_scen_vfd_surge_cap"])
scen_include_ups = bool(st.session_state["s_scen_include_ups"])
scen_ups_short_h = float(st.session_state["s_scen_ups_short_hours"])
scen_ups_long_h = float(st.session_state["s_scen_ups_long_hours"])
prop_manual_override = bool(st.session_state["s_prop_manual_override"])

# Seed manual proposal specs once if currently zero (no extra scenario run needed)
if float(st.session_state.get("s_prop_manual_inv_kw", 0.0)) <= 0.0 and proposed_inv_kw > 0:
    st.session_state["s_prop_manual_inv_kw"] = round(float(proposed_inv_kw), 1)
if float(st.session_state.get("s_prop_manual_batt_kwh", 0.0)) <= 0.0 and req_batt_kwh > 0:
    st.session_state["s_prop_manual_batt_kwh"] = round(float(req_batt_kwh), 1)
if int(st.session_state.get("s_prop_manual_panels", 0)) <= 0 and installed_panels > 0:
    st.session_state["s_prop_manual_panels"] = int(installed_panels)
if float(st.session_state.get("s_prop_manual_panel_watt", 0.0)) < 100.0:
    st.session_state["s_prop_manual_panel_watt"] = float(panel_watt)

cable_df = pd.DataFrame()
prot_df = pd.DataFrame()
bos_notes = []
if active_tab in (TAB_BOS, TAB_PROPOSAL, TAB_REPORT):
    cable_df, prot_df, bos_notes = _cached_cables_and_protection(
        installed_panels,
        total_strings,
        panels_per_string,
        int(num_mppts),
        panel_imp,
        panel_isc,
        v_bounds,
        dc_len_m,
        dc_max_vd_pct,
        system_mode,
        backup_peak_kw,
        inv_eff,
        batt_voltage,
        batt_len_m,
        batt_max_vd_pct,
        proposed_inv_kw,
        ac_is_3p,
        pf,
        phase_share_ratio,
        ac_len_m,
        ac_max_vd_pct,
        ac_conductor,
        has_lps,
    )


def _compute_scenarios_once():
    """Single cached evaluation for Solar Scenarios (+ optional Company Proposal) and UPS Scenarios."""
    man_arg = None
    if bool(st.session_state["s_prop_manual_override"]):
        man_arg = {
            "label": "Company Proposal: Manual Spec",
            "inv_kw": float(st.session_state["s_prop_manual_inv_kw"]),
            "batt_kwh": 0.0 if is_no_batt else float(st.session_state["s_prop_manual_batt_kwh"]),
            "panels_count": 0 if is_no_pv else int(st.session_state["s_prop_manual_panels"]),
            "panel_watt": float(st.session_state["s_prop_manual_panel_watt"]),
        }

    s_mat, s_res, s_meta = _cached_scenario_comparison(
        loads_df=loads_clean,
        meters_df=meters_clean,
        heavy_load_names=tuple(st.session_state["s_scen_heavy_loads"]),
        vfd_surge_cap=float(st.session_state["s_scen_vfd_surge_cap"]),
        base_system_mode=system_mode,
        panel_spec=panel_spec_live,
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
        storage_hours=storage_hours,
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
        include_vfd_scenario=bool(st.session_state["s_scen_include_vfd"]),
        manual_proposal=man_arg,
        fixed_total_strings=0 if (pv_auto_mode or is_no_pv) else int(total_strings),
        fixed_panels_per_string=0 if (pv_auto_mode or is_no_pv) else int(panels_per_string),
    )

    u_mat, u_res, u_meta = pd.DataFrame(), [], {}
    if bool(st.session_state["s_scen_include_ups"]) or is_no_pv:
        u_mat, u_res, u_meta = _cached_ups_comparison(
            loads_df=loads_clean,
            meters_df=meters_clean,
            heavy_load_names=tuple(st.session_state["s_scen_heavy_loads"]),
            ups_short_hours=float(st.session_state["s_scen_ups_short_hours"]),
            ups_long_hours=float(st.session_state["s_scen_ups_long_hours"]),
            include_vfd_scenario=bool(st.session_state["s_scen_include_vfd"]),
            vfd_surge_cap=float(st.session_state["s_scen_vfd_surge_cap"]),
            panel_spec=panel_spec_live,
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

    return s_mat, s_res, s_meta, u_mat, u_res, u_meta


def _compute_proposal_package(scenario_results: list, ups_results: list):
    scen_a_base = scenario_results[0] if scenario_results else None
    if scen_a_base is not None and not is_no_pv:
        b_inv = float(scen_a_base["proposed_inv_kw"])
        b_batt = 0.0 if is_no_batt else float(scen_a_base["req_batt_kwh"])
        b_panels = int(scen_a_base["installed_panels"])
        b_pwatt = float(scen_a_base["panel_watt"])
        b_src = "Scenario A: Optimized (Auto Engineering Baseline)"
    elif is_no_pv and ups_results:
        u_base = ups_results[0]
        b_inv = float(u_base["proposed_inv_kw"])
        b_batt = 0.0 if is_no_batt else float(u_base["req_batt_kwh"])
        b_panels = 0
        b_pwatt = float(panel_watt)
        b_src = "UPS-1: Economy Essential (No PV)"
    else:
        b_inv = float(proposed_inv_kw)
        b_batt = 0.0 if is_no_batt else float(req_batt_kwh)
        b_panels = 0 if is_no_pv else int(installed_panels)
        b_pwatt = float(panel_watt)
        b_src = "Active Sizing Fallback"

    is_man = bool(st.session_state["s_prop_manual_override"])
    if is_man:
        f_inv = float(st.session_state["s_prop_manual_inv_kw"])
        f_batt = 0.0 if is_no_batt else float(st.session_state["s_prop_manual_batt_kwh"])
        f_panels = 0 if is_no_pv else int(st.session_state["s_prop_manual_panels"])
        f_pwatt = float(st.session_state["s_prop_manual_panel_watt"])
        src_caption = "Company Proposal (Manual) — Synced with Tab 6 & Full BoS Recalculated"
    else:
        f_inv, f_batt, f_panels, f_pwatt = b_inv, b_batt, b_panels, b_pwatt
        src_caption = f"Auto-Locked to {b_src}"

    prop_loads_df = loads_clean.copy()
    heavy_list = st.session_state["s_scen_heavy_loads"]
    if (not is_man) and heavy_list and not prop_loads_df.empty:
        _hset = {str(x).strip() for x in heavy_list}
        _mask_h = prop_loads_df["Appliance"].astype(str).str.strip().isin(_hset)
        prop_loads_df.loc[_mask_h, "Select"] = False
        prop_loads_df.loc[_mask_h, "Critical"] = False

    pkg = _cached_recalc_package_downstream(
        loads_df=prop_loads_df,
        meters_df=meters_clean,
        system_mode=system_mode,
        inv_kw=f_inv,
        batt_kwh=f_batt,
        panels_count=f_panels,
        panel_watt=f_pwatt,
        panel_spec=panel_spec_live,
        inverter_presets=inverter_presets,
        ac_is_3p=ac_is_3p,
        psh=psh,
        pr=pr,
        diversity=diversity,
        pf=pf,
        inv_eff=inv_eff,
        safety_margin=safety_margin,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
        storage_hours=storage_hours,
        cloud_buffer_pct=cloud_buffer_pct,
        dod=dod,
        batt_eff=batt_eff,
        max_c_rate=max_c_rate,
        batt_voltage=batt_voltage,
        t_amb_min=t_amb_min,
        t_amb_max=t_amb_max,
        cell_temp_rise=cell_temp_rise,
        area_factor=area_factor,
        dc_len_m=dc_len_m,
        dc_max_vd_pct=dc_max_vd_pct,
        batt_len_m=batt_len_m,
        batt_max_vd_pct=batt_max_vd_pct,
        ac_len_m=ac_len_m,
        ac_max_vd_pct=ac_max_vd_pct,
        ac_conductor=ac_conductor,
        has_lps=has_lps,
    )
    return (b_inv, b_batt, b_panels, b_pwatt), (f_inv, f_batt, f_panels, f_pwatt), src_caption, pkg


# -------------------- TAB 2: PV, MPPT & ROOF --------------------
if active_tab == TAB_PV:
    st.subheader(t("t2_hdr", lang))

    inv_peak_surge_cap_kw = proposed_inv_kw * inv_surge_factor
    st.caption(
        t(
            "t2_overview_cap",
            lang,
            driver=localize_text_snippet(inv_sizing_driver, lang),
            conn=running_kw,
            eff=effective_kw,
            peak=peak_surge_kw,
            sf=inv_surge_factor,
            scap=inv_peak_surge_cap_kw,
            mppt_note=localize_text_snippet(mppt_spec_note, lang) if not is_no_pv else t("t2_ups_mode_tag", lang),
        )
    )

    if selected_3p_inv_kw > 0 and proposed_inv_kw + 1e-9 < rec_inv_kva:
        st.warning(
            t(
                "t2_warn_fixed_inv",
                lang,
                inv=proposed_inv_kw,
                min_kva=rec_inv_kva,
                driver=localize_text_snippet(best_criterion_label, lang),
            )
        )
    if max_motor_surge_kw > inv_peak_surge_cap_kw and proposed_inv_kw > 0:
        st.warning(
            t(
                "t2_warn_motor_surge",
                lang,
                mpeak=max_motor_surge_kw,
                sf=inv_surge_factor,
                inv=proposed_inv_kw,
                scap=inv_peak_surge_cap_kw,
            )
        )

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric(t("t2_m_daily", lang), f"{design_daily_kwh:.1f} kWh")
    m2.metric(t("t2_m_pr", lang), t("t2_na_nopv", lang) if is_no_pv else f"{pr * 100:.1f}%")
    m3.metric(t("t2_m_req_pv", lang), t("t2_0kwp_ups", lang) if is_no_pv else f"{pv_kwp:.2f} kWp")
    m4.metric(t("t2_m_conn_div", lang), f"{running_kw:.2f} / {effective_kw:.2f} kW", t("t2_d_surge_peak", lang, val=peak_surge_kw))
    m5.metric(t("t2_m_inv", lang), f"{proposed_inv_kw:g} kW", t("t2_d_min_calc", lang, val=rec_inv_kva))

    if is_no_pv:
        st.info(t("t2_ups_info", lang))
    else:
        st.divider()
        st.subheader(t("t2_str_hdr", lang))
        _seed_ui_from_canon("ui_pv_auto_mode", "s_pv_auto_mode", True)
        if pv_auto_mode and auto_strings > 0 and auto_p_per_s > 0:
            # Keep manual defaults synced with latest auto layout until user turns Auto OFF
            if st.session_state.get("s_pv_manual_strings", 1) == 1 and st.session_state.get("s_pv_manual_pps", 1) == 1:
                st.session_state["s_pv_manual_strings"] = int(auto_strings)
                st.session_state["s_pv_manual_pps"] = int(auto_p_per_s)
                st.session_state.pop("ui_pv_manual_strings", None)
                st.session_state.pop("ui_pv_manual_pps", None)
        if st.session_state.get("s_pv_manual_strings", 0) <= 0:
            st.session_state["s_pv_manual_strings"] = max(1, auto_strings)
        if st.session_state.get("s_pv_manual_pps", 0) <= 0:
            st.session_state["s_pv_manual_pps"] = max(1, auto_p_per_s)
        _seed_ui_from_canon("ui_pv_manual_strings", "s_pv_manual_strings", max(1, auto_strings))
        _seed_ui_from_canon("ui_pv_manual_pps", "s_pv_manual_pps", max(1, auto_p_per_s))

        c_mode, c_str, c_pps = st.columns([1.2, 1.0, 1.0])
        with c_mode:
            st.checkbox(
                t("t2_auto_str", lang),
                key="ui_pv_auto_mode",
                on_change=_sync_ui_to_canon,
                args=("ui_pv_auto_mode", "s_pv_auto_mode"),
            )
        if pv_auto_mode:
            with c_str:
                st.caption(t("t2_cap_auto_str", lang, ts=total_strings, mppts=int(num_mppts)))
            with c_pps:
                st.caption(t("t2_cap_auto_pps", lang, pps=panels_per_string, nmin=v_bounds["n_min_vmp"], nmax=v_bounds["n_max_voc"]))
        else:
            with c_str:
                st.number_input(
                    t("t2_total_str", lang),
                    min_value=1,
                    max_value=48,
                    step=1,
                    key="ui_pv_manual_strings",
                    on_change=_sync_ui_to_canon,
                    args=("ui_pv_manual_strings", "s_pv_manual_strings"),
                )
            with c_pps:
                st.number_input(
                    t("t2_pps", lang),
                    min_value=1,
                    max_value=40,
                    step=1,
                    key="ui_pv_manual_pps",
                    on_change=_sync_ui_to_canon,
                    args=("ui_pv_manual_pps", "s_pv_manual_pps"),
                )

        if req_panels > 0 and not feasible and pv_auto_mode:
            st.error(
                t(
                    "t2_err_auto_str",
                    lang,
                    req=req_panels,
                    mppts=int(num_mppts),
                    max_s=int(max_str_per_mppt),
                    nmin=v_bounds["n_min_vmp"],
                    nmax=v_bounds["n_max_voc"],
                )
            )

        p1, p2, p3, p4, p5 = st.columns(5)
        p1.metric(t("t2_p_inst_req", lang), f"{installed_panels} / {req_panels}")
        p2.metric(t("t2_p_dc", lang), f"{installed_pv_kwp:.2f} kWp", t("t2_d_dcac", lang, val=dc_ac_ratio))
        p3.metric(t("t2_p_net", lang), f"{net_area_m2:.1f} m2")
        p4.metric(t("t2_p_roof", lang), f"{req_roof_m2:.1f} m2", t("t2_d_factor", lang, val=area_factor))
        p5.metric(
            t("t2_p_win", lang),
            t("t2_pcs", lang, nmin=v_bounds["n_min_vmp"], nmax=v_bounds["n_max_voc"]),
            t("t2_d_voc", lang, tmin=t_amb_min, voc=v_bounds["voc_cold"]),
        )

        if installed_panels > 0 and not mppt_df.empty:
            for err in mppt_criticals:
                st.error(err)
            for warn in mppt_warnings:
                st.warning(warn)
            st.dataframe(localize_dataframe(mppt_df, "mppt", lang), use_container_width=True, hide_index=True)


# -------------------- TAB 3: BATTERY & DAY/NIGHT --------------------
elif active_tab == TAB_BATT:
    st.subheader(t("t3_hdr", lang))
    if is_no_batt:
        st.info(t("t3_ongrid_info", lang))
    else:
        if b_items_empty:
            st.warning(t("t3_no_crit_warn", lang))

        b1, b2, b3, b4 = st.columns(4)
        b1.metric(
            t("t3_b1", lang),
            f"{backup_required_kwh_raw:.2f} kWh",
            t("t3_d_cloud_incl", lang, val=energy_split["cloud_buffer_kwh"]) if not is_no_pv else t("t3_d_ups_outage", lang, h=storage_hours),
        )
        b2.metric(t("t3_b2", lang), f"{req_batt_kwh:.2f} kWh", localize_text_snippet(batt_sizing_driver, lang))
        b3.metric(t("t3_b3", lang, v=f"{batt_voltage:g}"), f"{req_batt_ah:.0f} Ah")
        b4.metric(t("t3_b4", lang), f"{usable_batt_kwh:.2f} kWh", t("t3_d_discharge", lang, val=max_batt_cont_kw))

        st.caption(
            t(
                "t3_cap_breakdown",
                lang,
                e=batt_kwh_energy,
                pk=backup_peak_kw,
                cr=max_c_rate,
                pw=batt_kwh_power,
                rm=inv_ratio_mult,
                inv=proposed_inv_kw,
                ir=batt_kwh_inv_ratio,
            )
        )

        st.divider()
        st.subheader(t("t3_tod_hdr", lang))
        t1, t2, t3, t4, t5 = st.columns(5)
        t1.metric(
            t("t3_t1_pv", lang) if not is_no_pv else t("t3_t1_grid", lang),
            f"{energy_split['total_day_kwh']:.2f} kWh",
            t("t3_d_backed_day", lang, val=energy_split["backed_day_kwh"]),
        )
        t2.metric(t("t3_t2", lang), f"{energy_split['backed_evening_kwh']:.2f} kWh")
        t3.metric(t("t3_t3", lang), f"{energy_split['backed_late_night_kwh']:.2f} kWh")
        if is_no_pv:
            est_grid_charge_kw = min(proposed_inv_kw * 0.6, req_batt_kwh * 0.4) if req_batt_kwh > 0 else 0.0
            est_charge_h = (req_batt_kwh * dod / est_grid_charge_kw) if est_grid_charge_kw > 0 else 0.0
            t4.metric(t("t3_t4_nopv", lang), "0.00 kWh", t("kpi_no_pv", lang))
            t5.metric(t("t3_t5_ups", lang), f"~{est_charge_h:.1f} h", t("t3_d_charge_at", lang, val=est_grid_charge_kw))
        else:
            t4.metric(t("t3_t4", lang, pct=f"{cloud_buffer_pct:g}"), f"{energy_split['cloud_buffer_kwh']:.2f} kWh")
            t5.metric(
                t("t3_t5_pv", lang),
                f"{pv_balance_delta_kwh:+.1f} kWh/d",
                t("t3_d_gen_vs_need", lang, gen=pv_daily_gen_kwh, need=pv_day_plus_recharge_kwh),
            )

            if pv_balance_delta_kwh < -0.5:
                st.warning(t("t3_warn_pv_deficit", lang, gen=pv_daily_gen_kwh, need=pv_day_plus_recharge_kwh))

        if energy_split["backed_extra_autonomy_kwh"] > 0.01:
            st.caption(t("t3_cap_multiday", lang, h=storage_hours, val=energy_split["backed_extra_autonomy_kwh"]))

        est_autonomy_h = (usable_batt_kwh / backup_peak_kw) if backup_peak_kw > 0 else 0.0
        if req_batt_kwh > 0 and batt_kwh_energy > req_batt_kwh + 1e-6:
            st.warning(
                t(
                    "t3_warn_batt_small",
                    lang,
                    gross=req_batt_kwh,
                    usable=usable_batt_kwh,
                    h=storage_hours,
                    need=batt_kwh_energy,
                    pk=backup_peak_kw,
                    aut=est_autonomy_h,
                )
            )
        if req_batt_kwh > 0 and max_batt_cont_kw + 1e-6 < proposed_inv_kw:
            st.info(
                t(
                    "t3_info_crate",
                    lang,
                    cr=max_c_rate,
                    gross=req_batt_kwh,
                    cont=max_batt_cont_kw,
                    pk=backup_peak_kw,
                    inv=proposed_inv_kw,
                )
            )


# -------------------- TAB 4: METERS & 3-PHASE --------------------
elif active_tab == TAB_PHASE:
    st.subheader(t("t4_hdr", lang))
    if unassigned:
        st.error(t("t4_err_unassigned", lang, items=" | ".join(unassigned)))
    st.dataframe(localize_dataframe(summary_df, "meter_summary", lang), use_container_width=True, hide_index=True)
    st.dataframe(localize_dataframe(phase_df, "phase", lang), use_container_width=True, hide_index=True)


# -------------------- TAB 5: CABLES & PROTECTION (BoS) --------------------
elif active_tab == TAB_BOS:
    st.subheader(t("t5_hdr", lang))
    for note in bos_notes:
        st.info(localize_text_snippet(note, lang))
    if not cable_df.empty:
        st.dataframe(localize_dataframe(cable_df, "cables", lang), use_container_width=True, hide_index=True)
    if not prot_df.empty:
        st.dataframe(localize_dataframe(prot_df, "protection", lang), use_container_width=True, hide_index=True)


# -------------------- TAB 6: SCENARIO COMPARISON --------------------
elif active_tab == TAB_SCENARIOS:
    st.subheader(t("t6_hdr", lang))
    st.caption(t("t6_cap", lang))

    _seed_ui_from_canon("ui_scen_heavy_loads", "s_scen_heavy_loads", selected_heavy_loads)
    # Filter ui_scen_heavy_loads in case a load was renamed/deleted on Tab 1
    st.session_state["ui_scen_heavy_loads"] = [
        x for x in st.session_state["ui_scen_heavy_loads"] if x in valid_name_set
    ]
    _seed_ui_from_canon("ui_scen_include_vfd", "s_scen_include_vfd", False)
    _seed_ui_from_canon("ui_scen_vfd_surge_cap", "s_scen_vfd_surge_cap", 1.5)
    _seed_ui_from_canon("ui_scen_include_ups", "s_scen_include_ups", True)
    _seed_ui_from_canon("ui_scen_ups_short_hours", "s_scen_ups_short_hours", 2.0)
    _seed_ui_from_canon("ui_scen_ups_long_hours", "s_scen_ups_long_hours", 6.0)

    live_heavy = st.multiselect(
        t("t6_heavy_lbl", lang),
        options=all_load_names,
        key="ui_scen_heavy_loads",
        on_change=_sync_ui_to_canon,
        args=("ui_scen_heavy_loads", "s_scen_heavy_loads"),
    )
    st.session_state["s_scen_heavy_loads"] = list(live_heavy)

    sc_c1, sc_c2, sc_c3, sc_c4, sc_c5 = st.columns([1.2, 1.0, 1.2, 0.9, 0.9])
    with sc_c1:
        live_vfd = st.checkbox(
            t("t6_chk_vfd", lang),
            key="ui_scen_include_vfd",
            on_change=_sync_ui_to_canon,
            args=("ui_scen_include_vfd", "s_scen_include_vfd"),
            help=t("help_chk_vfd", lang),
        )
        st.session_state["s_scen_include_vfd"] = bool(live_vfd)
    with sc_c2:
        live_vfd_cap = st.number_input(
            t("t6_vfd_cap", lang),
            min_value=1.1,
            max_value=2.5,
            step=0.1,
            disabled=not st.session_state["s_scen_include_vfd"],
            key="ui_scen_vfd_surge_cap",
            on_change=_sync_ui_to_canon,
            args=("ui_scen_vfd_surge_cap", "s_scen_vfd_surge_cap"),
        )
        st.session_state["s_scen_vfd_surge_cap"] = float(live_vfd_cap)
    with sc_c3:
        live_ups = st.checkbox(
            t("t6_chk_ups", lang),
            key="ui_scen_include_ups",
            on_change=_sync_ui_to_canon,
            args=("ui_scen_include_ups", "s_scen_include_ups"),
            help=t("help_chk_ups", lang),
        )
        st.session_state["s_scen_include_ups"] = bool(live_ups)
    with sc_c4:
        live_ups_s = st.number_input(
            t("t6_ups_s", lang),
            min_value=1.0,
            max_value=48.0,
            step=1.0,
            disabled=not st.session_state["s_scen_include_ups"],
            key="ui_scen_ups_short_hours",
            on_change=_sync_ui_to_canon,
            args=("ui_scen_ups_short_hours", "s_scen_ups_short_hours"),
        )
        st.session_state["s_scen_ups_short_hours"] = float(live_ups_s)
    with sc_c5:
        live_ups_l = st.number_input(
            t("t6_ups_l", lang),
            min_value=1.0,
            max_value=72.0,
            step=1.0,
            disabled=not st.session_state["s_scen_include_ups"],
            key="ui_scen_ups_long_hours",
            on_change=_sync_ui_to_canon,
            args=("ui_scen_ups_long_hours", "s_scen_ups_long_hours"),
        )
        st.session_state["s_scen_ups_long_hours"] = float(live_ups_l)

    _seed_ui_from_canon("ui_t6_man_override", "s_prop_manual_override", False)
    _seed_ui_from_canon("ui_t6_man_inv_kw", "s_prop_manual_inv_kw", round(float(proposed_inv_kw), 1))
    _seed_ui_from_canon("ui_t6_man_batt_kwh", "s_prop_manual_batt_kwh", round(float(req_batt_kwh), 1))
    _seed_ui_from_canon("ui_t6_man_panels", "s_prop_manual_panels", int(installed_panels))
    _seed_ui_from_canon("ui_t6_man_panel_watt", "s_prop_manual_panel_watt", float(panel_watt))

    copy_a_clicked = False
    with st.expander(
        t("t6_man_exp", lang),
        expanded=bool(st.session_state["s_prop_manual_override"]),
    ):
        mp_h1, mp_h2 = st.columns([2.2, 1.0])
        with mp_h1:
            live_man_ov = st.checkbox(
                t("t6_man_chk", lang),
                key="ui_t6_man_override",
                on_change=_sync_ui_to_canon,
                args=("ui_t6_man_override", "s_prop_manual_override"),
            )
            st.session_state["s_prop_manual_override"] = bool(live_man_ov)
        with mp_h2:
            copy_a_clicked = st.button(t("t6_copy_a", lang), key="btn_copy_a_t6", use_container_width=True)

        if st.session_state["s_prop_manual_override"]:
            m6_1, m6_2, m6_3, m6_4 = st.columns(4)
            with m6_1:
                st.session_state["s_prop_manual_inv_kw"] = float(
                    st.number_input(
                        t("t6_m_inv", lang),
                        min_value=1.0,
                        max_value=500.0,
                        step=1.0,
                        key="ui_t6_man_inv_kw",
                        on_change=_sync_ui_to_canon,
                        args=("ui_t6_man_inv_kw", "s_prop_manual_inv_kw"),
                    )
                )
            with m6_2:
                st.session_state["s_prop_manual_batt_kwh"] = float(
                    st.number_input(
                        t("t6_m_batt", lang),
                        min_value=0.0,
                        max_value=2000.0,
                        step=5.0,
                        disabled=is_no_batt,
                        key="ui_t6_man_batt_kwh",
                        on_change=_sync_ui_to_canon,
                        args=("ui_t6_man_batt_kwh", "s_prop_manual_batt_kwh"),
                    )
                )
            with m6_3:
                st.session_state["s_prop_manual_panels"] = int(
                    st.number_input(
                        t("t6_m_panels", lang),
                        min_value=0,
                        max_value=500,
                        step=1,
                        disabled=is_no_pv,
                        key="ui_t6_man_panels",
                        on_change=_sync_ui_to_canon,
                        args=("ui_t6_man_panels", "s_prop_manual_panels"),
                    )
                )
            with m6_4:
                st.session_state["s_prop_manual_panel_watt"] = float(
                    st.number_input(
                        t("t6_m_pwatt", lang),
                        min_value=100.0,
                        max_value=2000.0,
                        step=5.0,
                        disabled=is_no_pv,
                        key="ui_t6_man_panel_watt",
                        on_change=_sync_ui_to_canon,
                        args=("ui_t6_man_panel_watt", "s_prop_manual_panel_watt"),
                    )
                )

    # Single cached scenario computation using guaranteed up-to-date widget values (zero 1-click lag!)
    scenario_matrix_df, scenario_results, scenario_meta, ups_matrix_df, ups_results, ups_meta = _compute_scenarios_once()
    base_a = scenario_results[0] if scenario_results else None

    if copy_a_clicked and base_a is not None:
        st.session_state["s_prop_manual_inv_kw"] = round(float(base_a["proposed_inv_kw"]), 1)
        st.session_state["s_prop_manual_batt_kwh"] = 0.0 if is_no_batt else round(float(base_a["req_batt_kwh"]), 1)
        st.session_state["s_prop_manual_panels"] = 0 if is_no_pv else int(base_a["installed_panels"])
        st.session_state["s_prop_manual_panel_watt"] = float(base_a["panel_watt"])
        for _uk in ("ui_t6_man_inv_kw", "ui_t6_man_batt_kwh", "ui_t6_man_panels", "ui_t6_man_panel_watt",
                    "ui_t7_man_inv_kw", "ui_t7_man_batt_kwh", "ui_t7_man_panels", "ui_t7_man_panel_watt"):
            st.session_state.pop(_uk, None)
        st.rerun()

    if (not pv_auto_mode) and (not is_no_pv) and installed_panels > 0:
        st.info(t("t6_fixed_pv_banner", lang, ts=total_strings, pps=panels_per_string, n=installed_panels, kwp=installed_pv_kwp))
    st.markdown(t("t6_sec1", lang))
    if scenario_results:
        sc_cols = st.columns(len(scenario_results))
        for col, res in zip(sc_cols, scenario_results):
            delta_inv = res["proposed_inv_kw"] - base_a["proposed_inv_kw"]
            raw_head = res["name"].split(":")[0].strip()
            head_map = {
                "Scenario A": "سناریو A",
                "Scenario B": "سناریو B",
                "Scenario C": "سناریو C",
                "Company Proposal": "پیشنهاد شرکت ★",
            }
            card_head = head_map.get(raw_head, raw_head) if lang == "fa" else raw_head
            _d_str = f"⁦{delta_inv:+g} kW⁩"
            if res["name"] == base_a["name"]:
                inv_delta_txt = t("t6_d_base_a", lang)
            elif res.get("is_manual"):
                inv_delta_txt = t("t6_d_man_vs_a", lang, delta=_d_str) if abs(delta_inv) > 1e-6 else t("t6_d_man_eq_a", lang)
            else:
                inv_delta_txt = t("t6_d_vs_a", lang, delta=_d_str) if abs(delta_inv) > 1e-6 else t("t6_d_eq_a", lang)
            pv_badge = "UPS" if res.get("is_no_pv") else f"{res['installed_pv_kwp']:.1f} kWp"
            batt_txt = "No Batt" if res["req_batt_kwh"] <= 0 else f"{res['req_batt_kwh']:.1f} kWh"
            col.metric(
                f"{card_head} — {pv_badge}",
                f"{res['proposed_inv_kw']:g} kW | {batt_txt}",
                inv_delta_txt,
            )

    st.dataframe(localize_dataframe(scenario_matrix_df, "scenario", lang), use_container_width=True, hide_index=True)

    sim_load_df = build_simultaneous_load_matrix(
        loads_df=loads_clean,
        heavy_load_names=st.session_state["s_scen_heavy_loads"],
        scenario_results=scenario_results,
        pf=pf,
        diversity=diversity,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
    )
    if not sim_load_df.empty:
        st.markdown(t("t6_sim_hdr", lang))
        st.caption(t("t6_sim_cap", lang))
        st.dataframe(localize_dataframe(sim_load_df, "simultaneous", lang), use_container_width=True, hide_index=True)

    cur_heavy = st.session_state["s_scen_heavy_loads"]
    if not cur_heavy:
        st.info(t("t6_no_heavy_info", lang))
    else:
        notes_sc = []
        if scenario_meta["inv_saved_a_vs_b_kw"] > 0:
            notes_sc.append(
                t(
                    "t6_save_a_vs_b",
                    lang,
                    loads=", ".join(cur_heavy),
                    inv=scenario_meta["inv_saved_a_vs_b_kw"],
                    batt=scenario_meta["batt_saved_a_vs_b_kwh"],
                )
            )
        if st.session_state["s_scen_include_vfd"]:
            if scenario_meta["inv_saved_c_vs_b_kw"] > 0:
                notes_sc.append(
                    t(
                        "t6_save_vfd",
                        lang,
                        cap=st.session_state["s_scen_vfd_surge_cap"],
                        inv=scenario_meta["inv_saved_c_vs_b_kw"],
                    )
                )
            else:
                notes_sc.append(
                    t(
                        "t6_vfd_same",
                        lang,
                        driver=localize_text_snippet(scenario_meta["b_inv_driver"], lang),
                    )
                )
        if notes_sc:
            st.success(" ".join(notes_sc))

    if st.session_state["s_scen_include_ups"] and ups_results:
        st.divider()
        st.markdown(t("t6_sec2", lang))
        _vfd_part = (
            t("t6_ups_vfd_part", lang, cap=st.session_state["s_scen_vfd_surge_cap"])
            if st.session_state["s_scen_include_vfd"]
            else "."
        )
        st.caption(
            t(
                "t6_ups_cap",
                lang,
                sh=st.session_state["s_scen_ups_short_hours"],
                lh=st.session_state["s_scen_ups_long_hours"],
                vfd_part=_vfd_part,
            )
        )
        u_cols = st.columns(len(ups_results))
        u_base = ups_results[0]
        for col, ures in zip(u_cols, ups_results):
            d_inv = ures["proposed_inv_kw"] - u_base["proposed_inv_kw"]
            d_batt = ures["req_batt_kwh"] - u_base["req_batt_kwh"]
            delta_txt = (
                t("t6_d_base_ups", lang)
                if ures["name"] == u_base["name"]
                else t("t6_d_vs_ups1", lang, dinv=f"⁦{d_inv:+g} kW⁩", dbatt=f"⁦{d_batt:+.1f} kWh⁩")
            )
            col.metric(
                ures["name"].split(":")[0] + f" ({ures['storage_hours']:g}h)",
                f"{ures['proposed_inv_kw']:g} kW | {ures['req_batt_kwh']:.1f} kWh",
                delta_txt,
            )
        st.dataframe(localize_dataframe(ups_matrix_df, "ups", lang), use_container_width=True, hide_index=True)


# -------------------- TAB 7: ON-DEMAND PROPOSAL (DOCX) --------------------
elif active_tab == TAB_PROPOSAL:
    scenario_matrix_df, scenario_results, scenario_meta, ups_matrix_df, ups_results, ups_meta = _compute_scenarios_once()
    (base_prop_inv_kw, base_prop_batt_kwh, base_prop_panels, base_prop_panel_watt), \
        (prop_inv_kw_final, prop_batt_kwh_final, prop_panels_final, prop_panel_watt_final), \
        prop_source_caption, prop_pkg = _compute_proposal_package(scenario_results, ups_results)

    st.subheader(t("t7_hdr", lang))
    st.caption(t("t7_cap", lang))

    for _uk, _ck in [
        ("ui_prop_client_name", "s_prop_client_name"),
        ("ui_prop_project_title", "s_prop_project_title"),
        ("ui_prop_location", "s_prop_location"),
        ("ui_prop_contact", "s_prop_contact"),
        ("ui_prop_number", "s_prop_number"),
        ("ui_prop_date", "s_prop_date"),
        ("ui_prop_excluded_fa", "s_prop_excluded_fa"),
        ("ui_included_solar_cable_m", "s_included_solar_cable_m"),
        ("ui_gen_range_pct", "s_gen_range_pct"),
        ("ui_prepared_by", "s_prepared_by"),
        ("ui_include_appendix", "s_include_appendix"),
        ("ui_t7_man_override", "s_prop_manual_override"),
        ("ui_t7_man_inv_kw", "s_prop_manual_inv_kw"),
        ("ui_t7_man_batt_kwh", "s_prop_manual_batt_kwh"),
        ("ui_t7_man_panels", "s_prop_manual_panels"),
        ("ui_t7_man_panel_watt", "s_prop_manual_panel_watt"),
    ]:
        _seed_ui_from_canon(_uk, _ck)

    p_col1, p_col2 = st.columns(2)
    with p_col1:
        st.text_input(t("t7_client", lang), key="ui_prop_client_name", on_change=_sync_ui_to_canon, args=("ui_prop_client_name", "s_prop_client_name"))
        st.text_input(t("t7_title", lang), key="ui_prop_project_title", on_change=_sync_ui_to_canon, args=("ui_prop_project_title", "s_prop_project_title"))
        st.text_input(t("t7_loc", lang), key="ui_prop_location", on_change=_sync_ui_to_canon, args=("ui_prop_location", "s_prop_location"))
    with p_col2:
        st.text_input(t("t7_contact", lang), key="ui_prop_contact", on_change=_sync_ui_to_canon, args=("ui_prop_contact", "s_prop_contact"))
        st.text_input(t("t7_num", lang), key="ui_prop_number", on_change=_sync_ui_to_canon, args=("ui_prop_number", "s_prop_number"))
        st.text_input(t("t7_date", lang), key="ui_prop_date", on_change=_sync_ui_to_canon, args=("ui_prop_date", "s_prop_date"))

    o_col1, o_col2, o_col3, o_col4 = st.columns([1.5, 1.0, 1.0, 1.0])
    with o_col1:
        st.text_input(t("t7_excl", lang), key="ui_prop_excluded_fa", on_change=_sync_ui_to_canon, args=("ui_prop_excluded_fa", "s_prop_excluded_fa"))
    with o_col2:
        st.number_input(
            t("t7_cable", lang),
            min_value=0,
            max_value=500,
            step=10,
            key="ui_included_solar_cable_m",
            disabled=is_no_pv,
            on_change=_sync_ui_to_canon,
            args=("ui_included_solar_cable_m", "s_included_solar_cable_m"),
        )
    with o_col3:
        st.number_input(
            t("t7_var", lang),
            min_value=0,
            max_value=25,
            step=1,
            key="ui_gen_range_pct",
            disabled=is_no_pv,
            on_change=_sync_ui_to_canon,
            args=("ui_gen_range_pct", "s_gen_range_pct"),
        )
    with o_col4:
        st.text_input(t("t7_prep", lang), key="ui_prepared_by", on_change=_sync_ui_to_canon, args=("ui_prepared_by", "s_prepared_by"))

    st.divider()
    st.markdown(t("t7_eq_hdr", lang))

    ov_head1, ov_head2 = st.columns([2.2, 1.0])
    with ov_head1:
        st.checkbox(
            t("t7_man_chk", lang),
            key="ui_t7_man_override",
            on_change=_sync_ui_to_canon,
            args=("ui_t7_man_override", "s_prop_manual_override"),
        )
    with ov_head2:
        if st.button(t("t7_sync_a", lang), key="btn_copy_a_t7", use_container_width=True):
            st.session_state["s_prop_manual_inv_kw"] = round(base_prop_inv_kw, 1)
            st.session_state["s_prop_manual_batt_kwh"] = round(base_prop_batt_kwh, 1)
            st.session_state["s_prop_manual_panels"] = int(base_prop_panels)
            st.session_state["s_prop_manual_panel_watt"] = float(base_prop_panel_watt)
            for _uk in ("ui_t6_man_inv_kw", "ui_t6_man_batt_kwh", "ui_t6_man_panels", "ui_t6_man_panel_watt",
                        "ui_t7_man_inv_kw", "ui_t7_man_batt_kwh", "ui_t7_man_panels", "ui_t7_man_panel_watt"):
                st.session_state.pop(_uk, None)
            st.rerun()

    if st.session_state["s_prop_manual_override"]:
        mc1, mc2, mc3, mc4 = st.columns(4)
        with mc1:
            st.number_input(
                t("t6_m_inv", lang),
                min_value=1.0,
                max_value=500.0,
                step=1.0,
                key="ui_t7_man_inv_kw",
                on_change=_sync_ui_to_canon,
                args=("ui_t7_man_inv_kw", "s_prop_manual_inv_kw"),
            )
        with mc2:
            st.number_input(
                t("t6_m_batt", lang),
                min_value=0.0,
                max_value=2000.0,
                step=5.0,
                disabled=is_no_batt,
                key="ui_t7_man_batt_kwh",
                on_change=_sync_ui_to_canon,
                args=("ui_t7_man_batt_kwh", "s_prop_manual_batt_kwh"),
            )
        with mc3:
            st.number_input(
                t("t6_m_panels", lang),
                min_value=0,
                max_value=500,
                step=1,
                disabled=is_no_pv,
                key="ui_t7_man_panels",
                on_change=_sync_ui_to_canon,
                args=("ui_t7_man_panels", "s_prop_manual_panels"),
            )
        with mc4:
            st.number_input(
                t("t6_m_pwatt", lang),
                min_value=100.0,
                max_value=2000.0,
                step=5.0,
                disabled=is_no_pv,
                key="ui_t7_man_panel_watt",
                on_change=_sync_ui_to_canon,
                args=("ui_t7_man_panel_watt", "s_prop_manual_panel_watt"),
            )

    prop_pv_kwp_final = prop_pkg["installed_pv_kwp"]
    prop_batt_ah_final = prop_pkg["batt_ah"]
    prop_pv_daily_gen_kwh = prop_pkg["pv_daily_gen_kwh"]
    gen_range_pct = int(st.session_state["s_gen_range_pct"])

    daily_gen_min = 0.0 if (is_no_pv or prop_pv_daily_gen_kwh <= 0) else max(0.0, round(prop_pv_daily_gen_kwh * (1.0 - gen_range_pct / 100.0)))
    daily_gen_max = 0.0 if (is_no_pv or prop_pv_daily_gen_kwh <= 0) else max(daily_gen_min, round(prop_pv_daily_gen_kwh * (1.0 + gen_range_pct / 100.0)))

    _prop_src_disp = (
        t("t7_src_manual", lang)
        if st.session_state["s_prop_manual_override"]
        else t("t7_src_auto", lang, base=localize_scenario_col(prop_source_caption.replace("Auto-Locked to ", ""), lang))
    )
    _pv_part_disp = (
        t("kpi_none_ups", lang)
        if prop_panels_final <= 0
        else t(
            "t7_pv_part",
            lang,
            n=prop_panels_final,
            pw=prop_panel_watt_final,
            kwp=prop_pv_kwp_final,
            ts=prop_pkg["total_strings"],
            pps=prop_pkg["panels_per_string"],
            dcac=prop_pkg["dc_ac_ratio"],
            gmin=daily_gen_min,
            gmax=daily_gen_max,
            perg=prop_pkg["pergola_roof_m2"],
        )
    )
    st.info(
        t(
            "t7_info_summary",
            lang,
            src=_prop_src_disp,
            inv=prop_inv_kw_final,
            ph="سه‌فاز" if (lang == "fa" and ac_is_3p) else ("تک‌فاز" if lang == "fa" else ("3P" if ac_is_3p else "1P")),
            scap=prop_inv_kw_final * inv_surge_factor,
            batt=prop_batt_kwh_final,
            ah=prop_batt_ah_final,
            bv=batt_voltage,
            usable=prop_pkg["usable_batt_kwh"],
            aut=prop_pkg["autonomy_h"],
            pv_part=_pv_part_disp,
        )
    )

    for _err in prop_pkg["mppt_criticals"]:
        st.error(t("t7_mppt_chk", lang, msg=_err))
    for _warn in prop_pkg["mppt_warnings"]:
        st.warning(t("t7_mppt_chk", lang, msg=_warn))

    with st.expander(t("t7_prev_exp", lang), expanded=False):
        if not prop_pkg["mppt_df"].empty:
            st.caption(t("t7_cap_mppt", lang))
            st.dataframe(localize_dataframe(prop_pkg["mppt_df"], "mppt", lang), use_container_width=True, hide_index=True)
        if not prop_pkg["cable_df"].empty:
            st.caption(t("t7_cap_cables", lang))
            st.dataframe(localize_dataframe(prop_pkg["cable_df"], "cables", lang), use_container_width=True, hide_index=True)
        if not prop_pkg["prot_df"].empty:
            st.caption(t("t7_cap_prot", lang))
            st.dataframe(localize_dataframe(prop_pkg["prot_df"], "protection", lang), use_container_width=True, hide_index=True)

    _seed_ui_from_canon("ui_prop_include_scenarios", "s_prop_include_scenarios", True)
    _seed_ui_from_canon("ui_prop_include_charts", "s_prop_include_charts", True)
    t7_opt1, t7_opt2 = st.columns([1.5, 1.5])
    with t7_opt1:
        prop_theme_choice = _lang_selectbox(
            t("t7_theme_lbl", lang),
            options=["color_hatched", "color", "bw_hatched"],
            canon_key="s_prop_theme",
            active_lang=lang,
            default_val="color_hatched",
            format_func=lambda x: opt_label(x, lang),
        )
    with t7_opt2:
        st.checkbox(
            t("t7_inc_scen", lang),
            key="ui_prop_include_scenarios",
            on_change=_sync_ui_to_canon,
            args=("ui_prop_include_scenarios", "s_prop_include_scenarios"),
        )
        st.checkbox(
            t("t7_inc_charts", lang),
            key="ui_prop_include_charts",
            on_change=_sync_ui_to_canon,
            args=("ui_prop_include_charts", "s_prop_include_charts"),
        )
        st.checkbox(
            t("t7_inc_appx", lang),
            key="ui_include_appendix",
            on_change=_sync_ui_to_canon,
            args=("ui_include_appendix", "s_include_appendix"),
        )

    sim_load_prop_df = build_simultaneous_load_matrix(
        loads_df=loads_clean,
        heavy_load_names=st.session_state["s_scen_heavy_loads"],
        scenario_results=scenario_results,
        pf=pf,
        diversity=diversity,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
    )

    prop_fp = _fingerprint({
        "client": st.session_state["s_prop_client_name"],
        "title": st.session_state["s_prop_project_title"],
        "loc": st.session_state["s_prop_location"],
        "contact": st.session_state["s_prop_contact"],
        "num": st.session_state["s_prop_number"],
        "date": st.session_state["s_prop_date"],
        "prep": st.session_state["s_prepared_by"],
        "mode": system_mode,
        "override": bool(st.session_state["s_prop_manual_override"]),
        "panels": prop_panels_final,
        "pw": prop_panel_watt_final,
        "inv": prop_inv_kw_final,
        "ac3p": ac_is_3p,
        "batt": round(prop_batt_kwh_final, 3),
        "bv": batt_voltage,
        "gmin": daily_gen_min,
        "gmax": daily_gen_max,
        "cable": int(st.session_state["s_included_solar_cable_m"]),
        "excl": st.session_state["s_prop_excluded_fa"],
        "appx": bool(st.session_state["s_include_appendix"]),
        "inc_scen": bool(st.session_state["s_prop_include_scenarios"]),
        "inc_charts": bool(st.session_state["s_prop_include_charts"]),
        "theme": prop_theme_choice,
        "scenarios": scenario_matrix_df.to_dict("records") if not scenario_matrix_df.empty else [],
        "meters": meters_clean.to_dict("records"),
        "mppt": prop_pkg["mppt_df"].to_dict("records") if not prop_pkg["mppt_df"].empty else [],
        "cables": prop_pkg["cable_df"].to_dict("records") if not prop_pkg["cable_df"].empty else [],
    })

    if st.button(t("t7_gen_btn", lang), type="primary", use_container_width=True):
        _prop_ch_scen = None
        _prop_ch_24h = None
        if bool(st.session_state["s_prop_include_charts"]) and MATPLOTLIB_AVAILABLE:
            try:
                if is_no_pv and ups_results:
                    _prop_ch_scen = build_ups_scenario_chart(ups_results=ups_results, lang="fa")
                elif scenario_results:
                    _prop_ch_scen = build_scenario_comparison_chart(scenario_results=scenario_results, lang="fa")
                _prop_ch_24h = build_24h_energy_flow_chart(
                    active_df=active,
                    pv_daily_gen_kwh=prop_pv_daily_gen_kwh,
                    req_batt_kwh=prop_batt_kwh_final,
                    dod=dod,
                    batt_eff=batt_eff,
                    inv_eff=inv_eff,
                    system_mode=system_mode,
                    lang="fa",
                )
            except Exception:
                _prop_ch_scen = None
                _prop_ch_24h = None

        st.session_state["docx_bytes"] = build_persian_proposal_docx(
            proposal_title="",
            proposal_subtitle_en="TECHNICAL & ENGINEERING PROPOSAL",
            client_name=st.session_state["s_prop_client_name"],
            project_title=st.session_state["s_prop_project_title"],
            project_location=st.session_state["s_prop_location"],
            contact_person=st.session_state["s_prop_contact"],
            proposal_number=st.session_state["s_prop_number"],
            proposal_date=st.session_state["s_prop_date"],
            provider_company="",
            provider_brand="",
            provider_website="www.Payesh.energy",
            provider_email=FIXED_PROVIDER_EMAIL,
            provider_phone=FIXED_PROVIDER_PHONE,
            prepared_by=st.session_state["s_prepared_by"],
            system_mode=system_mode,
            installed_panels=prop_panels_final,
            panel_watt=prop_panel_watt_final,
            installed_pv_kwp=prop_pv_kwp_final,
            proposed_inv_kw=prop_inv_kw_final,
            ac_is_3p=ac_is_3p,
            installed_kwh=prop_batt_kwh_final,
            daily_gen_min_kwh=daily_gen_min,
            daily_gen_max_kwh=daily_gen_max,
            included_solar_cable_m=0 if (is_no_pv or prop_panels_final <= 0) else int(st.session_state["s_included_solar_cable_m"]),
            excluded_loads_fa=st.session_state["s_prop_excluded_fa"],
            meters_df=meters_clean,
            font_name=FIXED_FONT_NAME,
            include_appendix=bool(st.session_state["s_include_appendix"]),
            mppt_df=prop_pkg["mppt_df"],
            meter_summary_df=prop_pkg["summary_df"],
            cable_df=prop_pkg["cable_df"],
            prot_df=prop_pkg["prot_df"],
            batt_voltage=batt_voltage,
            batt_ah=prop_batt_ah_final,
            scenario_results=scenario_results,
            scenario_matrix_df=scenario_matrix_df,
            simultaneous_df=sim_load_prop_df,
            ups_results=ups_results if scen_include_ups else None,
            heavy_loads=list(st.session_state["s_scen_heavy_loads"]),
            include_scenarios=bool(st.session_state["s_prop_include_scenarios"]),
            include_charts=bool(st.session_state["s_prop_include_charts"]),
            proposal_theme=prop_theme_choice,
            inv_surge_factor=inv_surge_factor,
            phase_share_ratio=phase_share_ratio,
            dod=dod,
            batt_eff=batt_eff,
            inv_eff=inv_eff,
            total_strings=int(prop_pkg.get("total_strings", 0)),
            panels_per_string=int(prop_pkg.get("panels_per_string", 0)),
            pergola_roof_m2=float(prop_pkg.get("pergola_roof_m2", 0.0)),
            autonomy_h=float(prop_pkg.get("autonomy_h", 0.0)),
            chart_scenario_png=_prop_ch_scen,
            chart_24h_png=_prop_ch_24h,
        )
        st.session_state["docx_fp"] = prop_fp

    if "docx_bytes" in st.session_state:
        if st.session_state.get("docx_fp") != prop_fp:
            st.info(t("t7_stale_docx", lang))
        st.download_button(
            label=t("t7_dl_btn", lang),
            data=st.session_state["docx_bytes"],
            file_name="Technical_Solar_Proposal_RAIMAX.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )


# -------------------- TAB 8: AUDIT TRAIL & ON-DEMAND EXCEL --------------------
elif active_tab == TAB_REPORT:
    scenario_matrix_df, scenario_results, scenario_meta, ups_matrix_df, ups_results, ups_meta = _compute_scenarios_once()
    _, (prop_inv_kw_final, prop_batt_kwh_final, prop_panels_final, prop_panel_watt_final), _, prop_pkg = _compute_proposal_package(
        scenario_results, ups_results
    )

    st.subheader(t("t8_hdr", lang))
    st.caption(t("t8_cap", lang))

    sync_report_with_override = False
    if st.session_state["s_prop_manual_override"]:
        _seed_ui_from_canon("ui_sync_report_override", "s_sync_report_override", True)
        st.checkbox(
            t("t8_sync_chk", lang, inv=prop_inv_kw_final, batt=prop_batt_kwh_final, panels=prop_panels_final, pw=prop_panel_watt_final),
            key="ui_sync_report_override",
            on_change=_sync_ui_to_canon,
            args=("ui_sync_report_override", "s_sync_report_override"),
        )
        sync_report_with_override = bool(st.session_state["s_sync_report_override"])

    if sync_report_with_override:
        rep_inv_kw = prop_pkg["inv_kw"]
        rep_batt_kwh = prop_pkg["batt_kwh"]
        rep_batt_ah = prop_pkg["batt_ah"]
        rep_usable_batt_kwh = prop_pkg["usable_batt_kwh"]
        rep_max_batt_cont_kw = prop_pkg["max_batt_cont_kw"]
        rep_panels = prop_pkg["installed_panels"]
        rep_panel_watt = prop_pkg["panel_watt"]
        rep_pv_kwp = prop_pkg["installed_pv_kwp"]
        rep_pv_gen = prop_pkg["pv_daily_gen_kwh"]
        rep_pv_need = prop_pkg["pv_day_plus_recharge_kwh"]
        rep_pv_delta = prop_pkg["pv_balance_delta_kwh"]
        rep_dc_ac = prop_pkg["dc_ac_ratio"]
        rep_v_bounds = prop_pkg["v_bounds"]
        rep_inv_vdc_max = float(prop_pkg["matched_inv"]["vdc_max"])
        rep_mppt_vmin = float(prop_pkg["matched_inv"]["mppt_vmin"])
        rep_mppt_vmax = float(prop_pkg["matched_inv"]["mppt_vmax"])
        rep_total_strings = prop_pkg["total_strings"]
        rep_pps = prop_pkg["panels_per_string"]
        rep_net_area = prop_pkg["net_area_m2"]
        rep_req_roof = prop_pkg["req_roof_m2"]
        rep_mppt_df = prop_pkg["mppt_df"]
        rep_summary_df = prop_pkg["summary_df"]
        rep_phase_df = prop_pkg["phase_df"]
        rep_cable_df = prop_pkg["cable_df"]
        rep_prot_df = prop_pkg["prot_df"]
        rep_energy_split = prop_pkg["energy_split"]
        rep_backup_peak_kw = prop_pkg["backup_peak_kw"]
        rep_batt_inv_ratio = (rep_inv_kw * inv_ratio_mult) if (rep_inv_kw > 0 and inv_ratio_mult > 0) else 0.0
    else:
        rep_inv_kw = proposed_inv_kw
        rep_batt_kwh = req_batt_kwh
        rep_batt_ah = req_batt_ah
        rep_usable_batt_kwh = usable_batt_kwh
        rep_max_batt_cont_kw = max_batt_cont_kw
        rep_panels = installed_panels
        rep_panel_watt = panel_watt
        rep_pv_kwp = installed_pv_kwp
        rep_pv_gen = pv_daily_gen_kwh
        rep_pv_need = pv_day_plus_recharge_kwh
        rep_pv_delta = pv_balance_delta_kwh
        rep_dc_ac = dc_ac_ratio
        rep_v_bounds = v_bounds
        rep_inv_vdc_max = inv_vdc_max
        rep_mppt_vmin = mppt_vmin
        rep_mppt_vmax = mppt_vmax
        rep_total_strings = total_strings
        rep_pps = panels_per_string
        rep_net_area = net_area_m2
        rep_req_roof = req_roof_m2
        rep_mppt_df = mppt_df
        rep_summary_df = summary_df
        rep_phase_df = phase_df
        rep_cable_df = cable_df
        rep_prot_df = prot_df
        rep_energy_split = energy_split
        rep_backup_peak_kw = backup_peak_kw
        rep_batt_inv_ratio = batt_kwh_inv_ratio

    summary_metrics_df = build_detailed_audit_df(
        tpl_label=tpl_labels.get(selected_tpl, selected_tpl),
        system_mode=system_mode,
        is_override=sync_report_with_override,
        psh=psh,
        inv_eff=inv_eff,
        soiling=soiling,
        temp_factor=temp_factor,
        cloud_factor=cloud_factor,
        wiring_factor=wiring_factor,
        pr=pr,
        t_amb_min=t_amb_min,
        t_amb_max=t_amb_max,
        cell_temp_rise=cell_temp_rise,
        diversity=diversity,
        pf=pf,
        safety_margin=safety_margin,
        running_kw=running_kw,
        effective_kw=effective_kw,
        max_surge_delta_kw=max_surge_delta_kw,
        peak_surge_kw=peak_surge_kw,
        max_motor_surge_kw=max_motor_surge_kw,
        design_daily_kwh=design_daily_kwh,
        energy_split=rep_energy_split,
        storage_hours=storage_hours,
        cloud_buffer_pct=cloud_buffer_pct,
        pv_kwp_req=pv_kwp,
        req_panels=req_panels,
        installed_panels=rep_panels,
        panel_watt=rep_panel_watt,
        installed_pv_kwp=rep_pv_kwp,
        pv_daily_gen_kwh=rep_pv_gen,
        pv_day_plus_recharge_kwh=rep_pv_need,
        pv_balance_delta_kwh=rep_pv_delta,
        dc_ac_ratio=rep_dc_ac,
        max_dc_ac_ratio=max_dc_ac_ratio,
        v_bounds=rep_v_bounds,
        inv_vdc_max=rep_inv_vdc_max,
        mppt_vmin=rep_mppt_vmin,
        mppt_vmax=rep_mppt_vmax,
        total_strings=rep_total_strings,
        panels_per_string=rep_pps,
        net_area_m2=rep_net_area,
        req_roof_m2=rep_req_roof,
        area_factor=area_factor,
        req_inv_cont_kva=req_inv_cont_kva,
        req_inv_full_peak_kva=req_inv_full_peak_kva,
        req_inv_sys_surge_kva=req_inv_sys_surge_kva,
        req_inv_motor_surge_kva=req_inv_motor_surge_kva,
        max_req_meter_inv_kva=max_req_meter_inv_kva,
        req_inv_pv_kva=req_inv_pv_kva,
        rec_inv_kva=rec_inv_kva,
        inv_sizing_driver=inv_sizing_driver,
        final_inv_kw=rep_inv_kw,
        inv_surge_factor=inv_surge_factor,
        phase_share_ratio=phase_share_ratio,
        check_all_active_peak=check_all_active_peak,
        ac_is_3p=ac_is_3p,
        dod=dod,
        batt_eff=batt_eff,
        max_c_rate=max_c_rate,
        batt_voltage=batt_voltage,
        backup_peak_kw=rep_backup_peak_kw,
        batt_kwh_energy=batt_kwh_energy,
        batt_kwh_power=batt_kwh_power,
        batt_kwh_inv_ratio=rep_batt_inv_ratio,
        inv_ratio_mult=inv_ratio_mult,
        batt_sizing_mode=batt_sizing_mode,
        batt_sizing_driver=batt_sizing_driver,
        final_batt_kwh=rep_batt_kwh,
        final_batt_ah=rep_batt_ah,
        usable_batt_kwh=rep_usable_batt_kwh,
        max_batt_cont_kw=rep_max_batt_cont_kw,
        dc_len_m=dc_len_m,
        batt_len_m=batt_len_m,
        ac_len_m=ac_len_m,
        scenario_meta=scenario_meta,
        scen_include_vfd=scen_include_vfd,
        scen_vfd_surge=scen_vfd_surge,
        ups_meta=ups_meta if (scen_include_ups and ups_meta) else None,
    )
    st.dataframe(localize_dataframe(summary_metrics_df, "audit", lang), use_container_width=True, hide_index=True)

    st.divider()
    st.subheader(t("t8_sc_hdr", lang))
    st.caption(t("t8_cap_sc_sheet", lang))
    st.dataframe(localize_dataframe(scenario_matrix_df, "scenario", lang), use_container_width=True, hide_index=True)

    sim_load_report_df = build_simultaneous_load_matrix(
        loads_df=loads_clean,
        heavy_load_names=st.session_state["s_scen_heavy_loads"],
        scenario_results=scenario_results,
        pf=pf,
        diversity=diversity,
        phase_share_ratio=phase_share_ratio,
        inv_surge_factor=inv_surge_factor,
    )
    if not sim_load_report_df.empty:
        st.caption(t("t8_sim_cap", lang))
        st.dataframe(localize_dataframe(sim_load_report_df, "simultaneous", lang), use_container_width=True, hide_index=True)

    if scen_include_ups and not ups_matrix_df.empty:
        st.divider()
        st.subheader(t("t8_ups_hdr", lang))
        st.caption(t("t8_cap_ups_sheet", lang))
        st.dataframe(localize_dataframe(ups_matrix_df, "ups", lang), use_container_width=True, hide_index=True)

    excel_fp = _fingerprint({
        "lang": lang,
        "summary": summary_metrics_df.to_dict("records"),
        "scenarios": scenario_matrix_df.to_dict("records"),
        "ups_scenarios": ups_matrix_df.to_dict("records") if not ups_matrix_df.empty else [],
        "loads": loads_clean.to_dict("records"),
        "meters": meters_clean.to_dict("records"),
        "sync_override": sync_report_with_override,
    })

    def _build_all_report_charts() -> dict:
        if not MATPLOTLIB_AVAILABLE:
            return {}
        c1_t = "۱. شبیه‌سازی ۲۴ ساعته خورشیدی، بار و باتری" if lang == "fa" else "1. 24-Hour Modeled PV, Load & Battery Flow"
        c2_t = "۲. توزیع بار و تعادل فازهای کنتورها" if lang == "fa" else "2. Meter & 3-Phase Load Allocation"
        c3_t = "۳. مقایسه سناریوهای خورشیدی + باتری" if lang == "fa" else "3. Solar + Battery Scenario Comparison"
        c4_t = "۴. سهم مصرف انرژی روزانه" if lang == "fa" else "4. Daily Energy Share Breakdown"
        c5_t = "۵. مقایسه سناریوهای UPS (بدون پنل)" if lang == "fa" else "5. UPS-Only Scenarios Comparison (No PV)"
        out_charts = {
            c1_t: build_24h_energy_flow_chart(
                active_df=active,
                pv_daily_gen_kwh=rep_pv_gen,
                req_batt_kwh=rep_batt_kwh,
                dod=dod,
                batt_eff=batt_eff,
                inv_eff=inv_eff,
                system_mode=system_mode,
                lang=lang,
            ),
            c2_t: build_phase_balance_chart(
                phase_df=rep_phase_df,
                pf=pf,
                proposed_inv_kw=rep_inv_kw,
                phase_share_ratio=phase_share_ratio,
                lang=lang,
            ),
            c3_t: build_scenario_comparison_chart(
                scenario_results=scenario_results,
                lang=lang,
            ),
            c4_t: build_energy_share_donut_chart(
                active_df=active,
                energy_split=rep_energy_split,
                lang=lang,
            ),
        }
        if scen_include_ups and ups_results:
            out_charts[c5_t] = build_ups_scenario_chart(
                ups_results=ups_results,
                lang=lang,
            )
        return out_charts

    st.divider()
    st.subheader(t("t8_ch_hdr", lang))
    st.caption(t("t8_ch_cap", lang))

    if not MATPLOTLIB_AVAILABLE:
        st.warning(t("t8_warn_nompl", lang))
    else:
        if st.button(t("t8_ch_btn", lang), use_container_width=True):
            st.session_state["report_charts"] = _build_all_report_charts()
            st.session_state["report_charts_fp"] = excel_fp

        if "report_charts" in st.session_state:
            if st.session_state.get("report_charts_fp") != excel_fp:
                st.info(t("t8_stale_charts", lang))
            charts_dict = st.session_state["report_charts"]
            chart_items = [(t, b) for t, b in charts_dict.items() if b]
            for row_start in range(0, len(chart_items), 2):
                cols_ch = st.columns(2)
                for c_idx, (c_title, c_png) in enumerate(chart_items[row_start : row_start + 2]):
                    with cols_ch[c_idx]:
                        st.image(c_png, caption=c_title, use_container_width=True)

    st.divider()
    if st.button(t("t8_xl_btn", lang), type="primary", use_container_width=True):
        if MATPLOTLIB_AVAILABLE:
            if st.session_state.get("report_charts_fp") != excel_fp or "report_charts" not in st.session_state:
                st.session_state["report_charts"] = _build_all_report_charts()
                st.session_state["report_charts_fp"] = excel_fp
            export_charts = st.session_state.get("report_charts")
        else:
            export_charts = None

        st.session_state["excel_bytes"] = build_excel_report(
            summary_metrics_df=summary_metrics_df,
            loads_df=loads_clean,
            mppt_df=rep_mppt_df,
            meter_summary_df=rep_summary_df,
            phase_df=rep_phase_df,
            cable_df=rep_cable_df,
            prot_df=rep_prot_df,
            scenario_df=scenario_matrix_df,
            chart_images=export_charts,
            ups_scenario_df=ups_matrix_df if (scen_include_ups and not ups_matrix_df.empty) else None,
            scenario_results=scenario_results,
            ups_results=ups_results if (scen_include_ups and ups_results) else None,
            simultaneous_df=sim_load_report_df if not sim_load_report_df.empty else None,
            lang=lang,
        )
        st.session_state["excel_fp"] = excel_fp

    if "excel_bytes" in st.session_state:
        if st.session_state.get("excel_fp") != excel_fp:
            st.info(t("t8_stale_xl", lang))
        st.download_button(
            label=t("t8_xl_dl", lang),
            data=st.session_state["excel_bytes"],
            file_name="solar_engineering_audit_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


# -------------------- SIDEBAR TOP: CLOUD DATABASE SAVE / LOAD (READS CANONICAL STATE) --------------------
current_project_payload = {
    "version": 1,
    "selected_tpl_key": selected_tpl,
    "loads": loads_clean.to_dict("records"),
    "meters": meters_clean.to_dict("records"),
    "sidebar": {
        "system_mode": system_mode,
        "storage_hours": float(storage_hours),
        "cloud_buffer_pct": float(cloud_buffer_pct),
        "batt_sizing_mode": batt_sizing_mode,
        "inv_ratio_profile": inv_ratio_profile,
        "batt_preset_name": batt_preset_name,
        "batt_voltage": float(batt_voltage),
        "max_c_rate": float(max_c_rate),
        "batt_len_m": float(batt_len_m),
        "panel_preset_name": panel_preset_name,
        "panel_watt": float(panel_watt),
        "panel_length_m": float(panel_length_m),
        "panel_width_m": float(panel_width_m),
        "t_amb_min": float(t_amb_min),
        "t_amb_max": float(t_amb_max),
        "inv_preset_name": inv_preset_name,
        "selected_3p_inv_kw": float(selected_3p_inv_kw),
        "inv_surge_factor": float(inv_surge_factor),
        "max_dc_ac_ratio": float(max_dc_ac_ratio),
        "check_all_active_peak": bool(check_all_active_peak),
        "dc_len_m": float(dc_len_m),
        "ac_len_m": float(ac_len_m),
        "psh": float(psh),
        "diversity": float(diversity),
        "pf": float(pf),
        "inv_eff": float(inv_eff),
        "safety_margin": float(safety_margin),
        "pv_auto_mode": bool(st.session_state.get("s_pv_auto_mode", True)),
        "pv_manual_strings": int(st.session_state.get("s_pv_manual_strings", max(1, total_strings))),
        "pv_manual_pps": int(st.session_state.get("s_pv_manual_pps", max(1, panels_per_string))),
    },
    "scenario": {
        "heavy_loads": list(st.session_state["s_scen_heavy_loads"]),
        "include_vfd": bool(st.session_state["s_scen_include_vfd"]),
        "vfd_surge_cap": float(st.session_state["s_scen_vfd_surge_cap"]),
        "include_ups": bool(st.session_state["s_scen_include_ups"]),
        "ups_short_hours": float(st.session_state["s_scen_ups_short_hours"]),
        "ups_long_hours": float(st.session_state["s_scen_ups_long_hours"]),
    },
    "proposal": {
        "client_name": str(st.session_state["s_prop_client_name"]),
        "project_title": str(st.session_state["s_prop_project_title"]),
        "location": str(st.session_state["s_prop_location"]),
        "contact": str(st.session_state["s_prop_contact"]),
        "number": str(st.session_state["s_prop_number"]),
        "date": str(st.session_state["s_prop_date"]),
        "excluded_fa": str(st.session_state["s_prop_excluded_fa"]),
        "included_solar_cable_m": int(st.session_state["s_included_solar_cable_m"]),
        "gen_range_pct": int(st.session_state["s_gen_range_pct"]),
        "prepared_by": str(st.session_state["s_prepared_by"]),
        "include_appendix": bool(st.session_state["s_include_appendix"]),
        "include_scenarios": bool(st.session_state["s_prop_include_scenarios"]),
        "include_charts": bool(st.session_state["s_prop_include_charts"]),
        "proposal_theme": str(st.session_state["s_prop_theme"]),
        "override_specs": bool(st.session_state["s_prop_manual_override"]),
        "manual_inv_kw": float(st.session_state["s_prop_manual_inv_kw"]),
        "manual_batt_kwh": float(st.session_state["s_prop_manual_batt_kwh"]),
        "manual_panels": int(st.session_state["s_prop_manual_panels"]),
        "manual_panel_watt": float(st.session_state["s_prop_manual_panel_watt"]),
    },
}

live_project_summary = (
    f"{proposed_inv_kw:g}kW Inv | "
    + ("UPS" if is_no_pv else f"{installed_pv_kwp:.1f}kWp PV")
    + " | "
    + ("No Batt" if is_no_batt else f"{req_batt_kwh:.1f}kWh Batt")
)

with cloud_sidebar_box:
    with st.expander(t("sb_cloud_exp", lang), expanded=False):
        cloud_ready = is_cloud_configured()
        if "cloud_project_name_input" not in st.session_state:
            st.session_state["cloud_project_name_input"] = st.session_state.get("active_project_name", "")

        if st.button(t("btn_new_proj", lang), use_container_width=True):
            st.session_state["pending_new_project"] = True
            st.rerun()

        proj_name_in = st.text_input(
            t("lbl_proj_name", lang),
            placeholder=t("cl_proj_ph", lang),
            key="cloud_project_name_input",
        )

        if cloud_ready:
            if "cloud_projects_cache" not in st.session_state:
                try:
                    st.session_state["cloud_projects_cache"] = _list_user_cloud_projects()
                    st.session_state["cloud_last_error"] = ""
                except Exception as exc:
                    st.session_state["cloud_projects_cache"] = []
                    st.session_state["cloud_last_error"] = str(exc)

            saved_rows = st.session_state.get("cloud_projects_cache", [])
            existing_names = {
                str(r.get("project_name", "")).strip()
                for r in saved_rows
                if isinstance(r, dict) and r.get("project_name")
            }
            clean_target = proj_name_in.strip()
            active_cloud_name = (
                st.session_state.get("active_project_name", "")
                if st.session_state.get("active_project_source") == "cloud"
                else ""
            )
            name_collision = bool(clean_target) and (clean_target in existing_names) and (clean_target != active_cloud_name)

            confirm_overwrite = False
            if name_collision:
                st.warning(t("cl_warn_exists", lang, name=clean_target))
                confirm_overwrite = st.checkbox(
                    t("chk_overwrite", lang),
                    value=False,
                    key="cloud_confirm_overwrite",
                )

            c_save, c_ref = st.columns([1.6, 1.0])
            if c_save.button(
                t("btn_save_cloud", lang),
                type="primary",
                disabled=(name_collision and not confirm_overwrite),
                use_container_width=True,
            ):
                if not clean_target:
                    st.warning(t("cl_warn_empty", lang))
                else:
                    try:
                        save_project(
                            project_name=clean_target,
                            payload=current_project_payload,
                            client_name=str(st.session_state["s_prop_client_name"]),
                            location=str(st.session_state["s_prop_location"]),
                            summary=live_project_summary,
                        )
                        st.session_state["active_project_name"] = clean_target
                        st.session_state["active_project_source"] = "cloud"
                        st.session_state["cloud_confirm_overwrite"] = False
                        st.session_state["cloud_projects_cache"] = _list_user_cloud_projects()
                        st.session_state["cloud_last_error"] = ""
                        st.success(t("cl_ok_saved", lang, name=clean_target))
                    except Exception as exc:
                        st.error(t("cl_err_save", lang, exc=exc))

            if c_ref.button(t("btn_refresh", lang), use_container_width=True):
                try:
                    st.session_state["cloud_projects_cache"] = _list_user_cloud_projects()
                    st.session_state["cloud_last_error"] = ""
                except Exception as exc:
                    st.session_state["cloud_last_error"] = str(exc)

            if st.session_state.get("cloud_last_error"):
                st.error(st.session_state["cloud_last_error"])

            saved_rows = st.session_state.get("cloud_projects_cache", [])
            if saved_rows:
                row_map = {r["project_name"]: r for r in saved_rows if r.get("project_name")}
                chosen_proj = st.selectbox(
                    t("lbl_saved_cloud", lang),
                    options=list(row_map.keys()),
                    format_func=lambda n: f"{n} ({row_map[n].get('summary', '')})" if row_map[n].get("summary") else n,
                    key="cloud_selected_project",
                )
                meta_row = row_map.get(chosen_proj, {})
                upd_str = str(meta_row.get("updated_at", ""))[:16].replace("T", " ")
                if upd_str:
                    st.caption(t("cl_cap_upd", lang, ts=upd_str))

                c_load, c_del = st.columns(2)
                if c_load.button(t("btn_load_proj", lang), use_container_width=True):
                    try:
                        rec = load_project(chosen_proj)
                        if rec and isinstance(rec.get("payload"), dict):
                            st.session_state["pending_load_payload"] = rec["payload"]
                            st.session_state["pending_load_name"] = chosen_proj
                            st.session_state["pending_load_source"] = "cloud"
                            st.rerun()
                        else:
                            st.error(t("cl_err_notfound", lang))
                    except Exception as exc:
                        st.error(t("cl_err_load", lang, exc=exc))

                confirm_del = st.checkbox(t("chk_confirm_del", lang), value=False, key="cloud_confirm_del")
                if c_del.button(t("btn_delete", lang), disabled=not confirm_del, use_container_width=True):
                    try:
                        delete_project(chosen_proj)
                        st.session_state["cloud_projects_cache"] = _list_user_cloud_projects()
                        if st.session_state.get("active_project_name") == chosen_proj:
                            st.session_state["active_project_name"] = ""
                            st.session_state["active_project_source"] = "new"
                        st.success(t("cl_ok_del", lang, name=chosen_proj))
                        st.rerun()
                    except Exception as exc:
                        st.error(t("cl_err_del", lang, exc=exc))
            else:
                st.caption(t("cl_cap_empty", lang))
        else:
            st.info(t("cl_info_nocfg", lang))
            if st.button(t("btn_test_cloud", lang), use_container_width=True):
                ok, msg = test_connection()
                if ok:
                    st.success(msg)
                else:
                    st.warning(msg)

        st.divider()
        st.caption(t("lbl_local_json", lang))
        safe_file_stem = (proj_name_in.strip() or "solar_project").replace(" ", "_")
        st.download_button(
            label=t("btn_export_json", lang),
            data=json.dumps(current_project_payload, indent=2, ensure_ascii=False).encode("utf-8"),
            file_name=f"{safe_file_stem}.json",
            mime="application/json",
            use_container_width=True,
        )
        uploaded_json = st.file_uploader(
            t("lbl_import_json", lang),
            type=["json"],
            key=f"local_json_uploader_{st.session_state['uploader_ver']}",
        )
        if uploaded_json is not None:
            if st.button(t("btn_load_json", lang), use_container_width=True):
                try:
                    loaded_obj = json.loads(uploaded_json.getvalue().decode("utf-8"))
                    st.session_state["pending_load_payload"] = loaded_obj
                    st.session_state["pending_load_name"] = Path(uploaded_json.name).stem
                    st.session_state["pending_load_source"] = "json"
                    st.rerun()
                except Exception as exc:
                    st.error(t("cl_err_json", lang, exc=exc))

# Remember active tab for next run's Tab 1 delta-commit detection
st.session_state["prev_nav_tab"] = active_tab
