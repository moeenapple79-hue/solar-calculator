import hashlib
import json
import math
from pathlib import Path
import pandas as pd
import streamlit as st

from engine import (
    USAGE_WINDOWS,
    balance_loads,
    build_excel_report,
    build_scenario_comparison,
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
    suggest_stringing,
)
from proposal_docx import build_persian_proposal_docx

st.set_page_config(page_title="Solar PV, Battery & Proposal Generator", layout="wide")

DEFAULT_TEMPLATE_KEY = "standard_house"
FIXED_FONT_NAME = "Tahoma"
FIXED_PROPOSAL_SUBTITLE_EN = "TECHNICAL PROPOSAL"
FIXED_PROVIDER_WEBSITE = "www.payesh.energy"
FIXED_PROVIDER_EMAIL = "info@payesh.energy"
FIXED_PROVIDER_PHONE = "+98 21 91 07 0148"

SYSTEM_MODES = [
    "Hybrid (Backup Critical Loads)",
    "Off-Grid (All Loads)",
    "Backup Only / UPS (No PV)",
    "On-Grid (No Battery)",
]

INV_RATIO_PROFILES = {
    "1x Inverter (Emergency)": 1.0,
    "1.5x Inverter (Cautious)": 1.5,
    "2x Inverter (Standard)": 2.0,
    "3x Inverter (Heavy User)": 3.0,
    "Energy & C-Rate Only (No Inv. Lock)": 0.0,
}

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
    out["Qty"] = out["Qty"].fillna(1.0).astype(float)

    if "Power (W)" not in out.columns:
        out["Power (W)"] = 0.0
    out["Power (W)"] = out["Power (W)"].fillna(0.0).astype(float)

    if "Hours/Day" not in out.columns:
        out["Hours/Day"] = 0.0
    out["Hours/Day"] = out["Hours/Day"].fillna(0.0).astype(float)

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
    out["Backup Max Hours"] = out["Backup Max Hours"].fillna(0.0).astype(float)

    if "Surge" not in out.columns:
        out["Surge"] = 1.0
    out["Surge"] = out["Surge"].fillna(1.0).astype(float)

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


def _meters_for_template(tpl_key: str) -> pd.DataFrame:
    df = get_default_meters_for_template(tpl_key)
    if df is not None and not df.empty:
        return df.copy().reset_index(drop=True)
    return pd.DataFrame([
        {"Meter": "Meter 1 (Main)", "Phase": "1P", "Amps": 32, "ATS": True},
    ])


def _fingerprint(payload: dict) -> str:
    raw = json.dumps(payload, sort_keys=True, default=str).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()[:16]


BASE_DIR = Path(__file__).parent
CATALOG_PATH = BASE_DIR / "data" / "catalog.json"
if not CATALOG_PATH.exists() and (BASE_DIR / "catalog.json").exists():
    CATALOG_PATH = BASE_DIR / "catalog.json"

catalog = load_catalog_data(CATALOG_PATH)

building_templates = catalog.get("building_templates", {})
default_appliances_df = _prepare_loads_df(pd.DataFrame(catalog.get("appliances", [])))
panel_presets = catalog.get("panels", [])
inverter_presets = catalog.get("inverters", [])
battery_presets = catalog.get("batteries", [])

panel_map = {p["name"]: p for p in panel_presets}
inv_map = {i["name"]: i for i in inverter_presets}
batt_map = {b["name"]: b for b in battery_presets}

tpl_keys = list(building_templates.keys()) if building_templates else ["standard_house", "villa"]
if "standard_house" in tpl_keys and tpl_keys[0] != "standard_house":
    tpl_keys.remove("standard_house")
    tpl_keys.insert(0, "standard_house")

tpl_labels = {
    k: building_templates[k].get("label", k) if k in building_templates else k
    for k in tpl_keys
}

initial_tpl_key = DEFAULT_TEMPLATE_KEY if DEFAULT_TEMPLATE_KEY in tpl_keys else tpl_keys[0]
if "selected_tpl_key" not in st.session_state:
    st.session_state["selected_tpl_key"] = initial_tpl_key

initial_tpl_apps = building_templates.get(initial_tpl_key, {}).get("appliances", [])

if "loads_base_df" not in st.session_state:
    if initial_tpl_apps:
        st.session_state["loads_base_df"] = _prepare_loads_df(pd.DataFrame(initial_tpl_apps))
    else:
        st.session_state["loads_base_df"] = default_appliances_df.copy()

if "meters_base_df" not in st.session_state:
    st.session_state["meters_base_df"] = _meters_for_template(initial_tpl_key)

if "loads_editor_ver" not in st.session_state:
    st.session_state["loads_editor_ver"] = 0
if "meters_editor_ver" not in st.session_state:
    st.session_state["meters_editor_ver"] = 0


def _on_template_change():
    tpl_key = st.session_state.get("selected_tpl_key", initial_tpl_key)
    tpl_apps = building_templates.get(tpl_key, {}).get("appliances", [])
    if tpl_apps:
        st.session_state["loads_base_df"] = _prepare_loads_df(pd.DataFrame(tpl_apps))
    elif not default_appliances_df.empty:
        st.session_state["loads_base_df"] = default_appliances_df.copy()
    st.session_state["meters_base_df"] = _meters_for_template(tpl_key)
    st.session_state["loads_editor_ver"] += 1
    st.session_state["meters_editor_ver"] += 1


st.title("Solar PV, Inverter, Battery & Proposal Generator")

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

# Sizing defaults
storage_hours = 12.0
cloud_buffer_pct = 15.0
dod = 0.85
batt_eff = 0.95
batt_voltage = 51.2
max_c_rate = 0.5
batt_len_m = 3.0
batt_sizing_mode = "Auto Max (Energy + C-Rate + Inv. Ratio)"
inv_ratio_profile = "2x Inverter (Standard)"
inv_ratio_mult = 2.0

with st.sidebar:
    with st.expander("1. System & Battery", expanded=True):
        system_mode = st.selectbox("System Architecture", SYSTEM_MODES)
        is_no_pv = system_mode == "Backup Only / UPS (No PV)"
        is_no_batt = system_mode == "On-Grid (No Battery)"
        off_grid_mode = system_mode == "Off-Grid (All Loads)"

        if not is_no_batt:
            duration_label = (
                "Grid Outage Backup Duration (Hours)"
                if is_no_pv
                else "Night / Outage Backup Duration (Hours)"
            )
            default_duration = 6.0 if is_no_pv else 12.0
            storage_hours = st.number_input(
                duration_label,
                min_value=1.0,
                max_value=72.0,
                value=default_duration,
                step=1.0,
                key=f"storage_hours_input_{'ups' if is_no_pv else 'pv'}",
                help="Duration without grid/solar power that the battery must cover.",
            )

            if not is_no_pv:
                cloud_buffer_pct = st.number_input(
                    "Daytime Cloud / Shade Buffer (%)",
                    min_value=0.0,
                    max_value=50.0,
                    value=15.0,
                    step=5.0,
                    key="cloud_buffer_pct_input",
                    help="Extra battery reserve as a percentage of daytime PV-covered load to handle clouds or temporary shading.",
                )
            else:
                cloud_buffer_pct = 0.0

            batt_sizing_mode = st.selectbox(
                "Battery Sizing Method",
                [
                    "Auto Max (Energy + C-Rate + Inv. Ratio)",
                    "Direct Inverter Ratio Package (1x / 1.5x / 2x / 3x)",
                ],
                index=0,
                help="Auto Max picks the largest of Energy, C-Rate, and Inverter Ratio. Direct Package sizes directly by the chosen Inverter Ratio (while showing actual backup hours).",
            )
            inv_ratio_profile = st.selectbox(
                "Battery-to-Inverter Sizing Rule",
                list(INV_RATIO_PROFILES.keys()),
                index=2,
                help="Total battery capacity relative to inverter rating: 1x, 1.5x, 2x, or 3x Inverter.",
            )
            inv_ratio_mult = INV_RATIO_PROFILES[inv_ratio_profile]

            batt_preset_name = st.selectbox("Battery Preset", list(batt_map.keys()), index=0)
            b_pre = batt_map[batt_preset_name]

            dod = float(b_pre.get("dod", 0.85))
            batt_eff = float(b_pre.get("eff", 0.95))
            volt_opts = [24.0, 48.0, 51.2, 200.0, 400.0]
            pre_v = float(b_pre.get("voltage", 51.2))
            v_idx = volt_opts.index(pre_v) if pre_v in volt_opts else 2
            batt_voltage = st.selectbox(
                "Nominal Battery Voltage (V)",
                volt_opts,
                index=v_idx,
                key=f"batt_v_{batt_preset_name}",
            )
            max_c_rate = st.number_input(
                "Battery Max Continuous C-Rate",
                min_value=0.2,
                max_value=2.0,
                value=float(b_pre.get("max_c_rate", 0.5)),
                step=0.1,
                key=f"batt_c_{batt_preset_name}",
                help="Continuous discharge C-rate limit (e.g., 0.5C for LV LiFePO4, 0.8C-1.0C for HV LiFePO4).",
            )
            batt_len_m = st.number_input("Battery Cable Length - One-Way (m)", min_value=0.5, value=3.0, step=0.5)

    with st.expander("2. PV Panel, Site Temp & Roof", expanded=False):
        panel_preset_name = st.selectbox("PV Panel Preset", list(panel_map.keys()), index=0, disabled=is_no_pv)
        p_pre = panel_map[panel_preset_name]

        panel_watt = st.number_input(
            "Panel Power (Wp)",
            min_value=100.0,
            value=float(p_pre.get("watt", 580.0)),
            step=10.0,
            key=f"p_watt_{panel_preset_name}",
            disabled=is_no_pv,
        )
        panel_voc = float(p_pre.get("voc", 51.4))
        panel_vmp = float(p_pre.get("vmp", 43.2))
        panel_imp = float(p_pre.get("imp", 13.43))
        panel_isc = float(p_pre.get("isc", 14.30))
        beta_voc = float(p_pre.get("beta_voc", -0.26))
        beta_vmp = float(p_pre.get("beta_vmp", -0.32))
        panel_length_m = st.number_input(
            "Panel Length (m)",
            min_value=0.5,
            value=float(p_pre.get("length_m", 2.278)),
            step=0.01,
            format="%.3f",
            key=f"p_len_{panel_preset_name}",
            disabled=is_no_pv,
        )
        panel_width_m = st.number_input(
            "Panel Width (m)",
            min_value=0.5,
            value=float(p_pre.get("width_m", 1.134)),
            step=0.01,
            format="%.3f",
            key=f"p_wid_{panel_preset_name}",
            disabled=is_no_pv,
        )

        t_amb_min = st.number_input("Min Ambient Temp (C)", min_value=-40.0, max_value=25.0, value=-5.0, step=1.0, disabled=is_no_pv)
        t_amb_max = st.number_input("Max Ambient Temp (C)", min_value=15.0, max_value=60.0, value=45.0, step=1.0, disabled=is_no_pv)

    with st.expander("3. Inverter & MPPT Limits", expanded=False):
        inv_preset_name = st.selectbox("Inverter Preset", list(inv_map.keys()), index=0)
        i_pre = inv_map[inv_preset_name]

        max_phase_share_pct = float(i_pre.get("phase_share_pct", 50.0))
        selected_3p_inv_kw = st.number_input(
            "Fixed Inverter Rating (kW, 0 = Auto)",
            min_value=0.0,
            value=float(i_pre.get("rated_kw", 0.0)),
            step=1.0,
            key=f"inv_kw_{inv_preset_name}",
        )
        inv_surge_factor = st.number_input(
            "Inverter Safe Surge Factor (x Rated)",
            min_value=1.1,
            max_value=2.5,
            value=float(i_pre.get("surge_factor", 1.5)),
            step=0.1,
            key=f"inv_surge_{inv_preset_name}",
            help="Safe short-term overload factor for motor starting without tripping (typically 1.5x for hybrid inverters).",
        )
        max_dc_ac_ratio = st.number_input(
            "Max PV DC/AC Ratio",
            min_value=1.00,
            max_value=1.60,
            value=float(i_pre.get("max_dc_ac_ratio", 1.25)),
            step=0.05,
            key=f"inv_dcac_{inv_preset_name}",
            disabled=is_no_pv,
            help="Maximum allowed PV array kWp divided by Inverter kW to prevent heavy clipping (typically 1.20-1.25).",
        )
        check_all_active_peak = st.checkbox(
            "Enforce Full Connected Load Peak Check",
            value=True,
            help="Ensures the inverter can handle all selected appliances running simultaneously (running_kw / PF).",
        )

        preset_vdc_max = float(i_pre.get("vdc_max", 1000.0))
        preset_mppt_vmin = float(i_pre.get("mppt_vmin", 200.0))
        preset_mppt_vmax = float(i_pre.get("mppt_vmax", 850.0))
        preset_num_mppts = int(i_pre.get("num_mppts", 2))
        preset_max_str_per_mppt = int(i_pre.get("max_str_per_mppt", 2))
        preset_mppt_imp_max = float(i_pre.get("imp_max", 26.0))
        preset_mppt_isc_max = float(i_pre.get("isc_max", 34.0))

    with st.expander("4. Cabling & Key Factors", expanded=False):
        dc_len_m = st.number_input("DC String Length - One-Way (m)", min_value=1.0, value=20.0, step=1.0, disabled=is_no_pv)
        ac_len_m = st.number_input("AC Output Length - One-Way (m)", min_value=1.0, value=15.0, step=1.0)
        psh = st.number_input("Peak Sun Hours (PSH)", min_value=2.0, max_value=8.0, value=5.0, step=0.1, disabled=is_no_pv)
        diversity = st.number_input("Diversity Factor", min_value=0.30, max_value=1.00, value=0.75, step=0.05)
        pf = st.number_input("Power Factor (cos phi)", min_value=0.75, max_value=1.00, value=0.90, step=0.01)
        inv_eff = st.number_input("Inverter Efficiency", min_value=0.80, max_value=0.99, value=0.94, step=0.01)
        safety_margin = st.number_input("Design Safety Margin", min_value=1.00, max_value=1.50, value=1.15, step=0.05)

kpi_container = st.container()

tab_loads, tab_pv, tab_batt, tab_phase, tab_bos, tab_scenarios, tab_proposal, tab_report = st.tabs([
    "1. Loads & Meters",
    "2. PV, MPPT & Roof",
    "3. Battery & Day/Night",
    "4. Meters & 3-Phase",
    "5. Cables & Protection",
    "6. Scenario Comparison",
    "7. Proposal (DOCX)",
    "8. Technical Reports",
])

with tab_loads:
    selected_tpl = st.selectbox(
        "Building Type",
        options=tpl_keys,
        key="selected_tpl_key",
        format_func=lambda k: tpl_labels.get(k, k),
        on_change=_on_template_change,
    )
    st.caption(
        "Usage Window separates Daytime (PV), Evening Peak (18-24), Overnight (18-06), and 24h Base loads. "
        "Backup Max Hours: 0 = automatic from Usage Window; set >0 to explicitly override that load's backup hours."
    )

    col_loads, col_meters = st.columns([2.0, 1.0])

    with col_meters:
        st.subheader("Meters & ATS Setup")
        edited_meters = st.data_editor(
            st.session_state["meters_base_df"],
            key=f"meters_editor_{st.session_state['meters_editor_ver']}",
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Meter": st.column_config.TextColumn("Meter"),
                "Phase": st.column_config.SelectboxColumn("Phase", options=["1P", "3P"]),
                "Amps": st.column_config.NumberColumn("Amps", min_value=10, step=5),
                "ATS": st.column_config.CheckboxColumn("ATS"),
            },
        )

    meters_clean = edited_meters.dropna(subset=["Meter"]).copy()
    meters_clean["Meter"] = meters_clean["Meter"].astype(str).str.strip()
    meters_clean = meters_clean[meters_clean["Meter"] != ""].copy()
    meters_clean["Phase"] = meters_clean["Phase"].fillna("1P").astype(str)
    meters_clean["Amps"] = meters_clean["Amps"].fillna(25).astype(float)
    meters_clean["ATS"] = meters_clean["ATS"].fillna(False).astype(bool)

    meter_choices = ["Auto"] + meters_clean["Meter"].tolist()
    phase_choices = ["Auto", "R", "S", "T", "L"]

    with col_loads:
        st.subheader("Appliances & Pin/Lock Loads")
        edited_loads = st.data_editor(
            st.session_state["loads_base_df"],
            key=f"loads_editor_{st.session_state['loads_editor_ver']}",
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Select": st.column_config.CheckboxColumn("Select"),
                "Appliance": st.column_config.TextColumn("Appliance"),
                "Category": st.column_config.TextColumn("Category"),
                "Load Phase": st.column_config.SelectboxColumn("Phase", options=["1P", "3P"]),
                "Qty": st.column_config.NumberColumn("Qty", min_value=1, step=1),
                "Power (W)": st.column_config.NumberColumn("Power (W)", min_value=0, step=50),
                "Hours/Day": st.column_config.NumberColumn("Hours/Day", min_value=0.0, max_value=24.0, step=0.5),
                "Usage Window": st.column_config.SelectboxColumn("Usage Window", options=USAGE_WINDOWS),
                "Backup Max Hours": st.column_config.NumberColumn("Backup Max Hours (0=Auto)", min_value=0.0, max_value=72.0, step=0.5),
                "Surge": st.column_config.NumberColumn("Surge", min_value=1.0, max_value=6.0, step=0.5),
                "Critical": st.column_config.CheckboxColumn("Critical (ATS)"),
                "Pin Meter": st.column_config.SelectboxColumn("Pin Meter", options=meter_choices),
                "Pin Phase": st.column_config.SelectboxColumn("Pin Phase", options=phase_choices),
            },
        )

        with st.expander("Quick Add Load", expanded=False):
            with st.form("quick_add_load_form", clear_on_submit=True):
                q1, q2, q3, q4 = st.columns([2.0, 1.0, 1.0, 1.0])
                new_app_name = q1.text_input("Appliance", placeholder="e.g. Elevator 10kW or Split AC")
                new_app_cat = q2.selectbox("Category", ["Building", "Rooms", "Outdoor", "Pool", "Parking", "HVAC", "Other"])
                new_app_phase = q3.selectbox("Phase", ["1P", "3P"])
                new_app_qty = q4.number_input("Qty", min_value=1, value=1, step=1)

                q5, q6, q7, q8, q9 = st.columns([1.0, 1.0, 1.6, 0.9, 0.9])
                new_app_w = q5.number_input("Power (W)", min_value=0.0, value=1000.0, step=50.0)
                new_app_hrs = q6.number_input("Hours/Day", min_value=0.0, max_value=24.0, value=4.0, step=0.5)
                new_app_win = q7.selectbox("Usage Window", USAGE_WINDOWS, index=1)
                new_app_surge = q8.number_input("Surge", min_value=1.0, max_value=6.0, value=1.0, step=0.5)
                new_app_crit = q9.checkbox("Critical", value=True)

                submitted_load = st.form_submit_button("Add Load", use_container_width=True)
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
                    current_loads = _prepare_loads_df(edited_loads)
                    st.session_state["loads_base_df"] = pd.concat(
                        [current_loads, pd.DataFrame([new_row])], ignore_index=True
                    )
                    st.session_state["meters_base_df"] = edited_meters.copy().reset_index(drop=True)
                    st.session_state["loads_editor_ver"] += 1
                    st.session_state["meters_editor_ver"] += 1
                    st.rerun()

# -------------------- CLEAN & NORMALIZE LIVE LOADS --------------------
loads_clean = _prepare_loads_df(edited_loads)
loads_clean = loads_clean[loads_clean["Appliance"].str.strip() != ""].copy()

active = loads_clean[loads_clean["Select"]].copy()
excluded_df = loads_clean[~loads_clean["Select"]].copy()

running_kw = (active["Qty"] * active["Power (W)"]).sum() / 1000.0
effective_kw = running_kw * diversity
max_surge_delta_kw = (
    ((active["Power (W)"] * (active["Surge"] - 1.0)).clip(lower=0)).max() / 1000.0
    if not active.empty
    else 0.0
)
peak_surge_kw = effective_kw + max_surge_delta_kw

load_daily_kwh = (active["Qty"] * active["Power (W)"] * active["Hours/Day"]).sum() / 1000.0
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

summary_df, phase_df, unassigned, max_req_meter_inv_kva = balance_loads(
    loads_clean,
    meters_clean,
    diversity,
    pf,
    phase_share_ratio,
    selected_3p_inv_kw,
    safety_margin,
    off_grid_mode,
    inv_surge_factor=inv_surge_factor,
)

# -------------------- UNIFIED INVERTER SIZING (kVA / Nameplate kW) --------------------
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
    if selected_3p_inv_kw == 0 and auto_installed_pv_kwp > 0 and max_dc_ac_ratio > 0:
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

mppt_df = pd.DataFrame()
total_strings = 0
panels_per_string = 0
installed_panels = 0
installed_pv_kwp = 0.0
net_area_m2 = 0.0
req_roof_m2 = 0.0
dc_ac_ratio = 0.0

with tab_pv:
    st.subheader("PV Array & Inverter Overview")

    inv_peak_surge_cap_kw = proposed_inv_kw * inv_surge_factor
    st.caption(
        f"Governing Inverter Criterion: **{inv_sizing_driver}** | "
        f"Connected Load: **{running_kw:.2f} kW** | Diversified: **{effective_kw:.2f} kW** | "
        f"System Peak w/ Surge: **{peak_surge_kw:.2f} kW** | "
        f"Inverter Surge Cap ({inv_surge_factor:g}x): **{inv_peak_surge_cap_kw:.1f} kW**"
        + (f" | {mppt_spec_note}" if not is_no_pv else " | UPS / No-PV Mode")
    )

    if selected_3p_inv_kw > 0 and proposed_inv_kw + 1e-9 < rec_inv_kva:
        st.warning(
            f"Fixed inverter rating ({proposed_inv_kw:g} kW) is below calculated minimum ({rec_inv_kva:.2f} kVA "
            f"driven by {best_criterion_label}). Consider increasing the inverter size or setting Fixed Rating to 0 (Auto)."
        )
    if max_motor_surge_kw > inv_peak_surge_cap_kw and proposed_inv_kw > 0:
        st.warning(
            f"Single motor starting peak ({max_motor_surge_kw:.1f} kW) exceeds {inv_surge_factor:g}x surge capability "
            f"of a {proposed_inv_kw:g} kW inverter ({inv_peak_surge_cap_kw:.1f} kW): consider a larger inverter or soft-starter/VFD."
        )

    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Daily Energy (Design)", f"{design_daily_kwh:.1f} kWh")
    m2.metric("Performance Ratio (PR)", "N/A (No PV)" if is_no_pv else f"{pr * 100:.1f}%")
    m3.metric("Required PV Array", "0 kWp (UPS)" if is_no_pv else f"{pv_kwp:.2f} kWp")
    m4.metric("Connected / Diversified", f"{running_kw:.2f} / {effective_kw:.2f} kW", f"Surge Peak: {peak_surge_kw:.2f} kW")
    m5.metric("Proposed Commercial Inv.", f"{proposed_inv_kw:g} kW", f"Min calc: {rec_inv_kva:.2f} kVA")

    if is_no_pv:
        st.info(
            "Backup Only / UPS (No PV) mode selected: PV array, roof area, and MPPT stringing are skipped. "
            "The inverter is sized for loads, motor surge, and phase balance, and charges the battery from the grid."
        )
    else:
        st.divider()
        st.subheader("Panel Count, Roof Area & MPPT Stringing")
        c_mode, c_str, c_pps = st.columns([1.2, 1.0, 1.0])
        with c_mode:
            auto_mode = st.checkbox("Auto-optimize string layout", value=True)
        if auto_mode:
            total_strings = auto_strings
            panels_per_string = auto_p_per_s
            with c_str:
                st.caption(f"Auto Strings: **{total_strings}** (across {int(num_mppts)} MPPTs)")
            with c_pps:
                st.caption(
                    f"Panels / String: **{panels_per_string}** "
                    f"(Valid Range: {v_bounds['n_min_vmp']} to {v_bounds['n_max_voc']})"
                )
        else:
            with c_str:
                total_strings = int(st.number_input("Total Strings", min_value=1, max_value=48, value=max(1, auto_strings), step=1))
            with c_pps:
                panels_per_string = int(st.number_input("Panels per String", min_value=1, max_value=40, value=max(1, auto_p_per_s), step=1))

        if req_panels > 0 and not feasible and auto_mode:
            st.error(
                f"Auto stringing could not fit all {req_panels} panels cleanly within current MPPT limits "
                f"({int(num_mppts)} MPPTs x {int(max_str_per_mppt)} strings, {v_bounds['n_min_vmp']}-{v_bounds['n_max_voc']} panels/string). "
                "Select a larger inverter preset or adjust stringing manually."
            )

        installed_panels = total_strings * panels_per_string if req_panels > 0 else 0
        installed_pv_kwp = (installed_panels * panel_watt) / 1000.0
        single_panel_m2 = panel_length_m * panel_width_m
        net_area_m2 = installed_panels * single_panel_m2
        req_roof_m2 = net_area_m2 * area_factor
        dc_ac_ratio = (installed_pv_kwp / proposed_inv_kw) if proposed_inv_kw > 0 else 0.0

        p1, p2, p3, p4, p5 = st.columns(5)
        p1.metric("Panels (Installed / Req)", f"{installed_panels} / {req_panels}")
        p2.metric("Installed DC Array", f"{installed_pv_kwp:.2f} kWp", f"DC/AC: {dc_ac_ratio:.2f}")
        p3.metric("Net Panel Area", f"{net_area_m2:.1f} m2")
        p4.metric("Required Roof Area", f"{req_roof_m2:.1f} m2", f"Factor x{area_factor:.2f}")
        p5.metric("String Voltage Window", f"{v_bounds['n_min_vmp']}-{v_bounds['n_max_voc']} pcs", f"Voc@{t_amb_min:g}C: {v_bounds['voc_cold']:.1f}V")

        if installed_panels > 0:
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
            for err in mppt_criticals:
                st.error(err)
            for warn in mppt_warnings:
                st.warning(warn)
            st.dataframe(mppt_df, use_container_width=True, hide_index=True)

# -------------------- DAY/NIGHT ENERGY SPLIT & BATTERY SIZING --------------------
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

with tab_batt:
    st.subheader("Total Battery Capacity & Day / Evening / Overnight Balance")
    if is_no_batt:
        st.info("On-Grid mode selected: no battery bank is required.")
    else:
        b_items = active.copy() if off_grid_mode else active[active["Critical"]].copy()

        if b_items.empty:
            st.warning("No active load is assigned for battery backup (check 'Select' and 'Critical').")
        else:
            backup_peak_kw = ((b_items["Qty"] * b_items["Power (W)"]).sum() / 1000.0) * diversity

        denom = dod * batt_eff * inv_eff
        batt_kwh_energy = backup_required_kwh_raw / denom if denom > 0 else 0.0

        req_dc_discharge_kw = (backup_peak_kw / inv_eff) if inv_eff > 0 else backup_peak_kw
        batt_kwh_power = (req_dc_discharge_kw / max_c_rate) if max_c_rate > 0 else 0.0

        batt_kwh_inv_ratio = (proposed_inv_kw * inv_ratio_mult) if (proposed_inv_kw > 0 and inv_ratio_mult > 0) else 0.0

        if batt_sizing_mode.startswith("Direct Inverter Ratio") and batt_kwh_inv_ratio > 0:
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

        b1, b2, b3, b4 = st.columns(4)
        b1.metric(
            "Battery Energy Need (AC)",
            f"{backup_required_kwh_raw:.2f} kWh",
            f"Incl. Cloud Buffer: +{energy_split['cloud_buffer_kwh']:.2f} kWh" if not is_no_pv else f"UPS Outage: {storage_hours:g}h",
        )
        b2.metric("Total Battery Capacity", f"{req_batt_kwh:.2f} kWh", f"Rule: {batt_sizing_driver}")
        b3.metric(f"Capacity @ {batt_voltage:g}V", f"{req_batt_ah:.0f} Ah")
        b4.metric("Usable AC / Max Cont. Power", f"{usable_batt_kwh:.2f} kWh", f"Discharge: {max_batt_cont_kw:.1f} kW")

        st.caption(
            f"Sizing Breakdown -> Energy: **{batt_kwh_energy:.2f} kWh** | "
            f"Backup Peak C-Rate ({backup_peak_kw:.2f} kW @ {max_c_rate:g}C): **{batt_kwh_power:.2f} kWh** | "
            f"Inverter Ratio ({inv_ratio_mult:g}x of {proposed_inv_kw:g} kW): **{batt_kwh_inv_ratio:.2f} kWh**"
        )

        st.divider()
        st.subheader("Time-of-Day Energy Profile & Recharge Balance")
        t1, t2, t3, t4, t5 = st.columns(5)
        t1.metric(
            "Daytime (PV Direct)" if not is_no_pv else "Grid-Served Portion",
            f"{energy_split['total_day_kwh']:.2f} kWh",
            f"Backed Day: {energy_split['backed_day_kwh']:.2f} kWh",
        )
        t2.metric("Evening Peak (18-24)", f"{energy_split['backed_evening_kwh']:.2f} kWh")
        t3.metric("After Midnight (00-06)", f"{energy_split['backed_late_night_kwh']:.2f} kWh")
        if is_no_pv:
            est_grid_charge_kw = min(proposed_inv_kw * 0.6, req_batt_kwh * 0.4) if req_batt_kwh > 0 else 0.0
            est_charge_h = (req_batt_kwh * dod / est_grid_charge_kw) if est_grid_charge_kw > 0 else 0.0
            t4.metric("Cloud / Shade Buffer", "0.00 kWh", "No PV")
            t5.metric("Est. Grid Recharge Time", f"~{est_charge_h:.1f} h", f"@ ~{est_grid_charge_kw:.1f} kW")
        else:
            t4.metric(f"Cloud Buffer ({cloud_buffer_pct:g}%)", f"{energy_split['cloud_buffer_kwh']:.2f} kWh")
            t5.metric(
                "PV Day + Recharge Balance",
                f"{pv_balance_delta_kwh:+.1f} kWh/d",
                f"Gen {pv_daily_gen_kwh:.1f} vs Need {pv_day_plus_recharge_kwh:.1f}",
            )

            if pv_balance_delta_kwh < -0.5:
                st.warning(
                    f"PV daily generation ({pv_daily_gen_kwh:.1f} kWh/day) is below Daytime Load + Battery Recharge "
                    f"requirement ({pv_day_plus_recharge_kwh:.1f} kWh/day). In Off-Grid mode or extended outages, "
                    "the battery may not recharge to 100% from solar alone; consider adding PV panels or using grid assist."
                )

        if energy_split["backed_extra_autonomy_kwh"] > 0.01:
            st.caption(
                f"Multi-day / >12h autonomy reserve ({storage_hours:g}h total) adds "
                f"**+{energy_split['backed_extra_autonomy_kwh']:.2f} kWh** beyond the single-night profile."
            )

        est_autonomy_h = (usable_batt_kwh / backup_peak_kw) if backup_peak_kw > 0 else 0.0
        if req_batt_kwh > 0 and batt_kwh_energy > req_batt_kwh + 1e-6:
            st.warning(
                f"Selected package ({req_batt_kwh:.1f} kWh gross / {usable_batt_kwh:.1f} kWh usable AC) is smaller than "
                f"full {storage_hours:g}h backup energy need ({batt_kwh_energy:.1f} kWh gross). "
                f"Estimated autonomy at {backup_peak_kw:.1f} kW backup peak: ~{est_autonomy_h:.1f} hours."
            )
        if req_batt_kwh > 0 and max_batt_cont_kw + 1e-6 < proposed_inv_kw:
            st.info(
                f"Note: At {max_c_rate:g}C continuous discharge, a {req_batt_kwh:.1f} kWh battery delivers up to "
                f"{max_batt_cont_kw:.1f} kW continuously (sufficient for {backup_peak_kw:.1f} kW backup peak, "
                f"but below the {proposed_inv_kw:g} kW inverter max rating). Select a higher Inverter Ratio or higher C-rate battery if full inverter load on battery is required."
            )

with tab_phase:
    st.subheader("Optimized Meter & 3-Phase Allocation")
    if unassigned:
        st.error("Unassigned / Pin conflict loads: " + " | ".join(unassigned))
    st.dataframe(summary_df, use_container_width=True, hide_index=True)
    st.dataframe(phase_df, use_container_width=True, hide_index=True)

cable_df, prot_df, bos_notes = calc_cables_and_protection(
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

with tab_bos:
    st.subheader("DC / AC Cable Sizing & Protection Devices (BoS)")
    for note in bos_notes:
        st.info(note)
    if not cable_df.empty:
        st.dataframe(cable_df, use_container_width=True, hide_index=True)
    if not prot_df.empty:
        st.dataframe(prot_df, use_container_width=True, hide_index=True)

with kpi_container:
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric(
        "Daily Energy",
        f"{design_daily_kwh:.1f} kWh/d",
        "UPS (Grid Charged)" if is_no_pv else f"PV Gen: {pv_daily_gen_kwh:.0f} kWh/d",
    )
    k2.metric(
        "Installed PV",
        "None (UPS)" if is_no_pv else f"{installed_pv_kwp:.2f} kWp",
        "No Solar Panels" if is_no_pv else f"{installed_panels} x {panel_watt:g}W",
    )
    k3.metric("Proposed Inverter", f"{proposed_inv_kw:g} kW", f"Min: {rec_inv_kva:.1f} kVA")
    k4.metric(
        "Battery Capacity",
        f"{req_batt_kwh:.2f} kWh" if not is_no_batt else "None",
        f"{req_batt_ah:.0f} Ah @ {batt_voltage:g}V" if not is_no_batt else "On-Grid",
    )
    k5.metric(
        "Required Roof",
        "0 m2" if is_no_pv else f"{req_roof_m2:.1f} m2",
        "No PV" if is_no_pv else f"Net: {net_area_m2:.1f} m2",
    )

# -------------------- TAB 6: SCENARIO COMPARISON --------------------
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

default_heavy_loads = [
    n for n in detect_default_heavy_loads(loads_clean, heavy_kw_threshold=3.0, heavy_surge_threshold=2.5)
    if n in all_load_names
]

with tab_scenarios:
    st.subheader("Engineering Scenario Comparison (Optimized vs. Full DOL vs. VFD / UPS)")
    st.caption(
        "Compare how heavy / high-surge loads (e.g., central chiller, 3P jet pumps, elevators) impact inverter, PV, "
        "and battery sizing across Grid-Only, Direct-On-Line (DOL), VFD/Soft-Starter, and UPS-Only options."
    )

    sc_c1, sc_c2, sc_c3, sc_c4 = st.columns([2.4, 1.0, 1.0, 1.0])
    with sc_c1:
        selected_heavy_loads = st.multiselect(
            "Heavy / Optional Loads (Grid-Only in A, Included in B & C)",
            options=all_load_names,
            default=default_heavy_loads,
            key=f"scen_heavy_{selected_tpl}_{st.session_state['loads_editor_ver']}",
        )
    with sc_c2:
        scen_vfd_surge = st.number_input(
            "VFD / Soft-Starter Surge Cap (x)",
            min_value=1.1,
            max_value=2.5,
            value=1.5,
            step=0.1,
            key="scen_vfd_surge_cap",
        )
    with sc_c3:
        scen_include_ups = st.checkbox(
            "Include UPS (No PV)",
            value=True,
            key="scen_include_ups",
        )
    with sc_c4:
        scen_ups_hours = st.number_input(
            "UPS Outage (Hours)",
            min_value=1.0,
            max_value=48.0,
            value=6.0,
            step=1.0,
            disabled=not scen_include_ups,
            key="scen_ups_hours",
        )

    scenario_matrix_df, scenario_results, scenario_meta = build_scenario_comparison(
        loads_df=loads_clean,
        meters_df=meters_clean,
        heavy_load_names=selected_heavy_loads,
        vfd_surge_cap=scen_vfd_surge,
        include_ups_scenario=scen_include_ups,
        ups_outage_hours=scen_ups_hours,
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
    )

    sc_cols = st.columns(len(scenario_results))
    base_a = scenario_results[0]
    for col, res in zip(sc_cols, scenario_results):
        delta_inv = res["proposed_inv_kw"] - base_a["proposed_inv_kw"]
        inv_delta_txt = (
            "Baseline"
            if res["name"] == base_a["name"]
            else (f"{delta_inv:+g} kW vs. A" if abs(delta_inv) > 1e-6 else "Same Inv. as A")
        )
        col.metric(
            res["name"].split(":")[0] + " - " + ("UPS" if res["is_no_pv"] else f"{res['installed_pv_kwp']:.1f} kWp"),
            f"{res['proposed_inv_kw']:g} kW Inv / {res['req_batt_kwh']:.1f} kWh",
            inv_delta_txt,
        )

    st.dataframe(scenario_matrix_df, use_container_width=True, hide_index=True)

    if not selected_heavy_loads:
        st.info(
            "No heavy or optional loads are currently selected for comparison. "
            "Pick one or more appliances above (e.g., Chiller or Jet Pump) to compare Grid-Only vs. DOL vs. VFD impact."
        )
    else:
        notes_sc = []
        if scenario_meta["inv_saved_a_vs_b_kw"] > 0:
            notes_sc.append(
                f"Keeping {', '.join(selected_heavy_loads)} on Grid-Only (Scenario A) reduces inverter size by "
                f"**{scenario_meta['inv_saved_a_vs_b_kw']:g} kW** and battery capacity by "
                f"**{scenario_meta['batt_saved_a_vs_b_kwh']:.1f} kWh** compared to Full DOL (Scenario B)."
            )
        if scenario_meta["inv_saved_c_vs_b_kw"] > 0:
            notes_sc.append(
                f"Adding a VFD / Soft-Starter (Scenario C, Surge <= {scen_vfd_surge:g}x) cuts the Full-Load inverter "
                f"requirement by **{scenario_meta['inv_saved_c_vs_b_kw']:g} kW** compared to Direct-On-Line starting (Scenario B)."
            )
        if notes_sc:
            st.success(" ".join(notes_sc))

# -------------------- TAB 7: ON-DEMAND PROPOSAL (DOCX) --------------------
with tab_proposal:
    st.subheader("Technical Proposal Generator (DOCX)")
    st.caption("Leave Client/Title/Location empty or 'auto' to use standard Persian defaults in the Word document.")

    p_col1, p_col2 = st.columns(2)
    with p_col1:
        prop_client_name = st.text_input("Client Name", value="")
        prop_project_title = st.text_input("Project Title", value="")
        prop_location = st.text_input("Project Location", value="")
    with p_col2:
        prop_contact = st.text_input("Contact Person", value="")
        prop_number = st.text_input("Proposal Number", value="")
        prop_date = st.text_input("Proposal Date", value="1405/09/14")

    auto_excluded_raw = excluded_df["Appliance"].tolist() if not excluded_df.empty else []
    default_excluded_en = (
        "Central Chiller"
        if any(_is_excluded_chiller(n) for n in auto_excluded_raw)
        else ", ".join(str(x) for x in auto_excluded_raw)
    )

    o_col1, o_col2, o_col3, o_col4 = st.columns([1.5, 1.0, 1.0, 1.0])
    with o_col1:
        prop_excluded_fa = st.text_input("Excluded Loads", value=default_excluded_en)
    with o_col2:
        included_solar_cable_m = int(
            st.number_input("Included Solar Cable (m)", min_value=0, max_value=500, value=0 if is_no_pv else 50, step=10, disabled=is_no_pv)
        )
    with o_col3:
        gen_range_pct = st.number_input("Daily Gen Variance (+/- %)", min_value=0, max_value=25, value=6, step=1, disabled=is_no_pv)
    with o_col4:
        prepared_by = st.text_input("Prepared By", value="")

    include_appendix = st.checkbox("Include Engineering Appendix", value=False)
    daily_gen_min = 0.0 if is_no_pv else max(0.0, round(pv_daily_gen_kwh * (1.0 - gen_range_pct / 100.0)))
    daily_gen_max = 0.0 if is_no_pv else max(daily_gen_min, round(pv_daily_gen_kwh * (1.0 + gen_range_pct / 100.0)))

    prop_fp = _fingerprint({
        "client": prop_client_name,
        "title": prop_project_title,
        "loc": prop_location,
        "contact": prop_contact,
        "num": prop_number,
        "date": prop_date,
        "prep": prepared_by,
        "mode": system_mode,
        "panels": installed_panels,
        "pw": panel_watt,
        "inv": proposed_inv_kw,
        "ac3p": ac_is_3p,
        "batt": round(req_batt_kwh, 3),
        "bv": batt_voltage,
        "gmin": daily_gen_min,
        "gmax": daily_gen_max,
        "cable": included_solar_cable_m,
        "excl": prop_excluded_fa,
        "appx": include_appendix,
        "meters": meters_clean.to_dict("records"),
    })

    if st.button("Generate / Refresh Technical Proposal (.docx)", type="primary", use_container_width=True):
        st.session_state["docx_bytes"] = build_persian_proposal_docx(
            proposal_title="",
            proposal_subtitle_en=FIXED_PROPOSAL_SUBTITLE_EN,
            client_name=prop_client_name,
            project_title=prop_project_title,
            project_location=prop_location,
            contact_person=prop_contact,
            proposal_number=prop_number,
            proposal_date=prop_date,
            provider_company="",
            provider_brand="",
            provider_website=FIXED_PROVIDER_WEBSITE,
            provider_email=FIXED_PROVIDER_EMAIL,
            provider_phone=FIXED_PROVIDER_PHONE,
            prepared_by=prepared_by,
            system_mode=system_mode,
            installed_panels=installed_panels,
            panel_watt=panel_watt,
            installed_pv_kwp=installed_pv_kwp,
            proposed_inv_kw=proposed_inv_kw,
            ac_is_3p=ac_is_3p,
            installed_kwh=req_batt_kwh,
            daily_gen_min_kwh=daily_gen_min,
            daily_gen_max_kwh=daily_gen_max,
            included_solar_cable_m=included_solar_cable_m,
            excluded_loads_fa=prop_excluded_fa,
            meters_df=meters_clean,
            font_name=FIXED_FONT_NAME,
            include_appendix=include_appendix,
            mppt_df=mppt_df,
            meter_summary_df=summary_df,
            cable_df=cable_df,
            prot_df=prot_df,
            batt_voltage=batt_voltage,
            batt_ah=req_batt_ah,
        )
        st.session_state["docx_fp"] = prop_fp

    if "docx_bytes" in st.session_state:
        if st.session_state.get("docx_fp") != prop_fp:
            st.info("Inputs changed since last generation. Click 'Generate / Refresh Technical Proposal' to update the file.")
        st.download_button(
            label="Download Technical Proposal (.docx)",
            data=st.session_state["docx_bytes"],
            file_name="Technical_Solar_Proposal_RAIMAX.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

# -------------------- TAB 8: AUDIT TRAIL & ON-DEMAND EXCEL --------------------
with tab_report:
    st.subheader("Engineering Audit Trail: Assumptions, Formulas & Step-by-Step Sizing")
    st.caption(
        "Complete breakdown of site assumptions, Usage Window split, formulas, "
        "and governing sizing criteria exported directly to the Excel report."
    )

    denom_batt = dod * batt_eff * inv_eff

    audit_rows = [
        {
            "Section": "1. Site & General Assumptions",
            "Parameter": "Building Profile & Architecture",
            "Formula / Basis": "Template & Mode Selection",
            "Value": f"{tpl_labels.get(selected_tpl, selected_tpl)} | {system_mode}",
            "Unit / Note": f"PSH = {psh:.2f} | Diversity = {diversity:.2f} | PF = {pf:.2f} | Margin = x{safety_margin:.2f}",
        },
        {
            "Section": "2. Time-of-Day Energy Balance",
            "Parameter": "Daytime (PV) vs. Evening (18-24) vs. After-Midnight (00-06)",
            "Formula / Basis": "Per-load Usage Window + Backup Max Hours + Cloud Buffer",
            "Value": f"{design_daily_kwh:.2f} kWh/day total",
            "Unit / Note": (
                f"Day={energy_split['total_day_kwh']:.2f} | Evening(18-24)={energy_split['backed_evening_kwh']:.2f} | "
                f"LateNight(00-06)={energy_split['backed_late_night_kwh']:.2f} | CloudBuf=+{energy_split['cloud_buffer_kwh']:.2f} kWh"
            ),
        },
        {
            "Section": "3. PV Array & Recharge Balance",
            "Parameter": "Performance Ratio, Installed PV & Recharge Surplus",
            "Formula / Basis": (
                "No PV (UPS / Grid Charged)"
                if is_no_pv
                else f"PR = {pr:.4f} | PV Gen ({pv_daily_gen_kwh:.1f}) vs Day+Recharge ({pv_day_plus_recharge_kwh:.1f} kWh/d)"
            ),
            "Value": "None (UPS Mode)" if is_no_pv else f"{installed_pv_kwp:.2f} kWp ({installed_panels} panels)",
            "Unit / Note": (
                "Expandable to solar PV in future"
                if is_no_pv
                else f"Req: {pv_kwp:.2f} kWp | Roof: {req_roof_m2:.1f} m2 | Balance: {pv_balance_delta_kwh:+.1f} kWh/d"
            ),
        },
        {
            "Section": "4. Inverter Sizing",
            "Parameter": "Proposed Commercial Inverter (Strict Round-Up)",
            "Formula / Basis": (
                f"Cont={req_inv_cont_kva:.2f} | FullPeak={req_inv_full_peak_kva:.2f} | "
                f"SysSurge={req_inv_sys_surge_kva:.2f} | MotorSurge={req_inv_motor_surge_kva:.2f} | "
                f"3PUnbal/Surge={max_req_meter_inv_kva:.2f} | PV_DCAC={req_inv_pv_kva:.2f} kVA"
            ),
            "Value": f"{proposed_inv_kw:g} kW",
            "Unit / Note": f"Min Calc: {rec_inv_kva:.2f} kVA | Governing: {inv_sizing_driver}",
        },
        {
            "Section": "5. Battery Sizing",
            "Parameter": "Total Battery Capacity (kWh & Ah)",
            "Formula / Basis": (
                "On-Grid (No Battery)"
                if is_no_batt
                else (
                    f"E={batt_kwh_energy:.2f} kWh (eta_rt={denom_batt*100:.1f}%) | "
                    f"C-Rate({max_c_rate:g}C)={batt_kwh_power:.2f} kWh | "
                    f"InvRatio={batt_kwh_inv_ratio:.2f} kWh"
                )
            ),
            "Value": "None" if is_no_batt else f"{req_batt_kwh:.2f} kWh ({req_batt_ah:.0f} Ah @ {batt_voltage:g}V)",
            "Unit / Note": (
                "No battery required"
                if is_no_batt
                else f"Method: {batt_sizing_mode} | Governing: {batt_sizing_driver} | Usable AC: {usable_batt_kwh:.2f} kWh"
            ),
        },
        {
            "Section": "6. Scenario Comparison",
            "Parameter": "Optimized (A) vs. Full DOL (B) vs. Full VFD (C)",
            "Formula / Basis": (
                "Heavy Loads Toggled: "
                + (", ".join(scenario_meta["heavy_loads"]) if scenario_meta["heavy_loads"] else "None")
                + f" | VFD Cap={scen_vfd_surge:g}x"
            ),
            "Value": scenario_meta["summary_line"],
            "Unit / Note": (
                f"Grid-Only Saves: {scenario_meta['inv_saved_a_vs_b_kw']:g} kW Inv / {scenario_meta['batt_saved_a_vs_b_kwh']:.1f} kWh Batt | "
                f"VFD Saves vs. DOL: {scenario_meta['inv_saved_c_vs_b_kw']:g} kW Inv"
            ),
        },
    ]

    summary_metrics_df = pd.DataFrame(audit_rows)
    st.dataframe(summary_metrics_df, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("Scenario Comparison Report")
    st.caption("Included as a dedicated 'Scenario Comparison' worksheet in the exported Excel audit report.")
    st.dataframe(scenario_matrix_df, use_container_width=True, hide_index=True)

    excel_fp = _fingerprint({
        "summary": audit_rows,
        "scenarios": scenario_matrix_df.to_dict("records"),
        "loads": loads_clean.to_dict("records"),
        "meters": meters_clean.to_dict("records"),
    })

    if st.button("Generate / Refresh Engineering Audit Report (.xlsx)", type="primary", use_container_width=True):
        st.session_state["excel_bytes"] = build_excel_report(
            summary_metrics_df=summary_metrics_df,
            loads_df=loads_clean,
            mppt_df=mppt_df,
            meter_summary_df=summary_df,
            phase_df=phase_df,
            cable_df=cable_df,
            prot_df=prot_df,
            scenario_df=scenario_matrix_df,
        )
        st.session_state["excel_fp"] = excel_fp

    if "excel_bytes" in st.session_state:
        if st.session_state.get("excel_fp") != excel_fp:
            st.info("Inputs changed since last export. Click 'Generate / Refresh Engineering Audit Report' to update the file.")
        st.download_button(
            label="Download Full Engineering Audit Report (.xlsx)",
            data=st.session_state["excel_bytes"],
            file_name="solar_engineering_audit_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
