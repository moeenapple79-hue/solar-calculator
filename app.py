import math
from pathlib import Path
import pandas as pd
import streamlit as st

from engine import (
    balance_loads,
    build_excel_report,
    calc_cables_and_protection,
    calc_string_voltage_bounds,
    evaluate_mppt_table,
    get_default_meters_for_template,
    load_catalog_data,
    pick_standard_inverter_kw,
    suggest_stringing,
)
from proposal_docx import build_persian_proposal_docx

st.set_page_config(page_title="Solar PV, Battery & Proposal Generator", layout="wide")

DEFAULT_TEMPLATE_KEY = "standard_house"
FIXED_FONT_NAME = "Tahoma"
FIXED_PROPOSAL_TITLE = "Technical Proposal"
FIXED_PROPOSAL_SUBTITLE_EN = "TECHNICAL PROPOSAL"
FIXED_PROVIDER_COMPANY = "Payesh Energy Mabna Co."
FIXED_PROVIDER_BRAND = "Energy Storage Brand: RAIMAX"
FIXED_PROVIDER_WEBSITE = "www.payesh.energy"
FIXED_PROVIDER_EMAIL = "info@payesh.energy"
FIXED_PROVIDER_PHONE = "+98 21 91 07 0148"

INV_RATIO_PROFILES = {
    "Emergency (1.0x Inverter)": 1.0,
    "Standard / Cautious (1.5x Inverter)": 1.5,
    "Heavy User (2.0x Inverter)": 2.0,
    "Energy & C-Rate Only (No Inv. Lock)": 0.0,
}


def _is_excluded_chiller(name: str) -> bool:
    s = str(name).lower()
    return "chiller" in s


def _prepare_loads_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if out.empty:
        return pd.DataFrame(columns=[
            "Select", "Appliance", "Category", "Load Phase", "Qty",
            "Power (W)", "Hours/Day", "Backup Max Hours", "Surge",
            "Critical", "Pin Meter", "Pin Phase"
        ])
    if "Critical" not in out.columns:
        out["Critical"] = out.apply(
            lambda r: False if _is_excluded_chiller(r.get("Appliance", "")) else True,
            axis=1,
        )
    else:
        out["Critical"] = out["Critical"].fillna(False).astype(bool)

    if "Backup Max Hours" not in out.columns:
        out["Backup Max Hours"] = 0.0
    out["Backup Max Hours"] = out["Backup Max Hours"].fillna(0.0).astype(float)

    if "Pin Meter" not in out.columns:
        out["Pin Meter"] = "Auto"
    if "Pin Phase" not in out.columns:
        out["Pin Phase"] = "Auto"
    return out


def _meters_for_template(tpl_key: str) -> pd.DataFrame:
    if tpl_key == "standard_house":
        return pd.DataFrame([
            {"Meter": "Meter 1 (Main)", "Phase": "1P", "Amps": 32, "ATS": True},
        ])
    if tpl_key == "villa":
        return pd.DataFrame([
            {"Meter": "Meter 1", "Phase": "3P", "Amps": 40, "ATS": True},
            {"Meter": "Meter 2", "Phase": "1P", "Amps": 25, "ATS": True},
            {"Meter": "Meter 3", "Phase": "1P", "Amps": 25, "ATS": False},
        ])
    fallback_df = get_default_meters_for_template(tpl_key)
    return fallback_df.copy() if fallback_df is not None and not fallback_df.empty else pd.DataFrame([
        {"Meter": "Meter 1", "Phase": "1P", "Amps": 32, "ATS": True},
    ])


CATALOG_PATH = Path(__file__).parent / "data" / "catalog.json"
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

if "loads_df" not in st.session_state:
    if initial_tpl_apps:
        st.session_state["loads_df"] = _prepare_loads_df(pd.DataFrame(initial_tpl_apps))
    else:
        st.session_state["loads_df"] = default_appliances_df.copy()

if "meters_df" not in st.session_state:
    st.session_state["meters_df"] = _meters_for_template(initial_tpl_key)

if "loads_editor_ver" not in st.session_state:
    st.session_state["loads_editor_ver"] = 0
if "meters_editor_ver" not in st.session_state:
    st.session_state["meters_editor_ver"] = 0


def _on_template_change():
    tpl_key = st.session_state.get("selected_tpl_key", initial_tpl_key)
    tpl_apps = building_templates.get(tpl_key, {}).get("appliances", [])
    if tpl_apps:
        st.session_state["loads_df"] = _prepare_loads_df(pd.DataFrame(tpl_apps))
    elif not default_appliances_df.empty:
        st.session_state["loads_df"] = default_appliances_df.copy()
    st.session_state["meters_df"] = _meters_for_template(tpl_key)
    st.session_state["loads_editor_ver"] += 1
    st.session_state["meters_editor_ver"] += 1


st.title("Solar PV, Inverter, Battery & Proposal Generator")

# Fixed engineering & site constants
night_load_share_pct = 45.0
grid_assist_kw = 3.0
grid_assist_hours = 2.0
check_all_active_peak = True
cell_temp_rise = 28.0
mount_type = "Flat Roof (Tilted Rows)"
area_factor = 1.85
avail_roof_m2 = 0.0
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
autonomy_days = storage_hours / 24.0
dod = 0.85
batt_eff = 0.95
batt_voltage = 51.2
pack_kwh = 5.12
max_c_rate = 0.5
per_module_discharge_kw = pack_kwh * max_c_rate
batt_len_m = 3.0
inv_ratio_profile = "Standard / Cautious (1.5x Inverter)"
inv_ratio_mult = 1.5

with st.sidebar:
    with st.expander("1. System & Battery", expanded=True):
        system_mode = st.selectbox(
            "System Architecture",
            ["Hybrid (Backup Critical Loads)", "Off-Grid (All Loads)", "On-Grid (No Battery)"],
        )

        if system_mode != "On-Grid (No Battery)":
            storage_hours = st.number_input(
                "Night / Outage Backup Duration (Hours)",
                min_value=1.0,
                max_value=72.0,
                value=12.0,
                step=1.0,
                key="storage_hours_input",
                help="Duration without solar generation or grid power where battery supplies critical loads.",
            )
            autonomy_days = storage_hours / 24.0

            inv_ratio_profile = st.selectbox(
                "Battery-to-Inverter Sizing Rule",
                list(INV_RATIO_PROFILES.keys()),
                index=1,
                help="Minimum battery capacity ratio relative to inverter rating (1.0x emergency, 1.5x standard/cautious, 2.0x heavy user).",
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
            pack_kwh = st.number_input(
                "Standard Battery Module (kWh)",
                min_value=1.0,
                value=float(b_pre.get("module_kwh", 5.12)),
                step=0.5,
                key=f"batt_kwh_{batt_preset_name}",
            )
            max_c_rate = float(b_pre.get("max_c_rate", 0.5))
            if "max_discharge_kw" in b_pre and float(b_pre["max_discharge_kw"]) > 0:
                per_module_discharge_kw = float(b_pre["max_discharge_kw"])
            else:
                per_module_discharge_kw = pack_kwh * max_c_rate

            batt_len_m = st.number_input("Battery Cable Length — One-Way (m)", min_value=0.5, value=3.0, step=0.5)

    with st.expander("2. PV Panel, Site Temp & Roof", expanded=False):
        panel_preset_name = st.selectbox("PV Panel Preset", list(panel_map.keys()), index=0)
        p_pre = panel_map[panel_preset_name]

        panel_watt = st.number_input(
            "Panel Power (Wp)",
            min_value=100.0,
            value=float(p_pre.get("watt", 580.0)),
            step=10.0,
            key=f"p_watt_{panel_preset_name}",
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
        )
        panel_width_m = st.number_input(
            "Panel Width (m)",
            min_value=0.5,
            value=float(p_pre.get("width_m", 1.134)),
            step=0.01,
            format="%.3f",
            key=f"p_wid_{panel_preset_name}",
        )

        t_amb_min = st.number_input("Min Ambient Temp (°C)", min_value=-40.0, max_value=25.0, value=-5.0, step=1.0)
        t_amb_max = st.number_input("Max Ambient Temp (°C)", min_value=15.0, max_value=60.0, value=45.0, step=1.0)

    with st.expander("3. Inverter & MPPT Limits", expanded=False):
        inv_preset_name = st.selectbox("Inverter Preset", list(inv_map.keys()), index=0)
        i_pre = inv_map[inv_preset_name]

        max_phase_share_pct = float(i_pre.get("phase_share_pct", 50.0))
        selected_3p_inv_kw = st.number_input(
            "Fixed 3P Inverter Rating (kW, 0 = Auto)",
            min_value=0.0,
            value=float(i_pre.get("rated_kw", 0.0)),
            step=1.0,
            key=f"inv_kw_{inv_preset_name}",
        )
        inv_vdc_max = float(i_pre.get("vdc_max", 1000.0))
        mppt_vmin = float(i_pre.get("mppt_vmin", 200.0))
        mppt_vmax = float(i_pre.get("mppt_vmax", 850.0))
        num_mppts = int(i_pre.get("num_mppts", 2))
        max_str_per_mppt = int(i_pre.get("max_str_per_mppt", 2))
        mppt_imp_max = float(i_pre.get("imp_max", 26.0))
        mppt_isc_max = float(i_pre.get("isc_max", 34.0))

    with st.expander("4. Cabling & Key Factors", expanded=False):
        dc_len_m = st.number_input("DC String Length — One-Way (m)", min_value=1.0, value=20.0, step=1.0)
        ac_len_m = st.number_input("AC Output Length — One-Way (m)", min_value=1.0, value=15.0, step=1.0)
        psh = st.number_input("Peak Sun Hours (PSH)", min_value=2.0, max_value=8.0, value=5.0, step=0.1)
        diversity = st.number_input("Diversity Factor", min_value=0.30, max_value=1.00, value=0.75, step=0.05)
        pf = st.number_input("Power Factor (cos phi)", min_value=0.75, max_value=1.00, value=0.90, step=0.01)
        inv_eff = st.number_input("Inverter Efficiency", min_value=0.80, max_value=0.99, value=0.94, step=0.01)
        safety_margin = st.number_input("Design Safety Margin", min_value=1.00, max_value=1.50, value=1.15, step=0.05)

kpi_container = st.container()

tab_loads, tab_pv, tab_batt, tab_phase, tab_bos, tab_proposal, tab_report = st.tabs([
    "1. Loads & Meters",
    "2. PV, MPPT & Roof",
    "3. Battery & Day/Night",
    "4. Meters & 3-Phase",
    "5. Cables & Protection",
    "6. Proposal (DOCX)",
    "7. Technical Reports",
])

with tab_loads:
    selected_tpl = st.selectbox(
        "Building Type",
        options=tpl_keys,
        key="selected_tpl_key",
        format_func=lambda k: tpl_labels.get(k, k),
        on_change=_on_template_change,
    )
    st.caption("Backup Max Hours: 0 = uses Night/Outage Backup Duration; set a number (e.g. 4h) to cap that load's backup runtime.")

    col_loads, col_meters = st.columns([1.9, 1.0])

    with col_meters:
        st.subheader("Meters & ATS Setup")
        edited_meters = st.data_editor(
            st.session_state["meters_df"],
            key=f"meters_editor_{st.session_state['meters_editor_ver']}",
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Phase": st.column_config.SelectboxColumn("Phase", options=["1P", "3P"]),
                "Amps": st.column_config.NumberColumn("Amps", min_value=10, step=5),
                "ATS": st.column_config.CheckboxColumn("ATS"),
            },
        )

    meters_clean = edited_meters.dropna(subset=["Meter"]).copy()
    meters_clean["Phase"] = meters_clean["Phase"].fillna("1P").astype(str)
    meters_clean["Amps"] = meters_clean["Amps"].fillna(25).astype(float)
    meters_clean["ATS"] = meters_clean["ATS"].fillna(False).astype(bool)

    meter_choices = ["Auto"] + meters_clean["Meter"].tolist()
    phase_choices = ["Auto", "R", "S", "T", "L"]

    with col_loads:
        st.subheader("Appliances & Pin/Lock Loads")

        with st.expander("Quick Add Load", expanded=False):
            with st.form("quick_add_load_form", clear_on_submit=True):
                q1, q2, q3, q4 = st.columns([2.0, 1.0, 1.0, 1.0])
                new_app_name = q1.text_input("Appliance", placeholder="e.g. AC Unit or Water Pump")
                new_app_cat = q2.selectbox("Category", ["Building", "Rooms", "Outdoor", "Pool", "Parking", "HVAC", "Other"])
                new_app_phase = q3.selectbox("Phase", ["1P", "3P"])
                new_app_qty = q4.number_input("Qty", min_value=1, value=1, step=1)

                q5, q6, q7, q8 = st.columns([1.0, 1.0, 1.0, 1.0])
                new_app_w = q5.number_input("Power (W)", min_value=0.0, value=1000.0, step=50.0)
                new_app_hrs = q6.number_input("Hours/Day", min_value=0.0, max_value=24.0, value=4.0, step=0.5)
                new_app_surge = q7.number_input("Surge", min_value=1.0, max_value=6.0, value=1.0, step=0.5)
                new_app_crit = q8.checkbox("Critical (ATS)", value=True)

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
                        "Backup Max Hours": 0.0,
                        "Surge": float(new_app_surge),
                        "Critical": bool(new_app_crit),
                        "Pin Meter": "Auto",
                        "Pin Phase": "Auto",
                    }
                    base_df = st.session_state["loads_df"].copy()
                    st.session_state["loads_df"] = pd.concat([base_df, pd.DataFrame([new_row])], ignore_index=True)
                    st.session_state["loads_editor_ver"] += 1
                    st.rerun()

        edited_loads = st.data_editor(
            st.session_state["loads_df"],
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
                "Backup Max Hours": st.column_config.NumberColumn("Backup Max Hours (0=Auto)", min_value=0.0, max_value=72.0, step=0.5),
                "Surge": st.column_config.NumberColumn("Surge", min_value=1.0, max_value=6.0, step=0.5),
                "Critical": st.column_config.CheckboxColumn("Critical (ATS)"),
                "Pin Meter": st.column_config.SelectboxColumn("Pin Meter", options=meter_choices),
                "Pin Phase": st.column_config.SelectboxColumn("Pin Phase", options=phase_choices),
            },
        )
        st.session_state["loads_df"] = edited_loads.copy()

loads_clean = edited_loads.dropna(subset=["Appliance"]).copy()
loads_clean["Select"] = loads_clean["Select"].fillna(False).astype(bool)
loads_clean["Load Phase"] = loads_clean["Load Phase"].fillna("1P").astype(str)
loads_clean["Qty"] = loads_clean["Qty"].fillna(1).astype(float)
loads_clean["Power (W)"] = loads_clean["Power (W)"].fillna(0).astype(float)
loads_clean["Hours/Day"] = loads_clean["Hours/Day"].fillna(0).astype(float)

if "Backup Max Hours" not in loads_clean.columns:
    loads_clean["Backup Max Hours"] = 0.0
loads_clean["Backup Max Hours"] = loads_clean["Backup Max Hours"].fillna(0.0).astype(float)

loads_clean["Surge"] = loads_clean["Surge"].fillna(1.0).astype(float)
loads_clean["Critical"] = loads_clean["Critical"].fillna(False).astype(bool)

if "Pin Meter" not in loads_clean.columns:
    loads_clean["Pin Meter"] = "Auto"
if "Pin Phase" not in loads_clean.columns:
    loads_clean["Pin Phase"] = "Auto"
loads_clean["Pin Meter"] = loads_clean["Pin Meter"].fillna("Auto").astype(str)
loads_clean["Pin Phase"] = loads_clean["Pin Phase"].fillna("Auto").astype(str)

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
pv_kwp = (design_daily_kwh / (psh * pr)) * safety_margin if (psh * pr) > 0 else 0.0
req_panels = math.ceil((pv_kwp * 1000.0) / panel_watt) if (pv_kwp > 0 and panel_watt > 0) else 0

off_grid_mode = system_mode == "Off-Grid (All Loads)"
phase_share_ratio = max_phase_share_pct / 100.0

summary_df, phase_df, unassigned, max_req_3p_inv_kw = balance_loads(
    loads_clean,
    meters_clean,
    diversity,
    pf,
    phase_share_ratio,
    selected_3p_inv_kw,
    safety_margin,
    off_grid_mode,
)

inv_surge_factor = 2.0

motor_loads_df = active[active["Surge"] > 1.5].copy() if not active.empty else pd.DataFrame()
max_motor_surge_kw = (
    (motor_loads_df["Qty"] * motor_loads_df["Power (W)"] * motor_loads_df["Surge"]).max() / 1000.0
    if not motor_loads_df.empty
    else 0.0
)
min_inv_kw_from_motor_surge = (
    (max_motor_surge_kw / inv_surge_factor) * safety_margin
    if max_motor_surge_kw > 0
    else 0.0
)

base_inv_kva = max(
    effective_kw / pf if pf > 0 else effective_kw,
    peak_surge_kw / inv_surge_factor,
    min_inv_kw_from_motor_surge / pf if pf > 0 else min_inv_kw_from_motor_surge,
) * safety_margin

rec_inv_kva = max(base_inv_kva, max_req_3p_inv_kw / pf if pf > 0 else max_req_3p_inv_kw)
ref_inv_kw = selected_3p_inv_kw if selected_3p_inv_kw > 0 else (rec_inv_kva * pf)
proposed_inv_kw = selected_3p_inv_kw if selected_3p_inv_kw > 0 else pick_standard_inverter_kw(ref_inv_kw)

if selected_3p_inv_kw > 0:
    inv_sizing_driver = f"Fixed User/Preset Rating ({selected_3p_inv_kw:g} kW)"
elif (max_req_3p_inv_kw / pf if pf > 0 else max_req_3p_inv_kw) >= base_inv_kva and max_req_3p_inv_kw > 0:
    inv_sizing_driver = "3-Phase Load Imbalance Limit"
elif min_inv_kw_from_motor_surge > 0 and (min_inv_kw_from_motor_surge / pf) >= ((peak_surge_kw / inv_surge_factor) * safety_margin):
    inv_sizing_driver = f"Heavy Motor Starting Surge ({max_motor_surge_kw:.1f} kW peak)"
elif (peak_surge_kw / inv_surge_factor) > (effective_kw / pf if pf > 0 else effective_kw):
    inv_sizing_driver = "System Surge Peak (2x Overload)"
else:
    inv_sizing_driver = "Diversified Continuous Peak"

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

mppt_df = pd.DataFrame()
with tab_pv:
    st.subheader("PV Array & Inverter Overview")
    if max_motor_surge_kw > 0:
        inv_peak_surge_cap_kw = proposed_inv_kw * inv_surge_factor
        st.caption(
            f"Governing Inverter Criterion: **{inv_sizing_driver}** | "
            f"Max Motor Surge Peak: **{max_motor_surge_kw:.1f} kW** vs. Inverter Surge Cap (~{inv_peak_surge_cap_kw:.1f} kW)"
        )
        if max_motor_surge_kw > inv_peak_surge_cap_kw:
            st.warning(
                f"Heavy motor starting peak ({max_motor_surge_kw:.1f} kW) exceeds {inv_surge_factor:g}x surge capability "
                f"of a {proposed_inv_kw:g} kW inverter ({inv_peak_surge_cap_kw:.1f} kW): consider a larger inverter or soft-starter/VFD."
            )
    m1, m2, m3, m4, m5 = st.columns(5)
    m1.metric("Daily Energy (Design)", f"{design_daily_kwh:.1f} kWh")
    m2.metric("Performance Ratio (PR)", f"{pr * 100:.1f}%")
    m3.metric("Required PV Array", f"{pv_kwp:.2f} kWp")
    m4.metric("Diversified Peak Load", f"{effective_kw:.2f} kW", f"Surge: {peak_surge_kw:.2f} kW")
    m5.metric("Proposed Commercial Inv.", f"{proposed_inv_kw:g} kW", f"Min calc: {rec_inv_kva:.2f} kVA")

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
            total_strings, panels_per_string, int(num_mppts), int(max_str_per_mppt),
            panel_watt, panel_imp, panel_isc, v_bounds, inv_vdc_max,
            mppt_vmin, mppt_vmax, mppt_imp_max, mppt_isc_max,
        )
        for err in mppt_criticals:
            st.error(err)
        for warn in mppt_warnings:
            st.warning(warn)
        st.dataframe(mppt_df, use_container_width=True, hide_index=True)

backup_peak_kw = 0.0
backup_required_kwh_raw = 0.0
num_packs = 0
installed_kwh = 0.0
req_batt_kwh = 0.0
usable_batt_kwh = 0.0
total_batt_discharge_kw = 0.0
batt_kwh_energy = 0.0
batt_kwh_power = 0.0
batt_kwh_inv_ratio = 0.0
batt_sizing_driver = "N/A"
pv_daily_gen_kwh = installed_pv_kwp * psh * pr

with tab_batt:
    st.subheader("Battery Bank Sizing (Night/Outage Critical Loads, C-Rate & Inverter Ratio)")
    if system_mode == "On-Grid (No Battery)":
        st.info("On-Grid mode selected: no battery bank is required.")
    else:
        b_items = active[active["Critical"]].copy() if "Critical" in active.columns else active.copy()

        if b_items.empty:
            st.warning("No active load has 'Critical' checked for battery backup.")
        else:
            backup_peak_kw = ((b_items["Qty"] * b_items["Power (W)"]).sum() / 1000.0) * diversity
            for _, row in b_items.iterrows():
                daily_h = float(row["Hours/Day"])
                cap_h = float(row["Backup Max Hours"])
                effective_h = cap_h if cap_h > 0 else min(daily_h, storage_hours)
                backup_required_kwh_raw += (float(row["Qty"]) * float(row["Power (W)"]) * effective_h) / 1000.0

        denom = dod * batt_eff * inv_eff
        batt_kwh_energy = backup_required_kwh_raw / denom if denom > 0 else 0.0

        req_dc_discharge_kw = max(backup_peak_kw / inv_eff, proposed_inv_kw) if inv_eff > 0 else proposed_inv_kw
        if per_module_discharge_kw > 0:
            min_modules_for_power = math.ceil(req_dc_discharge_kw / per_module_discharge_kw)
            batt_kwh_power = min_modules_for_power * pack_kwh
        else:
            batt_kwh_power = 0.0

        batt_kwh_inv_ratio = (proposed_inv_kw * inv_ratio_mult) if (proposed_inv_kw > 0 and inv_ratio_mult > 0) else 0.0

        req_batt_kwh = max(batt_kwh_energy, batt_kwh_power, batt_kwh_inv_ratio)

        if req_batt_kwh <= 0:
            batt_sizing_driver = "None"
        elif math.isclose(req_batt_kwh, batt_kwh_inv_ratio, rel_tol=1e-6) and batt_kwh_inv_ratio > 0:
            batt_sizing_driver = f"Inverter Ratio ({inv_ratio_profile})"
        elif math.isclose(req_batt_kwh, batt_kwh_power, rel_tol=1e-6) and batt_kwh_power > 0:
            batt_sizing_driver = f"Discharge Power / C-Rate ({per_module_discharge_kw:.1f} kW/mod)"
        else:
            batt_sizing_driver = "Night/Outage Energy Autonomy"

        req_batt_ah = (req_batt_kwh * 1000.0) / batt_voltage if batt_voltage > 0 else 0.0
        num_packs = math.ceil(req_batt_kwh / pack_kwh) if (req_batt_kwh > 0 and pack_kwh > 0) else 0
        installed_kwh = num_packs * pack_kwh
        usable_batt_kwh = installed_kwh * dod * batt_eff * inv_eff
        total_batt_discharge_kw = num_packs * per_module_discharge_kw
        non_critical_or_day_kwh = max(0.0, design_daily_kwh - backup_required_kwh_raw)

        b1, b2, b3, b4, b5 = st.columns(5)
        b1.metric(
            "Critical Night/Outage Energy",
            f"{backup_required_kwh_raw:.1f} kWh",
            f"Day/Non-Crit by PV: {non_critical_or_day_kwh:.1f} kWh",
        )
        b2.metric("Required Battery (Gross)", f"{req_batt_kwh:.2f} kWh", f"Rule: {batt_sizing_driver}")
        b3.metric(f"Capacity @ {batt_voltage:g}V", f"{req_batt_ah:.0f} Ah")
        b4.metric(f"Modules ({pack_kwh:g} kWh)", f"{num_packs} pcs")
        b5.metric(
            "Max Bank Discharge",
            f"{total_batt_discharge_kw:.1f} kW",
            f"Usable AC: {usable_batt_kwh:.2f} kWh",
        )
        st.caption(
            f"Sizing Breakdown -> Energy: **{batt_kwh_energy:.2f} kWh** | "
            f"Discharge/C-Rate: **{batt_kwh_power:.2f} kWh** | "
            f"Inverter Ratio ({inv_ratio_mult:g}x of {proposed_inv_kw:g} kW): **{batt_kwh_inv_ratio:.2f} kWh** | "
            f"Raw Required: **{req_batt_kwh:.2f} kWh**"
        )

        if total_batt_discharge_kw < proposed_inv_kw and num_packs > 0:
            st.warning(
                f"Battery bank max discharge ({total_batt_discharge_kw:.1f} kW across {num_packs} modules @ {per_module_discharge_kw:.1f} kW/mod) "
                f"is below inverter rating ({proposed_inv_kw:g} kW): BMS may trip if inverter runs near full load on battery."
            )

with tab_phase:
    st.subheader("Optimized Meter & 3-Phase Allocation")
    if unassigned:
        st.error("Unassigned / Pin conflict loads: " + " | ".join(unassigned))
    st.dataframe(summary_df, use_container_width=True, hide_index=True)
    st.dataframe(phase_df, use_container_width=True, hide_index=True)

if ac_phase_override == "3P (400V)":
    ac_is_3p = True
elif ac_phase_override == "1P (230V)":
    ac_is_3p = False
else:
    ats_3p = not meters_clean[(meters_clean["Phase"] == "3P") & (meters_clean["ATS"])].empty
    any_3p = not meters_clean[meters_clean["Phase"] == "3P"].empty
    ac_is_3p = ats_3p if system_mode == "Hybrid (Backup Critical Loads)" else any_3p

cable_df, prot_df, bos_notes = calc_cables_and_protection(
    installed_panels, total_strings, panels_per_string, int(num_mppts),
    panel_imp, panel_isc, v_bounds, dc_len_m, dc_max_vd_pct,
    system_mode, backup_peak_kw, inv_eff, batt_voltage, batt_len_m, batt_max_vd_pct,
    proposed_inv_kw, ac_is_3p, pf, phase_share_ratio, ac_len_m, ac_max_vd_pct, ac_conductor, has_lps,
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
    k1.metric("Daily Energy", f"{design_daily_kwh:.1f} kWh/d", f"PV Gen: {pv_daily_gen_kwh:.0f} kWh/d")
    k2.metric("Installed PV", f"{installed_pv_kwp:.2f} kWp", f"{installed_panels} x {panel_watt:g}W")
    k3.metric("Proposed Inverter", f"{proposed_inv_kw:g} kW", f"Min: {rec_inv_kva:.1f} kVA")
    k4.metric("Battery Bank", f"{installed_kwh:.1f} kWh" if system_mode != "On-Grid (No Battery)" else "None", f"{num_packs} modules ({total_batt_discharge_kw:.1f} kW)" if system_mode != "On-Grid (No Battery)" else "On-Grid")
    k5.metric("Required Roof", f"{req_roof_m2:.1f} m2", f"Net: {net_area_m2:.1f} m2")

with tab_proposal:
    st.subheader("Technical Proposal Generator (DOCX)")
    p_col1, p_col2 = st.columns(2)
    with p_col1:
        prop_client_name = st.text_input("Client Name", value="Client")
        prop_project_title = st.text_input("Project Title", value="Residential Solar PV System")
        prop_location = st.text_input("Project Location", value="Tehran")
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
            st.number_input("Included Solar Cable (m)", min_value=0, max_value=500, value=50, step=10)
        )
    with o_col3:
        gen_range_pct = st.number_input("Daily Gen Variance (+/- %)", min_value=0, max_value=25, value=6, step=1)
    with o_col4:
        prepared_by = st.text_input("Prepared By", value="")

    include_appendix = st.checkbox("Include Engineering Appendix", value=False)
    daily_gen_min = max(0.0, round(pv_daily_gen_kwh * (1.0 - gen_range_pct / 100.0)))
    daily_gen_max = max(daily_gen_min, round(pv_daily_gen_kwh * (1.0 + gen_range_pct / 100.0)))

    proposal_bytes = build_persian_proposal_docx(
        proposal_title=FIXED_PROPOSAL_TITLE,
        proposal_subtitle_en=FIXED_PROPOSAL_SUBTITLE_EN,
        client_name=prop_client_name,
        project_title=prop_project_title,
        project_location=prop_location,
        contact_person=prop_contact,
        proposal_number=prop_number,
        proposal_date=prop_date,
        provider_company=FIXED_PROVIDER_COMPANY,
        provider_brand=FIXED_PROVIDER_BRAND,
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
        installed_kwh=installed_kwh,
        num_packs=num_packs,
        pack_kwh=pack_kwh,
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
    )

    st.download_button(
        label="Download Technical Proposal (.docx)",
        data=proposal_bytes,
        file_name="Technical_Solar_Proposal_RAIMAX.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True,
    )

with tab_report:
    st.subheader("Engineering Audit Trail: Assumptions, Formulas & Step-by-Step Sizing")
    st.caption(
        "Complete breakdown of site assumptions, derating factors, formulas, "
        "and governing sizing criteria exported directly to the Excel report."
    )

    non_crit_or_day_kwh = max(0.0, design_daily_kwh - backup_required_kwh_raw)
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
            "Section": "2. Load & Daily Energy Balance",
            "Parameter": "Total Daily Energy & Night/Outage Split",
            "Formula / Basis": "Sum(Qty * Power_W * Hours/Day) / 1000 vs. Critical Backup",
            "Value": f"{design_daily_kwh:.2f} kWh/day",
            "Unit / Note": f"Direct PV (Day/Non-Crit): {non_crit_or_day_kwh:.2f} kWh | Critical Backup: {backup_required_kwh_raw:.2f} kWh",
        },
        {
            "Section": "3. PV Array & Losses (PR)",
            "Parameter": "Performance Ratio & Installed Array",
            "Formula / Basis": f"PR = {pr:.4f} | Req = ({design_daily_kwh:.2f} / ({psh:.2f} * {pr:.4f})) * {safety_margin:.2f}",
            "Value": f"{installed_pv_kwp:.2f} kWp ({installed_panels} panels)",
            "Unit / Note": f"Req: {pv_kwp:.2f} kWp ({req_panels} panels) | Roof: {req_roof_m2:.1f} m2 | DC/AC: {dc_ac_ratio:.2f}",
        },
        {
            "Section": "4. Inverter Sizing",
            "Parameter": "Proposed Commercial Inverter",
            "Formula / Basis": f"max({effective_kw:.2f}/{pf:.2f}, {peak_surge_kw:.2f}/2, MotorSurge={max_motor_surge_kw:.2f}kW/2)*{safety_margin:.2f} vs 3P_Unbal",
            "Value": f"{proposed_inv_kw:g} kW",
            "Unit / Note": f"Min Calc: {rec_inv_kva:.2f} kVA | Governing: {inv_sizing_driver}",
        },
        {
            "Section": "5. Battery Bank Sizing",
            "Parameter": "Energy vs. Discharge Power vs. Inverter Ratio",
            "Formula / Basis": (
                f"E={batt_kwh_energy:.2f} kWh (eta_rt={denom_batt*100:.1f}%) | "
                f"P_disch={batt_kwh_power:.2f} kWh ({per_module_discharge_kw:.1f} kW/mod) | "
                f"InvRatio={batt_kwh_inv_ratio:.2f} kWh"
            ),
            "Value": f"{installed_kwh:.2f} kWh ({num_packs} x {pack_kwh:g} kWh)",
            "Unit / Note": f"Governing: {batt_sizing_driver} | Max Bank Discharge: {total_batt_discharge_kw:.1f} kW",
        },
    ]

    summary_metrics_df = pd.DataFrame(audit_rows)
    st.dataframe(summary_metrics_df, use_container_width=True, hide_index=True)

    excel_bytes = build_excel_report(
        summary_metrics_df=summary_metrics_df,
        loads_df=loads_clean,
        mppt_df=mppt_df,
        meter_summary_df=summary_df,
        phase_df=phase_df,
        cable_df=cable_df,
        prot_df=prot_df,
    )

    st.download_button(
        label="Download Full Engineering Audit Report (.xlsx)",
        data=excel_bytes,
        file_name="solar_engineering_audit_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
