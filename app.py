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
    get_default_meters,
    get_default_meters_for_template,
    load_catalog_data,
    pick_standard_inverter_kw,
    suggest_stringing,
)
from proposal_docx import build_persian_proposal_docx

st.set_page_config(page_title="Solar PV, Battery, Load Balancer & Proposal Generator", layout="wide")

CATALOG_PATH = Path(__file__).parent / "data" / "catalog.json"
catalog = load_catalog_data(CATALOG_PATH)

building_templates = catalog.get("building_templates", {})
default_appliances_df = pd.DataFrame(catalog.get("appliances", []))
panel_presets = catalog.get("panels", [])
inverter_presets = catalog.get("inverters", [])
battery_presets = catalog.get("batteries", [])

panel_map = {p["name"]: p for p in panel_presets}
inv_map = {i["name"]: i for i in inverter_presets}
batt_map = {b["name"]: b for b in battery_presets}

if "loads_df" not in st.session_state:
    st.session_state["loads_df"] = default_appliances_df.copy()
if "meters_df" not in st.session_state:
    st.session_state["meters_df"] = get_default_meters().copy()
if "loads_editor_ver" not in st.session_state:
    st.session_state["loads_editor_ver"] = 0
if "meters_editor_ver" not in st.session_state:
    st.session_state["meters_editor_ver"] = 0

st.title("Solar PV, Inverter, Battery & Proposal Generator")

# Default fallbacks when On-Grid hides battery controls
storage_hours = 6.0
autonomy_days = storage_hours / 24.0
night_load_share_pct = 45.0
grid_assist_kw = 0.0
grid_assist_hours = 0.0
check_all_active_peak = False
dod = 0.85
batt_eff = 0.95
batt_voltage = 51.2
pack_kwh = 5.12
max_c_rate = 0.5
batt_len_m = 3.0
batt_max_vd_pct = 1.0

with st.sidebar:
    with st.expander("1. System & Battery", expanded=True):
        system_mode = st.selectbox(
            "System Architecture",
            ["Hybrid (Backup Critical Loads)", "Off-Grid (All Loads)", "On-Grid (No Battery)"],
        )

        if system_mode != "On-Grid (No Battery)":
            storage_hours = st.number_input(
                "Target Storage Duration (Hours)",
                min_value=1.0,
                max_value=336.0,
                value=6.0,
                step=1.0,
                key="storage_hours_input",
            )
            autonomy_days = storage_hours / 24.0

            batt_preset_name = st.selectbox("Battery Preset", list(batt_map.keys()), index=0)
            b_pre = batt_map[batt_preset_name]

            dod = st.slider(
                "Depth of Discharge (DoD)", 0.40, 0.95, float(b_pre.get("dod", 0.85)), 0.05,
                key=f"batt_dod_{batt_preset_name}",
            )
            batt_eff = st.slider(
                "Battery Efficiency", 0.75, 0.98, float(b_pre.get("eff", 0.95)), 0.01,
                key=f"batt_eff_{batt_preset_name}",
            )
            volt_opts = [24.0, 48.0, 51.2, 200.0, 400.0]
            pre_v = float(b_pre.get("voltage", 51.2))
            v_idx = volt_opts.index(pre_v) if pre_v in volt_opts else 2
            batt_voltage = st.selectbox(
                "Nominal Battery Voltage (V)", volt_opts, index=v_idx,
                key=f"batt_v_{batt_preset_name}",
            )
            pack_kwh = st.number_input(
                "Standard Battery Module (kWh)", min_value=1.0, value=float(b_pre.get("module_kwh", 5.12)), step=0.5,
                key=f"batt_kwh_{batt_preset_name}",
            )
            max_c_rate = st.slider(
                "Max Discharge C-Rate", 0.2, 1.5, float(b_pre.get("max_c_rate", 0.5)), 0.1,
                key=f"batt_c_{batt_preset_name}",
            )

            st.markdown("---")
            check_all_active_peak = st.checkbox("Day/Night & Grid-Assist Check", value=True)
            if check_all_active_peak:
                night_load_share_pct = st.slider("Nighttime Load Share (%)", 10.0, 100.0, 45.0, 5.0)
                grid_assist_kw = st.number_input("Max Grid Assist Power (kW)", 0.0, 100.0, 3.0, 0.5)
                grid_assist_hours = st.number_input("Grid Assist Duration (Hours/Day)", 0.0, 24.0, 2.0, 0.5)

    with st.expander("2. PV Panel, Site Temp & Roof", expanded=False):
        panel_preset_name = st.selectbox("PV Panel Preset", list(panel_map.keys()), index=0)
        p_pre = panel_map[panel_preset_name]

        panel_watt = st.number_input(
            "Panel Power (Wp)", min_value=100.0, value=float(p_pre.get("watt", 580.0)), step=10.0,
            key=f"p_watt_{panel_preset_name}",
        )
        panel_voc = st.number_input(
            "Panel Voc @ STC (V)", min_value=15.0, value=float(p_pre.get("voc", 51.4)), step=0.5,
            key=f"p_voc_{panel_preset_name}",
        )
        panel_vmp = st.number_input(
            "Panel Vmp @ STC (V)", min_value=12.0, value=float(p_pre.get("vmp", 43.2)), step=0.5,
            key=f"p_vmp_{panel_preset_name}",
        )
        panel_imp = st.number_input(
            "Panel Imp @ STC (A)", min_value=1.0, value=float(p_pre.get("imp", 13.43)), step=0.2,
            key=f"p_imp_{panel_preset_name}",
        )
        panel_isc = st.number_input(
            "Panel Isc @ STC (A)", min_value=1.0, value=float(p_pre.get("isc", 14.30)), step=0.2,
            key=f"p_isc_{panel_preset_name}",
        )
        beta_voc = st.number_input(
            "Temp Coeff Voc (%/°C)", max_value=-0.05, value=float(p_pre.get("beta_voc", -0.26)), step=0.01,
            key=f"p_bvoc_{panel_preset_name}",
        )
        beta_vmp = st.number_input(
            "Temp Coeff Vmp (%/°C)", max_value=-0.05, value=float(p_pre.get("beta_vmp", -0.32)), step=0.01,
            key=f"p_bvmp_{panel_preset_name}",
        )
        panel_length_m = st.number_input(
            "Panel Length (m)", min_value=0.5, value=float(p_pre.get("length_m", 2.278)), step=0.01, format="%.3f",
            key=f"p_len_{panel_preset_name}",
        )
        panel_width_m = st.number_input(
            "Panel Width (m)", min_value=0.5, value=float(p_pre.get("width_m", 1.134)), step=0.01, format="%.3f",
            key=f"p_wid_{panel_preset_name}",
        )

        
        t_amb_min = st.number_input("Min Ambient Temp (°C)", min_value=-40.0, max_value=25.0, value=-5.0, step=1.0)
        t_amb_max = st.number_input("Max Ambient Temp (°C)", min_value=15.0, max_value=60.0, value=45.0, step=1.0)
        cell_temp_rise = st.slider("Cell Temp Rise over Ambient (°C)", 15.0, 35.0, 28.0, 1.0)
        mount_type = st.selectbox("Mounting Type", ["Flat Roof (Tilted Rows)", "Pitched Roof (Flush Mount)"])
        default_area_factor = 1.85 if mount_type == "Flat Roof (Tilted Rows)" else 1.20
        area_factor = st.slider(
            "Roof Spacing Factor (1 / GCR)", 1.05, 2.50, default_area_factor, 0.05,
            key=f"area_factor_{mount_type}",
        )
        avail_roof_m2 = st.number_input("Available Roof Area (m², 0 = No Limit)", min_value=0.0, value=0.0, step=5.0)

    with st.expander("3. Inverter & MPPT Limits", expanded=False):
        inv_preset_name = st.selectbox("Inverter Preset", list(inv_map.keys()), index=0)
        i_pre = inv_map[inv_preset_name]

        max_phase_share_pct = st.slider(
            "Max 3P Single-Phase Output (%)", 33.3, 50.0, float(i_pre.get("phase_share_pct", 50.0)), 0.1,
            key=f"inv_pshare_{inv_preset_name}",
        )
        selected_3p_inv_kw = st.number_input(
            "Fixed 3P Inverter Rating (kW, 0 = Auto)", min_value=0.0, value=float(i_pre.get("rated_kw", 0.0)), step=1.0,
            key=f"inv_kw_{inv_preset_name}",
        )
        inv_vdc_max = st.number_input(
            "Inverter Max DC Voltage (V)", min_value=150.0, value=float(i_pre.get("vdc_max", 1000.0)), step=50.0,
            key=f"inv_vdc_{inv_preset_name}",
        )
        mppt_vmin = st.number_input(
            "MPPT Min Voltage (V)", min_value=60.0, value=float(i_pre.get("mppt_vmin", 200.0)), step=10.0,
            key=f"inv_vmin_{inv_preset_name}",
        )
        mppt_vmax = st.number_input(
            "MPPT Max Voltage (V)", min_value=120.0, value=float(i_pre.get("mppt_vmax", 850.0)), step=10.0,
            key=f"inv_vmax_{inv_preset_name}",
        )
        num_mppts = st.number_input(
            "Number of MPPT Inputs", min_value=1, max_value=12, value=int(i_pre.get("num_mppts", 2)), step=1,
            key=f"inv_nmppt_{inv_preset_name}",
        )
        max_str_per_mppt = st.number_input(
            "Max Strings per MPPT", min_value=1, max_value=4, value=int(i_pre.get("max_str_per_mppt", 2)), step=1,
            key=f"inv_str_{inv_preset_name}",
        )
        mppt_imp_max = st.number_input(
            "MPPT Max Operating Current Imp (A)", min_value=5.0, value=float(i_pre.get("imp_max", 26.0)), step=1.0,
            key=f"inv_imp_{inv_preset_name}",
        )
        mppt_isc_max = st.number_input(
            "MPPT Max Short-Circuit Current Isc (A)", min_value=5.0, value=float(i_pre.get("isc_max", 34.0)), step=1.0,
            key=f"inv_isc_{inv_preset_name}",
        )

    with st.expander("4. Cabling & Protection (BoS)", expanded=False):
        dc_len_m = st.number_input("DC String Length — One-Way (m)", min_value=1.0, value=20.0, step=1.0)
        dc_max_vd_pct = st.slider("Max DC String Voltage Drop (%)", 0.5, 3.0, 1.5, 0.1)
        if system_mode != "On-Grid (No Battery)":
            batt_len_m = st.number_input("Battery Cable Length — One-Way (m)", min_value=0.5, value=3.0, step=0.5)
            batt_max_vd_pct = st.slider("Max Battery Voltage Drop (%)", 0.5, 3.0, 1.0, 0.1)
        ac_len_m = st.number_input("AC Output Length — One-Way (m)", min_value=1.0, value=15.0, step=1.0)
        ac_max_vd_pct = st.slider("Max AC Voltage Drop (%)", 0.5, 5.0, 2.0, 0.1)
        ac_conductor = st.selectbox("AC Cable Conductor", ["Copper", "Aluminum"])
        ac_phase_override = st.selectbox("Inverter AC Output Phase", ["Auto (from Meters)", "3P (400V)", "1P (230V)"])
        has_lps = st.checkbox("Building Has External Lightning Rod (LPS)", value=False)

    with st.expander("5. Site Factors, Bill & Margin", expanded=False):
        psh = st.slider("Peak Sun Hours (PSH)", 2.5, 7.5, 5.0, 0.1)
        diversity = st.slider("Diversity Factor", 0.30, 1.00, 0.75, 0.05)
        pf = st.slider("Average Power Factor (cos phi)", 0.75, 1.00, 0.90, 0.01)
        inv_eff = st.slider("Inverter Efficiency", 0.80, 0.99, 0.94, 0.01)
        soiling = st.slider("Soiling / Dust Factor", 0.75, 1.00, 0.93, 0.01)
        temp_factor = st.slider("Temperature Derating", 0.75, 1.00, 0.88, 0.01)
        cloud_factor = st.slider("Cloud / Shading Factor", 0.60, 1.00, 0.95, 0.01)
        wiring_factor = st.slider("DC/AC Wiring Factor", 0.90, 1.00, 0.97, 0.01)
        safety_margin = st.slider("Design Safety Margin", 1.00, 1.40, 1.15, 0.05)
        use_bill = st.checkbox("Cross-check with Monthly Bill", value=False)
        monthly_bill_kwh = (
            st.number_input("Monthly Bill (kWh)", min_value=0.0, value=900.0, step=50.0) if use_bill else 0.0
        )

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

tpl_keys = list(building_templates.keys()) if building_templates else ["villa", "standard_house"]
tpl_labels = {
    k: building_templates[k].get("label", k) if k in building_templates else k
    for k in tpl_keys
}


def _on_template_change():
    tpl_key = st.session_state.get("selected_tpl_key")
    tpl_apps = building_templates.get(tpl_key, {}).get("appliances", [])
    if tpl_apps:
        st.session_state["loads_df"] = pd.DataFrame(tpl_apps).copy()
        st.session_state["loads_editor_ver"] += 1


# -------------------- TAB 1: LOADS & METERS --------------------
with tab_loads:
    t_col1, t_col2 = st.columns([3.0, 1.0])
    with t_col1:
        selected_tpl = st.selectbox(
            "Building Preset Template",
            options=tpl_keys,
            key="selected_tpl_key",
            format_func=lambda k: tpl_labels.get(k, k),
            on_change=_on_template_change,
        )
    with t_col2:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if st.button("Load Default Meters for Template", use_container_width=True):
            st.session_state["meters_df"] = get_default_meters_for_template(selected_tpl).copy()
            st.session_state["meters_editor_ver"] += 1
            st.rerun()

    with st.expander("Smart Building Load Estimator (Optional)", expanded=False):
        b_col1, b_col2, b_col3 = st.columns(3)
        with b_col1:
            bldg_area_m2 = st.number_input("Building Gross Area (m²)", 30.0, 5000.0, 450.0, 10.0)
            num_floors = st.number_input("Upper / Main Floors", 1, 15, 3, 1)
            has_ground_floor = st.checkbox("Include Ground Floor", value=True)
        with b_col2:
            land_area_m2 = st.number_input("Total Plot / Outdoor Area (m²)", 0.0, 20000.0, 1000.0, 20.0)
            enable_outdoor = st.checkbox("Outdoor & Landscape Lighting", value=True)
            enable_pool = st.checkbox("Swimming Pool", value=True)
            enable_parking = st.checkbox("Parking", value=True)
        with b_col3:
            num_bedrooms = st.number_input("Bedrooms", 0, 20, 4, 1)
            num_master_beds = st.number_input("Master Bedrooms", 0, 10, 1, 1)
            has_cinema = st.checkbox("Home Cinema", value=True)
            has_gym = st.checkbox("Home Gym", value=True)
            has_study = st.checkbox("Study Room", value=True)

        pool_pump_w = 0.0
        pool_pump_hrs = 0.0
        has_pool_filtration = False
        if enable_pool:
            p_c1, p_c2, p_c3 = st.columns(3)
            has_pool_filtration = p_c1.checkbox("Pool Filtration Pump", value=True)
            if has_pool_filtration:
                pool_pump_w = p_c2.number_input("Filtration Pump Power (W)", 100.0, 10000.0, 1300.0, 50.0)
                pool_pump_hrs = p_c3.number_input("Filtration Pump Hours/Day", 0.5, 24.0, 5.0, 0.5)

        parking_remote_gate = False
        parking_heater = False
        parking_heater_w = 0.0
        parking_heater_hrs = 0.0
        if enable_parking:
            pk_c1, pk_c2, pk_c3, pk_c4 = st.columns(4)
            parking_remote_gate = pk_c1.checkbox("Remote Gate", value=True)
            parking_heater = pk_c2.checkbox("Parking Heating", value=True)
            if parking_heater:
                parking_heater_w = pk_c3.number_input("Parking Heater Power (W)", 200.0, 15000.0, 1800.0, 100.0)
                parking_heater_hrs = pk_c4.number_input("Parking Heater Hours/Day", 0.5, 24.0, 3.5, 0.5)

        if st.button("Build Loads from Building Details", use_container_width=True):
            total_levels = int(num_floors) + (1 if has_ground_floor else 0)
            indoor_light_w = round(max(180.0, min(4000.0, bldg_area_m2 * 1.6 + total_levels * 120.0)), 0)
            outdoor_light_w = round(max(150.0, min(3500.0, land_area_m2 * 0.65)), 0) if enable_outdoor else 0.0
            rooms_base_w = num_bedrooms * 180.0 + num_master_beds * 150.0 + (450.0 if has_study else 0.0)

            built_rows = [
                {"Select": True, "Appliance": "Indoor Lighting (Area & Floors)", "Category": "Building", "Load Phase": "1P", "Qty": 1, "Power (W)": indoor_light_w, "Hours/Day": 5.5, "Surge": 1.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"},
                {"Select": True, "Appliance": "Kitchen & Refrigeration", "Category": "Building", "Load Phase": "1P", "Qty": 1, "Power (W)": 800.0, "Hours/Day": 14.0, "Surge": 3.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"},
                {"Select": True, "Appliance": f"Rooms ({num_bedrooms} Bed, {num_master_beds} Master) & Study", "Category": "Rooms", "Load Phase": "1P", "Qty": 1, "Power (W)": max(200.0, rooms_base_w), "Hours/Day": 6.0, "Surge": 1.5, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"},
            ]
            if enable_outdoor and outdoor_light_w > 0:
                built_rows.append({"Select": True, "Appliance": "Outdoor & Landscape Lighting", "Category": "Outdoor", "Load Phase": "1P", "Qty": 1, "Power (W)": outdoor_light_w, "Hours/Day": 8.0, "Surge": 1.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
            if has_cinema:
                built_rows.append({"Select": True, "Appliance": "Home Cinema", "Category": "Rooms", "Load Phase": "1P", "Qty": 1, "Power (W)": 650.0, "Hours/Day": 2.5, "Surge": 1.2, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
            if has_gym:
                built_rows.append({"Select": True, "Appliance": "Home Gym", "Category": "Rooms", "Load Phase": "1P", "Qty": 1, "Power (W)": 1100.0, "Hours/Day": 2.0, "Surge": 2.5, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
            if enable_pool and has_pool_filtration and pool_pump_w > 0:
                built_rows.append({"Select": True, "Appliance": "Pool Filtration Pump", "Category": "Pool", "Load Phase": "1P", "Qty": 1, "Power (W)": pool_pump_w, "Hours/Day": pool_pump_hrs, "Surge": 3.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
            if enable_parking:
                if parking_remote_gate:
                    built_rows.append({"Select": True, "Appliance": "Parking Remote Gate", "Category": "Parking", "Load Phase": "1P", "Qty": 1, "Power (W)": 400.0, "Hours/Day": 0.5, "Surge": 2.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
                if parking_heater and parking_heater_w > 0:
                    built_rows.append({"Select": True, "Appliance": "Parking Heating System", "Category": "Parking", "Load Phase": "1P", "Qty": 1, "Power (W)": parking_heater_w, "Hours/Day": parking_heater_hrs, "Surge": 1.5, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})

            built_rows.append({"Select": False, "Appliance": "Central Chiller (Grid Only)", "Category": "HVAC", "Load Phase": "3P", "Qty": 1, "Power (W)": 10000.0, "Hours/Day": 8.0, "Surge": 3.5, "Critical": False, "Pin Meter": "Auto", "Pin Phase": "Auto"})

            st.session_state["loads_df"] = pd.DataFrame(built_rows)
            st.session_state["loads_editor_ver"] += 1
            st.rerun()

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
    category_choices = ["Residential", "Villa", "Industrial", "Building", "Rooms", "Outdoor", "Pool", "Parking", "HVAC"]

    with col_loads:
        st.subheader("Appliances & Pin/Lock Loads")
        edited_loads = st.data_editor(
            st.session_state["loads_df"],
            key=f"loads_editor_{st.session_state['loads_editor_ver']}",
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Select": st.column_config.CheckboxColumn("Select"),
                "Category": st.column_config.SelectboxColumn("Category", options=category_choices),
                "Load Phase": st.column_config.SelectboxColumn("Phase", options=["1P", "3P"]),
                "Qty": st.column_config.NumberColumn("Qty", min_value=1, step=1),
                "Power (W)": st.column_config.NumberColumn("Power (W)", min_value=0, step=50),
                "Hours/Day": st.column_config.NumberColumn("Hours/Day", min_value=0.0, max_value=24.0, step=0.5),
                "Surge": st.column_config.NumberColumn("Surge", min_value=1.0, max_value=6.0, step=0.5),
                "Critical": st.column_config.CheckboxColumn("Critical (ATS)"),
                "Pin Meter": st.column_config.SelectboxColumn("Pin Meter", options=meter_choices),
                "Pin Phase": st.column_config.SelectboxColumn("Pin Phase", options=phase_choices),
            },
        )

# -------------------- CORE ENGINEERING CALCULATIONS --------------------
loads_clean = edited_loads.dropna(subset=["Appliance"]).copy()
loads_clean["Select"] = loads_clean["Select"].fillna(False).astype(bool)
loads_clean["Load Phase"] = loads_clean["Load Phase"].fillna("1P").astype(str)
loads_clean["Qty"] = loads_clean["Qty"].fillna(1).astype(float)
loads_clean["Power (W)"] = loads_clean["Power (W)"].fillna(0).astype(float)
loads_clean["Hours/Day"] = loads_clean["Hours/Day"].fillna(0).astype(float)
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

base_inv_kva = max(effective_kw / pf, peak_surge_kw / 2.0) * safety_margin
rec_inv_kva = max(base_inv_kva, max_req_3p_inv_kw / pf)
ref_inv_kw = selected_3p_inv_kw if selected_3p_inv_kw > 0 else (rec_inv_kva * pf)
proposed_inv_kw = selected_3p_inv_kw if selected_3p_inv_kw > 0 else pick_standard_inverter_kw(ref_inv_kw)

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

# -------------------- TAB 2: PV, MPPT & ROOF --------------------
mppt_df = pd.DataFrame()
with tab_pv:
    st.subheader("PV Array & Inverter Overview")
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
            total_strings = int(
                st.number_input("Total Strings", min_value=1, max_value=48, value=max(1, auto_strings), step=1)
            )
        with c_pps:
            panels_per_string = int(
                st.number_input("Panels per String", min_value=1, max_value=40, value=max(1, auto_p_per_s), step=1)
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
    p3.metric("Net Panel Area", f"{net_area_m2:.1f} m²")
    p4.metric("Required Roof Area", f"{req_roof_m2:.1f} m²", f"Factor x{area_factor:.2f}")
    p5.metric(
        "String Voltage Window",
        f"{v_bounds['n_min_vmp']}–{v_bounds['n_max_voc']} pcs",
        f"Voc@{t_amb_min:g}°C: {v_bounds['voc_cold']:.1f}V",
    )

    if v_bounds["n_min_vmp"] > v_bounds["n_max_voc"]:
        st.error(
            f"Incompatible panel/inverter voltage window: minimum string length ({v_bounds['n_min_vmp']}) "
            f"exceeds maximum safe length ({v_bounds['n_max_voc']})."
        )
    elif auto_mode and not feasible and req_panels > 0:
        st.warning(
            f"Required array ({req_panels} panels) exceeds current inverter MPPT capacity "
            f"(max {int(num_mppts * max_str_per_mppt * v_bounds['n_max_voc'])} panels). "
            "Increase MPPT inputs, strings/MPPT, or split across multiple inverters."
        )

    if avail_roof_m2 > 0 and req_roof_m2 > avail_roof_m2:
        max_fit_panels = (
            int(math.floor(avail_roof_m2 / (single_panel_m2 * area_factor)))
            if (single_panel_m2 * area_factor) > 0
            else 0
        )
        max_fit_kwp = (max_fit_panels * panel_watt) / 1000.0
        st.error(
            f"Roof area shortage: required {req_roof_m2:.1f} m² vs available {avail_roof_m2:.1f} m². "
            f"Maximum physical fit: {max_fit_panels} panels ({max_fit_kwp:.2f} kWp)."
        )

    if dc_ac_ratio > 1.35:
        st.warning(f"High DC/AC ratio ({dc_ac_ratio:.2f}): verify inverter maximum allowable DC oversizing.")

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

# -------------------- TAB 3: BATTERY & DAY/NIGHT --------------------
backup_peak_kw = 0.0
backup_daily_kwh = 0.0
num_packs = 0
installed_kwh = 0.0
req_batt_kwh = 0.0
usable_batt_kwh = 0.0
pv_daily_gen_kwh = installed_pv_kwp * psh * pr
grid_assist_kwh = min(design_daily_kwh, grid_assist_kw * grid_assist_hours) if system_mode != "On-Grid (No Battery)" else 0.0
pv_target_kwh = max(0.0, design_daily_kwh - grid_assist_kwh)
night_avg_kw = effective_kw * (night_load_share_pct / 100.0)
required_kwh_for_hours = night_avg_kw * storage_hours
actual_hours_covered = 0.0

with tab_batt:
    st.subheader("Battery Bank Sizing")
    if system_mode == "On-Grid (No Battery)":
        st.info("On-Grid mode selected: no battery bank is required.")
    else:
        if system_mode == "Hybrid (Backup Critical Loads)":
            backup_df = active[active["Critical"]]
            backup_daily_kwh = (backup_df["Qty"] * backup_df["Power (W)"] * backup_df["Hours/Day"]).sum() / 1000.0
            backup_peak_kw = ((backup_df["Qty"] * backup_df["Power (W)"]).sum() / 1000.0) * diversity
        else:
            backup_daily_kwh = design_daily_kwh
            backup_peak_kw = effective_kw

        denom = dod * batt_eff * inv_eff
        batt_kwh_energy = (backup_daily_kwh * autonomy_days) / denom if denom > 0 else 0.0
        batt_kwh_power = (backup_peak_kw / inv_eff) / max_c_rate if (inv_eff * max_c_rate) > 0 else 0.0
        req_batt_kwh = max(batt_kwh_energy, batt_kwh_power)
        req_batt_ah = (req_batt_kwh * 1000.0) / batt_voltage if batt_voltage > 0 else 0.0
        num_packs = math.ceil(req_batt_kwh / pack_kwh) if (req_batt_kwh > 0 and pack_kwh > 0) else 0
        installed_kwh = num_packs * pack_kwh
        usable_batt_kwh = installed_kwh * dod * batt_eff * inv_eff
        actual_hours_covered = (usable_batt_kwh / night_avg_kw) if night_avg_kw > 0 else 0.0

        b1, b2, b3, b4, b5 = st.columns(5)
        b1.metric("Backup Daily Energy", f"{backup_daily_kwh:.1f} kWh")
        b2.metric("Required Capacity", f"{req_batt_kwh:.2f} kWh")
        b3.metric(f"Capacity @ {batt_voltage:g}V", f"{req_batt_ah:.0f} Ah")
        b4.metric(f"Modules ({pack_kwh:g} kWh)", f"{num_packs} pcs")
        b5.metric("Installed Bank", f"{installed_kwh:.2f} kWh", f"Usable AC: {usable_batt_kwh:.2f} kWh")

        if batt_kwh_power > batt_kwh_energy and req_batt_kwh > 0:
            st.warning(
                f"Peak backup load ({backup_peak_kw:.2f} kW) at {max_c_rate:.1f}C requires {batt_kwh_power:.2f} kWh, "
                f"which exceeds the energy autonomy requirement ({batt_kwh_energy:.2f} kWh)."
            )

        if check_all_active_peak:
            st.divider()
            st.subheader("Day / Night Balance & Storage Stress-Test")
            if running_kw <= 0:
                st.info("No active loads selected to run the storage duration check.")
            else:
                c1, c2, c3, c4 = st.columns(4)
                c1.metric(
                    "Night Storage Needed",
                    f"{required_kwh_for_hours:.2f} kWh",
                    f"{storage_hours:g}h @ {night_avg_kw:.2f} kW",
                )
                c2.metric(
                    "Usable AC Battery Energy",
                    f"{usable_batt_kwh:.2f} kWh",
                    f"~{actual_hours_covered:.1f}h night cover",
                )
                c3.metric(
                    "PV Daily Gen vs Target",
                    f"{pv_daily_gen_kwh:.2f} kWh/day",
                    f"Target: {pv_target_kwh:.2f} kWh (Grid: {grid_assist_kwh:.1f} kWh)",
                )
                c4.metric(
                    "Proposed Inv. Continuous / 2x Surge",
                    f"{proposed_inv_kw:g} kW",
                    f"2x: {proposed_inv_kw * 2:.1f} kW | Surge: {peak_surge_kw:.2f} kW",
                )

                inv_ok = (proposed_inv_kw >= effective_kw) and (proposed_inv_kw * 2.0 >= peak_surge_kw)
                kwh_ok = usable_batt_kwh >= required_kwh_for_hours
                pv_day_ok = pv_daily_gen_kwh >= pv_target_kwh

                if inv_ok and kwh_ok and pv_day_ok:
                    st.success(
                        f"Setup verified: battery covers {storage_hours:g}h nighttime demand, "
                        f"and PV ({pv_daily_gen_kwh:.1f} kWh/d) + grid assist ({grid_assist_kwh:.1f} kWh/d) cover daily load."
                    )
                else:
                    fixes = []
                    if not inv_ok:
                        fixes.append(
                            f"increase inverter capacity for {effective_kw:.2f} kW continuous / {peak_surge_kw:.2f} kW surge"
                        )
                    if not kwh_ok:
                        fixes.append(
                            f"add battery modules (need {required_kwh_for_hours:.2f} kWh usable vs {usable_batt_kwh:.2f} kWh; "
                            f"covers ~{actual_hours_covered:.1f}h now)"
                        )
                    if not pv_day_ok:
                        fixes.append(
                            f"add PV panels (gen {pv_daily_gen_kwh:.2f} vs {pv_target_kwh:.2f} kWh/day target) "
                            "or allow higher grid assist"
                        )
                    st.warning("Gap detected — suggested adjustments: " + "; ".join(fixes) + ".")

# -------------------- TAB 4: METERS & 3-PHASE BALANCE --------------------
with tab_phase:
    st.subheader("Optimized Meter & 3-Phase Allocation")
    if unassigned:
        st.error("Unassigned / Pin conflict loads: " + " | ".join(unassigned))
    st.dataframe(summary_df, use_container_width=True, hide_index=True)

    st.subheader("Per-Phase Breakdown (R / S / T)")
    col_table, col_chart = st.columns([1.6, 1.0])
    with col_table:
        st.dataframe(phase_df, use_container_width=True, hide_index=True)
    with col_chart:
        three_phase_only = phase_df[phase_df["Phase"].isin(["R", "S", "T"])]
        if not three_phase_only.empty:
            pivot_df = three_phase_only.pivot(index="Meter", columns="Phase", values="Load (kW)").fillna(0.0)
            st.bar_chart(pivot_df)
        else:
            st.info("Add at least one 3P meter to view the R / S / T load chart.")

# -------------------- TAB 5: CABLES & PROTECTION (BoS) --------------------
if ac_phase_override == "3P (400V)":
    ac_is_3p = True
elif ac_phase_override == "1P (230V)":
    ac_is_3p = False
else:
    ats_3p = not meters_clean[(meters_clean["Phase"] == "3P") & (meters_clean["ATS"])].empty
    any_3p = not meters_clean[meters_clean["Phase"] == "3P"].empty
    ac_is_3p = ats_3p if system_mode == "Hybrid (Backup Critical Loads)" else any_3p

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

    st.markdown("**Recommended DC & AC Cables**")
    if not cable_df.empty:
        st.dataframe(cable_df, use_container_width=True, hide_index=True)
    else:
        st.info("Select at least one appliance to size DC and AC cables.")

    st.markdown("**Protection Devices (Fuses, SPDs, MCB & RCD)**")
    if not prot_df.empty:
        st.dataframe(prot_df, use_container_width=True, hide_index=True)

# -------------------- FILL TOP KPI BAR --------------------
with kpi_container:
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Daily Energy", f"{design_daily_kwh:.1f} kWh/d", f"PV Gen: {pv_daily_gen_kwh:.0f} kWh/d")
    k2.metric("Installed PV", f"{installed_pv_kwp:.2f} kWp", f"{installed_panels} × {panel_watt:g}W")
    k3.metric("Proposed Inverter", f"{proposed_inv_kw:g} kW", f"Min: {rec_inv_kva:.1f} kVA")
    k4.metric(
        "Battery Bank",
        f"{installed_kwh:.1f} kWh" if system_mode != "On-Grid (No Battery)" else "None",
        f"{num_packs} modules" if system_mode != "On-Grid (No Battery)" else "On-Grid",
    )
    k5.metric("Required Roof", f"{req_roof_m2:.1f} m²", f"Net: {net_area_m2:.1f} m²")

# -------------------- TAB 6: PERSIAN PROPOSAL GENERATOR (DOCX) --------------------
with tab_proposal:
    st.subheader("تولید خودکار پروپوزال فنی فارسی (Word / DOCX)")

    p_col1, p_col2 = st.columns(2)
    with p_col1:
        prop_client_name = st.text_input("مشتری / کارفرما", value="جناب آقای ...")
        prop_project_title = st.text_input("عنوان پروژه", value="سیستم خورشیدی ویلا")
        prop_location = st.text_input("محل پروژه", value="تهران - لواسان")
    with p_col2:
        prop_contact = st.text_input("شخص تماس", value="")
        prop_number = st.text_input("شماره پیشنهاد / تماس", value="")
        prop_date = st.text_input("تاریخ پیشنهاد (شمسی)", value="1405/09/11")

    # Smart Persian default for excluded loads
    auto_excluded_raw = excluded_df["Appliance"].tolist() if not excluded_df.empty else []
    if any("chiller" in name.lower() for name in auto_excluded_raw):
        default_excluded_fa = "چیلر مرکزی"
    else:
        default_excluded_fa = "، ".join(auto_excluded_raw)

    o_col1, o_col2, o_col3, o_col4 = st.columns([1.6, 1.0, 1.0, 1.0])
    with o_col1:
        prop_excluded_fa = st.text_input(
            "بارهای خارج از سایزینگ (در متن و جدول محدودیت‌ها)",
            value=default_excluded_fa,
            help="به‌صورت خودکار از ردیف‌های تیک‌نخورده جدول بارها خوانده می‌شود؛ می‌توانید به فارسی ویرایش کنید.",
        )
    with o_col2:
        included_solar_cable_m = int(
            st.number_input("کابل Solar مشمول در پیشنهاد (متر)", min_value=0, max_value=500, value=50, step=10)
        )
    with o_col3:
        gen_range_pct = st.slider("بازه نوسان تولید روزانه (±%)", 0, 20, 6, 1)
    with o_col4:
        prop_font = st.selectbox("فونت خروجی Word", ["Tahoma", "Vazirmatn", "B Nazanin", "IRANSans"], index=0)

    with st.expander("تنظیمات شرکت ارائه‌دهنده و سربرگ پروپوزال", expanded=False):
        pr_c1, pr_c2 = st.columns(2)
        with pr_c1:
            prop_title = st.text_input("عنوان اصلی سربرگ", value="پروپوزال فنی")
            prop_subtitle_en = st.text_input("زیرعنوان انگلیسی", value="TECHNICAL PROPOSAL")
            provider_company = st.text_input("نام شرکت", value="شرکت پایش انرژی مبنا")
            provider_brand = st.text_input("نام برند", value="برند راهکارهای ذخیره‌سازی انرژی: RAIMAX")
        with pr_c2:
            provider_website = st.text_input("وب‌سایت", value="www.payesh.energy")
            provider_email = st.text_input("ایمیل", value="info@payesh.energy")
            provider_phone = st.text_input("تلفن", value="+98 21 91 07 0148")
            prepared_by = st.text_input("مسئول تهیه", value="")

    include_appendix = st.checkbox(
        "افزودن پیوست مهندسی (جداول MPPT، تراز سه‌فاز، کابل‌کشی و تجهیزات حفاظتی) در صفحه پایانی",
        value=False,
    )

    # Calculate daily generation range cleanly
    daily_gen_min = max(0.0, round(pv_daily_gen_kwh * (1.0 - gen_range_pct / 100.0)))
    daily_gen_max = max(daily_gen_min, round(pv_daily_gen_kwh * (1.0 + gen_range_pct / 100.0)))

    # Live preview table matching proposal
    st.markdown("**پیش‌نمایش جدول مشخصات پیشنهادی (اعداد زنده از محاسبات)**")
    phase_en_lbl = "3ph" if ac_is_3p else "1ph"
    inv_mode_en = "On-Grid" if system_mode == "On-Grid (No Battery)" else ("Off-Grid" if off_grid_mode else "Hybrid")
    preview_df = pd.DataFrame([
        {"مولفه": "پنل خورشیدی", "مقدار پیشنهادی": f"{installed_panels} عدد × {panel_watt:g} W", "توضیح": f"ظرفیت کل آرایه: {installed_pv_kwp:.1f} kWp"},
        {"مولفه": "اینورتر", "مقدار پیشنهادی": f"{proposed_inv_kw:g} kW - {phase_en_lbl} {inv_mode_en}", "توضیح": f"حداقل توان محاسبه‌شده: {rec_inv_kva:.2f} kVA"},
        {"مولفه": "باتری", "مقدار پیشنهادی": f"{installed_kwh:.1f} kWh" if system_mode != "On-Grid (No Battery)" else "ندارد", "توضیح": f"{num_packs} ماژول × {pack_kwh:g} kWh" if system_mode != "On-Grid (No Battery)" else "سیستم متصل به شبکه"},
        {"مولفه": "کابل Solar", "مقدار پیشنهادی": f"{included_solar_cable_m} متر", "توضیح": "کابل مازاد در صورت نیاز با هزینه کارفرما"},
        {"مولفه": "تولید روزانه", "مقدار پیشنهادی": f"{daily_gen_min:.0f} - {daily_gen_max:.0f} kWh", "توضیح": f"میانگین برآوردی: {pv_daily_gen_kwh:.1f} kWh/day"},
    ])
    st.dataframe(preview_df, use_container_width=True, hide_index=True)

    proposal_bytes = build_persian_proposal_docx(
        proposal_title=prop_title,
        proposal_subtitle_en=prop_subtitle_en,
        client_name=prop_client_name,
        project_title=prop_project_title,
        project_location=prop_location,
        contact_person=prop_contact,
        proposal_number=prop_number,
        proposal_date=prop_date,
        provider_company=provider_company,
        provider_brand=provider_brand,
        provider_website=provider_website,
        provider_email=provider_email,
        provider_phone=provider_phone,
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
        font_name=prop_font,
        include_appendix=include_appendix,
        mppt_df=mppt_df,
        meter_summary_df=summary_df,
        cable_df=cable_df,
        prot_df=prot_df,
    )

    st.download_button(
        label="دانلود پروپوزال فنی فارسی (.docx)",
        data=proposal_bytes,
        file_name="Technical_Solar_Proposal_RAIMAX.docx",
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        type="primary",
        use_container_width=True,
    )

# -------------------- TAB 7: TECHNICAL REPORTS --------------------
with tab_report:
    st.subheader("Engineering Summary & Technical Exports")

    summary_metrics_df = pd.DataFrame([
        {"Parameter": "Building Template", "Value": tpl_labels.get(selected_tpl, selected_tpl)},
        {"Parameter": "System Architecture", "Value": system_mode},
        {"Parameter": "Design Daily Energy (kWh/day)", "Value": round(design_daily_kwh, 2)},
        {"Parameter": "Estimated Daily PV Gen (kWh/day)", "Value": round(pv_daily_gen_kwh, 2)},
        {"Parameter": "Diversified Peak Load (kW)", "Value": round(effective_kw, 2)},
        {"Parameter": "Surge Peak Load (kW)", "Value": round(peak_surge_kw, 2)},
        {"Parameter": "Performance Ratio (%)", "Value": round(pr * 100.0, 2)},
        {"Parameter": "Required PV (kWp)", "Value": round(pv_kwp, 2)},
        {"Parameter": "Installed PV (kWp)", "Value": round(installed_pv_kwp, 2)},
        {"Parameter": "Panels (Installed / Required)", "Value": f"{installed_panels} / {req_panels}"},
        {"Parameter": "String Layout", "Value": f"{total_strings} strings x {panels_per_string} panels"},
        {"Parameter": "Required Roof Area (m²)", "Value": round(req_roof_m2, 1)},
        {"Parameter": "Min Inverter (kVA)", "Value": round(rec_inv_kva, 2)},
        {"Parameter": "Proposed Commercial Inverter (kW)", "Value": round(proposed_inv_kw, 1)},
        {"Parameter": "DC / AC Ratio", "Value": round(dc_ac_ratio, 2)},
        {"Parameter": "Installed Battery Bank (kWh)", "Value": round(installed_kwh, 2)},
        {"Parameter": "Battery Modules", "Value": f"{num_packs} x {pack_kwh:g} kWh" if num_packs > 0 else "0"},
    ])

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

    active_names_list = active["Appliance"].tolist() if not active.empty else ["None"]
    excluded_names_list = excluded_df["Appliance"].tolist() if not excluded_df.empty else ["None"]
    meters_summary_lines = [
        f"- {r['Meter']}: Phase={r['Phase']}, Breaker={r['Amps']:.0f}A, ATS={'ENABLED' if r['ATS'] else 'DISABLED'}"
        for _, r in meters_clean.iterrows()
    ] or ["- No meters defined"]

    t_cell_max = t_amb_max + cell_temp_rise
    calc_report_lines = [
        "SOLAR PV, INVERTER, BATTERY & BOS — ENGINEERING AUDIT REPORT",
        "=" * 74,
        f"Building Template          : {tpl_labels.get(selected_tpl, selected_tpl)}",
        f"System Architecture        : {system_mode}",
        "",
        "1. INCLUDED & EXCLUDED LOADS",
        "-" * 52,
        f"Active Loads ({len(active)})        : {', '.join(active_names_list)}",
        f"Excluded Loads (Select=OFF): {', '.join(excluded_names_list)}",
        "",
        "2. METERS & ATS CONFIGURATION",
        "-" * 52,
        *meters_summary_lines,
        "",
        "3. APPLIED FACTORS & ASSUMPTIONS",
        "-" * 52,
        f"- Design Safety Margin         : {safety_margin:.2f}x",
        f"- Peak Sun Hours (PSH)         : {psh:.2f} h/day",
        f"- Diversity Factor (DF)        : {diversity:.2f}",
        f"- Power Factor (cos phi)       : {pf:.2f}",
        f"- Performance Ratio (PR)       : {pr * 100:.2f}% "
        f"[Inv_Eff={inv_eff:.2f}, Soiling={soiling:.2f}, Temp={temp_factor:.2f}, Cloud={cloud_factor:.2f}, Wiring={wiring_factor:.2f}]",
        f"- Site Ambient Temp Min / Max  : {t_amb_min:.1f} C / {t_amb_max:.1f} C (T_cell_max = {t_cell_max:.1f} C)",
        f"- Panel Temp Coeffs            : Beta_Voc = {beta_voc:.2f}%/C, Beta_Vmp = {beta_vmp:.2f}%/C",
        f"- Roof Spacing Factor (1/GCR)  : {area_factor:.2f}x ({mount_type})",
        f"- Max 3P Single-Phase Share    : {max_phase_share_pct:.1f}%",
        f"- Max Voltage Drop Limits      : DC String = {dc_max_vd_pct:.1f}% ({dc_len_m:.1f}m), "
        f"Battery DC = {batt_max_vd_pct:.1f}% ({batt_len_m:.1f}m), AC Feeder = {ac_max_vd_pct:.1f}% ({ac_len_m:.1f}m, {ac_conductor})",
    ]

    if system_mode != "On-Grid (No Battery)":
        calc_report_lines.extend([
            f"- Battery Parameters           : DoD = {dod * 100:.0f}%, Eff = {batt_eff * 100:.0f}%, "
            f"Autonomy = {autonomy_days:.3f} days ({storage_hours:.1f} h), Max C-Rate = {max_c_rate:.2f}C, V_nom = {batt_voltage:g}V",
            f"- Day / Night Parameters       : Night Share = {night_load_share_pct:.1f}%, "
            f"Grid Assist = {grid_assist_kw:.2f} kW x {grid_assist_hours:.1f} h/day ({grid_assist_kwh:.2f} kWh/day)",
        ])

    calc_report_lines.extend([
        "",
        "4. SIZING FORMULAS & RESULTS",
        "-" * 52,
        f"[A] Energy Demand : E_load = {load_daily_kwh:.2f} kWh/day | E_design = {design_daily_kwh:.2f} kWh/day",
        f"[B] PV Array      : Req = {pv_kwp:.2f} kWp ({req_panels} panels) | Installed = {installed_pv_kwp:.2f} kWp ({installed_panels} x {panel_watt:.0f} Wp)",
        f"    Roof & Gen    : Net = {net_area_m2:.1f} m2 | Roof = {req_roof_m2:.1f} m2 | Daily Gen = {pv_daily_gen_kwh:.2f} kWh/day",
        f"[C] String Window : Voc@{t_amb_min:g}C = {v_bounds['voc_cold']:.1f}V | Vmp@{t_cell_max:g}C = {v_bounds['vmp_hot']:.1f}V | "
        f"Valid = {v_bounds['n_min_vmp']}..{v_bounds['n_max_voc']} ({total_strings} x {panels_per_string})",
        f"[D] Inverter      : Running = {running_kw:.2f} kW | Div = {effective_kw:.2f} kW | Surge = {peak_surge_kw:.2f} kW | "
        f"Min = {rec_inv_kva:.2f} kVA | Proposed = {proposed_inv_kw:g} kW (DC/AC = {dc_ac_ratio:.2f})",
        f"[E] Battery       : Backup = {backup_daily_kwh:.2f} kWh/day | Installed = {installed_kwh:.2f} kWh ({num_packs} x {pack_kwh:.2f} kWh) | "
        f"Usable AC = {usable_batt_kwh:.2f} kWh (~{actual_hours_covered:.1f}h night)",
    ])

    calc_report_text = "\n".join(calc_report_lines)

    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button(
            label="Download Engineering Report (.xlsx)",
            data=excel_bytes,
            file_name="solar_engineering_report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with dl2:
        st.download_button(
            label="Download Audit Report (.txt)",
            data=calc_report_text.encode("utf-8"),
            file_name="solar_engineering_audit_report.txt",
            mime="text/plain",
            use_container_width=True,
        )

    with st.expander("View Full Calculation Audit Report", expanded=False):
        st.code(calc_report_text, language="text")
