import math
from pathlib import Path
import pandas as pd
import streamlit as st

from engine import (
    balance_loads,
    build_excel_report,
    calc_cables_and_protection,
    calc_cost_and_roi,
    calc_string_voltage_bounds,
    evaluate_mppt_table,
    evaluate_scenario,
    get_default_meters,
    get_default_meters_for_template,
    load_catalog_data,
    suggest_stringing,
)

st.set_page_config(page_title="Modular Solar PV, Scenario Comparison & Load Balancer", layout="wide")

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

st.title("Modular Solar PV, Pin/Lock, Scenario Comparison & Load Balancer")

storage_hours = 6.0
autonomy_days = storage_hours / 24.0
night_load_share_pct = 45.0
grid_assist_kw = 3.0
grid_assist_hours = 2.0
check_all_active_peak = True

with st.sidebar:
    with st.expander("1. System & Battery Sizing", expanded=True):
        system_mode = st.selectbox(
            "System Architecture",
            ["Hybrid (Backup Critical Loads)", "Off-Grid (All Loads)", "On-Grid (No Battery)"],
        )
        def _sync_hours_from_days():
            st.session_state["storage_hours_input"] = round(st.session_state["autonomy_days_input"] * 24.0, 1)

        def _sync_days_from_hours():
            st.session_state["autonomy_days_input"] = round(st.session_state["storage_hours_input"] / 24.0, 3)

     
        
        storage_hours = st.number_input(
            "Target Battery Storage Duration (Hours)",
            min_value=1.0,
            max_value=336.0,
            value=6.0,
            step=1.0,
            key="storage_hours_input",
        )
        autonomy_days = storage_hours / 24.0

        night_load_share_pct = st.slider(
            "Nighttime Load Share (%)",
            min_value=10.0,
            max_value=100.0,
            value=45.0,
            step=5.0,
        )
        grid_assist_kw = st.number_input(
            "Max Grid Assist Power (kW)",
            min_value=0.0,
            max_value=100.0,
            value=3.0,
            step=0.5,
        )
        grid_assist_hours = st.number_input(
            "Grid Assist Duration (Hours/Day)",
            min_value=0.0,
            max_value=24.0,
            value=2.0,
            step=0.5,
        )
        check_all_active_peak = st.checkbox(
            "Stress-test All Active Loads Together (Peak & Storage)",
            value=True,
        )

        batt_preset_name = st.selectbox("Battery Preset (JSON)", list(batt_map.keys()), index=0)
        b_pre = batt_map[batt_preset_name]

        dod = st.slider("Depth of Discharge (DoD)", 0.40, 0.95, float(b_pre.get("dod", 0.85)), 0.05)
        batt_eff = st.slider("Battery Efficiency", 0.75, 0.98, float(b_pre.get("eff", 0.95)), 0.01)
        volt_opts = [24.0, 48.0, 51.2, 200.0, 400.0]
        pre_v = float(b_pre.get("voltage", 51.2))
        v_idx = volt_opts.index(pre_v) if pre_v in volt_opts else 2
        batt_voltage = st.selectbox("Nominal Battery Voltage (V)", volt_opts, index=v_idx)
        pack_kwh = st.number_input("Standard Battery Module (kWh)", min_value=1.0, value=float(b_pre.get("module_kwh", 5.12)), step=0.5)
        max_c_rate = st.slider("Max Discharge C-Rate", 0.2, 1.5, float(b_pre.get("max_c_rate", 0.5)), 0.1)

    with st.expander("2. Panel Specs, Site Temp & Roof", expanded=False):
        panel_preset_name = st.selectbox("PV Panel Preset (JSON)", list(panel_map.keys()), index=0)
        p_pre = panel_map[panel_preset_name]

        panel_watt = st.number_input("Panel Power (Wp)", min_value=100.0, value=float(p_pre.get("watt", 580.0)), step=10.0)
        panel_voc = st.number_input("Panel Voc @ STC (V)", min_value=15.0, value=float(p_pre.get("voc", 51.4)), step=0.5)
        panel_vmp = st.number_input("Panel Vmp @ STC (V)", min_value=12.0, value=float(p_pre.get("vmp", 43.2)), step=0.5)
        panel_imp = st.number_input("Panel Imp @ STC (A)", min_value=1.0, value=float(p_pre.get("imp", 13.43)), step=0.2)
        panel_isc = st.number_input("Panel Isc @ STC (A)", min_value=1.0, value=float(p_pre.get("isc", 14.30)), step=0.2)
        beta_voc = st.number_input("Temp Coeff Voc (%/°C)", max_value=-0.05, value=float(p_pre.get("beta_voc", -0.26)), step=0.01)
        beta_vmp = st.number_input("Temp Coeff Vmp (%/°C)", max_value=-0.05, value=float(p_pre.get("beta_vmp", -0.32)), step=0.01)
        t_amb_min = st.number_input("Min Ambient Temp (°C)", min_value=-40.0, max_value=25.0, value=-5.0, step=1.0)
        t_amb_max = st.number_input("Max Ambient Temp (°C)", min_value=15.0, max_value=60.0, value=45.0, step=1.0)
        cell_temp_rise = st.slider("Cell Temp Rise over Ambient (°C)", 15.0, 35.0, 28.0, 1.0)
        panel_length_m = st.number_input("Panel Length (m)", min_value=0.5, value=float(p_pre.get("length_m", 2.278)), step=0.01, format="%.3f")
        panel_width_m = st.number_input("Panel Width (m)", min_value=0.5, value=float(p_pre.get("width_m", 1.134)), step=0.01, format="%.3f")
        mount_type = st.selectbox("Mounting Type", ["Flat Roof (Tilted Rows)", "Pitched Roof (Flush Mount)"])
        default_area_factor = 1.85 if mount_type == "Flat Roof (Tilted Rows)" else 1.20
        area_factor = st.slider("Roof Spacing Factor (1 / GCR)", 1.05, 2.50, default_area_factor, 0.05)
        avail_roof_m2 = st.number_input("Available Roof Area (m², 0 = No Limit)", min_value=0.0, value=0.0, step=5.0)

    with st.expander("3. Inverter MPPT & Unbalanced Limits", expanded=False):
        inv_preset_name = st.selectbox("Inverter Preset (JSON)", list(inv_map.keys()), index=0)
        i_pre = inv_map[inv_preset_name]

        max_phase_share_pct = st.slider("Max 3P Single-Phase Output (%)", 33.3, 50.0, float(i_pre.get("phase_share_pct", 50.0)), 0.1)
        selected_3p_inv_kw = st.number_input("Fixed 3P Inverter Rating (kW, 0 = Auto)", min_value=0.0, value=float(i_pre.get("rated_kw", 0.0)), step=1.0)
        inv_vdc_max = st.number_input("Inverter Max DC Voltage (V)", min_value=150.0, value=float(i_pre.get("vdc_max", 1000.0)), step=50.0)
        mppt_vmin = st.number_input("MPPT Min Voltage (V)", min_value=60.0, value=float(i_pre.get("mppt_vmin", 200.0)), step=10.0)
        mppt_vmax = st.number_input("MPPT Max Voltage (V)", min_value=120.0, value=float(i_pre.get("mppt_vmax", 850.0)), step=10.0)
        num_mppts = st.number_input("Number of MPPT Inputs", min_value=1, max_value=12, value=int(i_pre.get("num_mppts", 2)), step=1)
        max_str_per_mppt = st.number_input("Max Strings per MPPT", min_value=1, max_value=4, value=int(i_pre.get("max_str_per_mppt", 2)), step=1)
        mppt_imp_max = st.number_input("MPPT Max Operating Current Imp (A)", min_value=5.0, value=float(i_pre.get("imp_max", 26.0)), step=1.0)
        mppt_isc_max = st.number_input("MPPT Max Short-Circuit Current Isc (A)", min_value=5.0, value=float(i_pre.get("isc_max", 34.0)), step=1.0)

    with st.expander("4. Cabling & Protection (BoS)", expanded=False):
        dc_len_m = st.number_input("DC String Cable Length — One-Way (m)", min_value=1.0, value=20.0, step=1.0)
        dc_max_vd_pct = st.slider("Max DC String Voltage Drop (%)", 0.5, 3.0, 1.5, 0.1)
        batt_len_m = st.number_input("Battery Cable Length — One-Way (m)", min_value=0.5, value=3.0, step=0.5)
        batt_max_vd_pct = st.slider("Max Battery Voltage Drop (%)", 0.5, 3.0, 1.0, 0.1)
        ac_len_m = st.number_input("AC Output Cable Length — One-Way (m)", min_value=1.0, value=15.0, step=1.0)
        ac_max_vd_pct = st.slider("Max AC Voltage Drop (%)", 0.5, 5.0, 2.0, 0.1)
        ac_conductor = st.selectbox("AC Cable Conductor", ["Copper", "Aluminum"])
        ac_phase_override = st.selectbox("Inverter AC Output Phase", ["Auto (from Meters)", "3P (400V)", "1P (230V)"])
        has_lps = st.checkbox("Building Has External Lightning Rod (LPS)", value=False)

    with st.expander("5. Costs, Tariff & ROI Assumptions", expanded=False):
        currency = st.text_input("Currency Symbol", value="$")
        price_per_panel = st.number_input("Price per PV Panel", min_value=0.0, value=float(p_pre.get("price", 160.0)), step=10.0)
        inv_base_cost = st.number_input("Inverter Base Cost", min_value=0.0, value=float(i_pre.get("base_cost", 600.0)), step=50.0)
        inv_cost_per_kw = st.number_input("Inverter Cost per kW", min_value=0.0, value=float(i_pre.get("cost_per_kw", 140.0)), step=10.0)
        price_per_batt_module = st.number_input("Price per Battery Module", min_value=0.0, value=float(b_pre.get("price", 1350.0)), step=50.0)
        price_pv_cable_m = st.number_input("PV Solar Cable Cost (/m)", min_value=0.0, value=2.5, step=0.5)
        price_batt_cable_m = st.number_input("Battery DC Cable Cost (/m)", min_value=0.0, value=9.0, step=1.0)
        price_ac_cable_m = st.number_input("AC Feeder Cable Cost (/m)", min_value=0.0, value=6.0, step=0.5)
        price_fuse = st.number_input("gPV String Fuse Set Cost", min_value=0.0, value=18.0, step=2.0)
        price_spd = st.number_input("SPD Unit Cost (DC/AC)", min_value=0.0, value=75.0, step=5.0)
        price_breaker = st.number_input("Breaker (MCB/MCCB) Cost", min_value=0.0, value=45.0, step=5.0)
        price_rcd = st.number_input("RCD Unit Cost", min_value=0.0, value=65.0, step=5.0)
        structure_install_pct = st.slider("Mounting & Installation (% of Equip.)", 0.0, 60.0, 20.0, 1.0)
        panel_panel_misc_cost = st.number_input("Combiner Box & Misc. Cost", min_value=0.0, value=250.0, step=25.0)

        st.markdown("---")
        tariff_per_kwh = st.number_input("Grid Electricity Tariff (/kWh)", min_value=0.0, value=0.18, step=0.01, format="%.2f")
        export_tariff_per_kwh = st.number_input("Export / Feed-in Tariff (/kWh)", min_value=0.0, value=0.06, step=0.01, format="%.2f")
        self_consumption_pct = st.slider("Self-Consumption Share — On-Grid (%)", 10.0, 100.0, 75.0, 5.0)
        degradation_pct = st.slider("Annual PV Degradation (%/yr)", 0.0, 2.0, 0.5, 0.1)
        tariff_escalation_pct = st.slider("Annual Tariff Escalation (%/yr)", 0.0, 15.0, 4.0, 0.5)
        discount_rate_pct = st.slider("Discount Rate (%/yr)", 0.0, 20.0, 6.0, 0.5)
        project_years = st.slider("Analysis Horizon (Years)", 5, 30, 25, 1)

    with st.expander("6. Environmental & System Factors", expanded=False):
        psh = st.slider("Peak Sun Hours (PSH)", 2.5, 7.5, 5.0, 0.1)
        diversity = st.slider("Diversity Factor", 0.30, 1.00, 0.75, 0.05)
        pf = st.slider("Average Power Factor (cos phi)", 0.75, 1.00, 0.90, 0.01)
        inv_eff = st.slider("Inverter Efficiency", 0.80, 0.99, 0.94, 0.01)
        soiling = st.slider("Soiling / Dust Factor", 0.75, 1.00, 0.93, 0.01)
        temp_factor = st.slider("Temperature Derating", 0.75, 1.00, 0.88, 0.01)
        cloud_factor = st.slider("Cloud / Shading Factor", 0.60, 1.00, 0.95, 0.01)
        wiring_factor = st.slider("DC/AC Wiring Factor", 0.90, 1.00, 0.97, 0.01)

    with st.expander("7. Bill Cross-Check & Margin", expanded=False):
        use_bill = st.checkbox("Cross-check with Monthly Bill", value=False)
        monthly_bill_kwh = st.number_input("Monthly Bill (kWh)", min_value=0.0, value=900.0, step=50.0)
        safety_margin = st.slider("Design Safety Margin", 1.00, 1.40, 1.15, 0.05)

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

selected_tpl = st.selectbox(
    "Building Preset Template (Auto-applies on change)",
    options=tpl_keys,
    key="selected_tpl_key",
    format_func=lambda k: tpl_labels.get(k, k),
    on_change=_on_template_change,
)

col_loads, col_meters = st.columns([1.9, 1.0])

with col_meters:
    st.subheader("2. Meters & ATS Setup")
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

with st.expander("Smart Building Spaces & Conditional Sub-Loads", expanded=True):
    b_col1, b_col2, b_col3 = st.columns(3)
    with b_col1:
        bldg_area_m2 = st.number_input("Building Gross Area /(m²)", min_value=30.0, max_value=5000.0, value=450.0, step=10.0)
        num_floors = st.number_input("Upper / Main Floors", min_value=1, max_value=15, value=3, step=1)
        has_ground_floor = st.checkbox("Include Ground Floor", value=True)
    with b_col2:
        land_area_m2 = st.number_input("Total Plot / Outdoor Area (m²)", min_value=0.0, max_value=20000.0, value=1000.0, step=20.0)
        enable_outdoor = st.checkbox("Outdoor & Landscape Lighting", value=True)
        enable_pool = st.checkbox("Swimming Pool", value=True)
        enable_parking = st.checkbox("Parking", value=True)
    with b_col3:
        st.markdown("**Rooms & Spaces**")
        num_bedrooms = st.number_input("Bedrooms", min_value=0, max_value=20, value=4, step=1)
        num_master_beds = st.number_input("Master Bedrooms", min_value=0, max_value=10, value=1, step=1)
        has_cinema = st.checkbox("Home Cinema ", value=True)
        has_gym = st.checkbox("Home Gym", value=True)
        has_study = st.checkbox("Study Room", value=True)

    pool_pump_w = 0.0
    pool_pump_hrs = 0.0
    if enable_pool:
        st.markdown("**Pool Options**")
        p_c1, p_c2 = st.columns(2)
        has_pool_filtration = p_c1.checkbox("Pool Filtration Pump", value=True)
        if has_pool_filtration:
            pool_pump_w = p_c2.number_input("Filtration Pump Power (W)", min_value=100.0, max_value=10000.0, value=1300.0, step=50.0)
            pool_pump_hrs = st.number_input("Filtration Pump Hours/Day", min_value=0.5, max_value=24.0, value=5.0, step=0.5)

    parking_remote_gate = False
    parking_heater = False
    parking_heater_w = 0.0
    parking_heater_hrs = 0.0
    if enable_parking:
        st.markdown("**Parking Options**")
        pk_c1, pk_c2 = st.columns(2)
        parking_remote_gate = pk_c1.checkbox("Remote Gate", value=True)
        parking_heater = pk_c2.checkbox("Parking Heating", value=True)
        if parking_heater:
            parking_heater_w = st.number_input("Parking Heater Power (W)", min_value=200.0, max_value=15000.0, value=1800.0, step=100.0)
            parking_heater_hrs = st.number_input("Parking Heater Hours/Day", min_value=0.5, max_value=24.0, value=3.5, step=0.5)

    if st.button("Build Loads from Building Details", use_container_width=True):
        total_levels = int(num_floors) + (1 if has_ground_floor else 0)
        
        indoor_light_w = round(max(180.0, min(4000.0, bldg_area_m2 * 1.6 + total_levels * 120.0)), 0)
       
        outdoor_light_w = round(max(150.0, min(3500.0, land_area_m2 * 0.65)), 0) if enable_outdoor else 0.0
        
        rooms_base_w = num_bedrooms * 180.0 + num_master_beds * 150.0 + (450.0 if has_study else 0.0)
        cinema_w = 650.0 if has_cinema else 0.0
        gym_w = 1100.0 if has_gym else 0.0

        built_rows = [
            {"Select": True, "Appliance": "Indoor Lighting (Area & Floors)", "Category": "Building", "Load Phase": "1P", "Qty": 1, "Power (W)": indoor_light_w, "Hours/Day": 5.5, "Surge": 1.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"},
            {"Select": True, "Appliance": "Kitchen & Refrigeration", "Category": "Building", "Load Phase": "1P", "Qty": 1, "Power (W)": 800.0, "Hours/Day": 14.0, "Surge": 3.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"},
            {"Select": True, "Appliance": f"Rooms ({num_bedrooms} Bed, {num_master_beds} Master) & Study", "Category": "Rooms", "Load Phase": "1P", "Qty": 1, "Power (W)": max(200.0, rooms_base_w), "Hours/Day": 6.0, "Surge": 1.5, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"},
        ]
        if enable_outdoor and outdoor_light_w > 0:
            built_rows.append({"Select": True, "Appliance": "Outdoor & Landscape Lighting", "Category": "Outdoor", "Load Phase": "1P", "Qty": 1, "Power (W)": outdoor_light_w, "Hours/Day": 8.0, "Surge": 1.0, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
        if has_cinema:
            built_rows.append({"Select": True, "Appliance": "Home Cinema", "Category": "Rooms", "Load Phase": "1P", "Qty": 1, "Power (W)": cinema_w, "Hours/Day": 2.5, "Surge": 1.2, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
        if has_gym:
            built_rows.append({"Select": True, "Appliance": "Home Gym", "Category": "Rooms", "Load Phase": "1P", "Qty": 1, "Power (W)": gym_w, "Hours/Day": 2.0, "Surge": 2.5, "Critical": True, "Pin Meter": "Auto", "Pin Phase": "Auto"})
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
with col_loads:
    st.subheader("1. Appliances, Pin/Lock & Custom Loads")
    edited_loads = st.data_editor(
        st.session_state["loads_df"],
        key=f"loads_editor_{st.session_state['loads_editor_ver']}",
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Select": st.column_config.CheckboxColumn("Select"),
            "Category": st.column_config.SelectboxColumn("Category", options=["Residential", "Villa", "Industrial"]),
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
running_kw = (active["Qty"] * active["Power (W)"]).sum() / 1000.0
effective_kw = running_kw * diversity
max_surge_delta_kw = ((active["Power (W)"] * (active["Surge"] - 1.0)).clip(lower=0)).max() / 1000.0 if not active.empty else 0.0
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

st.divider()
st.subheader("3. PV & Inverter Sizing")
m1, m2, m3, m4, m5 = st.columns(5)
m1.metric("Daily Energy (Design)", f"{design_daily_kwh:.1f} kWh")
m2.metric("Performance Ratio (PR)", f"{pr * 100:.1f}%")
m3.metric("Required PV Array", f"{pv_kwp:.2f} kWp")
m4.metric("Diversified Peak Load", f"{effective_kw:.2f} kW")
m5.metric("Min Inverter (w/ Unbal.)", f"{rec_inv_kva:.2f} kVA")

st.divider()
st.subheader("4. Panel Count, Roof Area & MPPT Stringing")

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
ref_inv_kw = selected_3p_inv_kw if selected_3p_inv_kw > 0 else (rec_inv_kva * pf)
dc_ac_ratio = (installed_pv_kwp / ref_inv_kw) if ref_inv_kw > 0 else 0.0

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
    max_fit_panels = int(math.floor(avail_roof_m2 / (single_panel_m2 * area_factor))) if (single_panel_m2 * area_factor) > 0 else 0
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

st.divider()
st.subheader("5. Battery Bank Sizing")
backup_peak_kw = 0.0
backup_daily_kwh = 0.0
num_packs = 0
installed_kwh = 0.0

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

    b1, b2, b3, b4, b5 = st.columns(5)
    b1.metric("Backup Daily Energy", f"{backup_daily_kwh:.1f} kWh")
    b2.metric("Required Capacity", f"{req_batt_kwh:.2f} kWh")
    b3.metric(f"Capacity @ {batt_voltage:g}V", f"{req_batt_ah:.0f} Ah")
    b4.metric(f"Modules ({pack_kwh:g} kWh)", f"{num_packs} pcs")
    b5.metric("Installed Bank", f"{installed_kwh:.2f} kWh")

    if batt_kwh_power > batt_kwh_energy and req_batt_kwh > 0:
        st.warning(
            f"Peak backup load ({backup_peak_kw:.2f} kW) at {max_c_rate:.1f}C requires {batt_kwh_power:.2f} kWh, "
            f"which exceeds the energy autonomy requirement ({batt_kwh_energy:.2f} kWh)."
        )

    if check_all_active_peak:
        all_active_running_kw = (active["Qty"] * active["Power (W)"]).sum() / 1000.0 if not active.empty else 0.0
        if all_active_running_kw <= 0:
            st.info("No active loads selected to run storage duration stress-test.")
        else:
            usable_batt_kwh = installed_kwh * dod * batt_eff
            all_active_avg_kw = all_active_running_kw * diversity
            night_share = night_load_share_pct / 100.0
            grid_assist_share = grid_assist_hours / 100.0

          
            night_avg_kw = all_active_avg_kw * night_share
            required_kwh_for_hours = night_avg_kw * storage_hours
            actual_hours_covered = (usable_batt_kwh / night_avg_kw) if night_avg_kw > 0 else 0.0

          
            pv_daily_gen_kwh = installed_pv_kwp * psh * pr
            pv_covered_with_grid_kwh = design_daily_kwh * (1.0 - grid_assist_share)
            inv_active_kw_cap = rec_inv_kva * pf

            st.markdown("**Day / Night Optimization & Storage Duration Check**")
            c_chk1, c_chk2, c_chk3, c_chk4 = st.columns(4)
            c_chk1.metric(
                "Night Storage Needed",
                f"{required_kwh_for_hours:.2f} kWh",
                f"{storage_hours:g}h @ {night_avg_kw:.2f} kW night",
            )
            c_chk2.metric(
                "Usable Battery Energy",
                f"{usable_batt_kwh:.2f} kWh",
                f"~{actual_hours_covered:.1f}h night cover",
            )
            c_chk3.metric(
                "PV Daily Gen vs Target",
                f"{pv_daily_gen_kwh:.2f} kWh/day",
                f"PV target: {pv_covered_with_grid_kwh:.2f} kWh ({grid_assist_hours:.0f}% grid)",
            )
            c_chk4.metric(
                "Inverter / Surge Peak",
                f"{inv_active_kw_cap:.2f} kW cap",
                f"Surge peak: {peak_surge_kw:.2f} kW",
            )

            inv_ok = inv_active_kw_cap >= peak_surge_kw
            kwh_ok = usable_batt_kwh >= required_kwh_for_hours
            pv_day_ok = pv_daily_gen_kwh >= pv_covered_with_grid_kwh

            if inv_ok and kwh_ok and pv_day_ok:
                st.success(
                    f"Cost-balanced setup verified: battery covers {storage_hours:g}h nighttime demand, "
                    f"and PV + up to {grid_assist_hours:.0f}% daytime grid assist cover daily load."
                )
            else:
                fixes = []
                if not inv_ok:
                    fixes.append(
                        f"increase inverter capacity above {peak_surge_kw:.2f} kW surge or stagger heavy loads (pool/pump/gym/heater)"
                    )
                if not kwh_ok:
                    fixes.append(
                        f"add battery modules (need {required_kwh_for_hours:.2f} kWh usable vs {usable_batt_kwh:.2f} kWh) "
                        f"or adjust night hours/share (~{actual_hours_covered:.1f}h possible now)"
                    )
                if not pv_day_ok:
                    fixes.append(
                        f"add PV panels (gen {pv_daily_gen_kwh:.2f} vs {pv_covered_with_grid_kwh:.2f} kWh/day target) "
                        "or allow slightly higher daytime grid top-up"
                    )
                st.warning("Optimization gap detected — suggested adjustments: " + "; ".join(fixes) + ".")
backup_peak_kw = 0.0
backup_daily_kwh = 0.0
num_packs = 0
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

    b1, b2, b3, b4, b5 = st.columns(5)
    b1.metric("Backup Daily Energy", f"{backup_daily_kwh:.1f} kWh")
    b2.metric("Required Capacity", f"{req_batt_kwh:.2f} kWh")
    b3.metric(f"Capacity @ {batt_voltage:g}V", f"{req_batt_ah:.0f} Ah")
    b4.metric(f"Modules ({pack_kwh:g} kWh)", f"{num_packs} pcs")
    b5.metric("Installed Bank", f"{installed_kwh:.2f} kWh")

    if batt_kwh_power > batt_kwh_energy and req_batt_kwh > 0:
        st.warning(
            f"Peak backup load ({backup_peak_kw:.2f} kW) at {max_c_rate:.1f}C requires {batt_kwh_power:.2f} kWh, "
            f"which exceeds the energy autonomy requirement ({batt_kwh_energy:.2f} kWh)."
        )

st.divider()
st.subheader("6. DC / AC Cable Sizing & Protection Devices (BoS)")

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
    ref_inv_kw,
    ac_is_3p,
    pf,
    phase_share_ratio,
    ac_len_m,
    ac_max_vd_pct,
    ac_conductor,
    has_lps,
)

for note in bos_notes:
    st.info(note)

st.markdown("**Recommended DC & AC Cables**")
if not cable_df.empty:
    cable_display_df = cable_df.drop(columns=["Parallel Runs", "Circuit Multiplier"])
    st.dataframe(cable_display_df, use_container_width=True, hide_index=True)
else:
    st.info("Select at least one appliance to size DC and AC cables.")

st.markdown("**Protection Devices (Fuses, SPDs, MCB & RCD)**")
if not prot_df.empty:
    prot_display_df = prot_df.drop(columns=["Unit Count"])
    st.dataframe(prot_display_df, use_container_width=True, hide_index=True)

st.divider()
st.subheader("7. Cost Estimate (CAPEX), Bill Savings & ROI")

fin = calc_cost_and_roi(
    installed_panels=installed_panels,
    installed_pv_kwp=installed_pv_kwp,
    price_per_panel=price_per_panel,
    selected_3p_inv_kw=selected_3p_inv_kw,
    rec_inv_kva=rec_inv_kva,
    pf=pf,
    inv_base_cost=inv_base_cost,
    inv_cost_per_kw=inv_cost_per_kw,
    system_mode=system_mode,
    num_packs=num_packs,
    price_per_batt_module=price_per_batt_module,
    cable_df=cable_df,
    price_pv_cable_m=price_pv_cable_m,
    price_batt_cable_m=price_batt_cable_m,
    price_ac_cable_m=price_ac_cable_m,
    prot_df=prot_df,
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
    self_consumption_pct=self_consumption_pct,
    backup_daily_kwh=backup_daily_kwh,
    design_daily_kwh=design_daily_kwh,
    tariff_escalation_pct=tariff_escalation_pct,
    discount_rate_pct=discount_rate_pct,
    project_years=int(project_years),
)

sp_str = f"{fin['simple_payback_yrs']:.1f} yrs" if math.isfinite(fin["simple_payback_yrs"]) else "N/A"
dp_str = f"{fin['disc_payback_yrs']:.1f} yrs" if fin["disc_payback_yrs"] is not None else f"> {int(project_years)} yrs"

f1, f2, f3, f4, f5 = st.columns(5)
f1.metric("Total System CAPEX", f"{currency}{fin['total_capex']:,.0f}")
f2.metric("Est. Monthly Bill Savings", f"{currency}{fin['monthly_savings_y1']:,.0f}/mo", f"Self-use: {fin['eff_self_cons_pct']:.0f}%")
f3.metric("Year-1 Annual Savings", f"{currency}{fin['annual_savings_y1']:,.0f}/yr", f"Gen: {fin['annual_gen_y1_kwh']:,.0f} kWh")
f4.metric("Simple Payback", sp_str, f"Disc.: {dp_str}")
f5.metric(f"{int(project_years)}-Yr Net ROI", f"{fin['roi_pct']:.0f}%", f"Net: {currency}{fin['net_profit_lifetime']:,.0f}")

col_bom, col_cf = st.columns([1.0, 1.3])
with col_bom:
    st.markdown("**Cost Breakdown (BoM)**")
    bom_show = fin["bom_df"].copy()
    bom_show[f"Cost ({currency})"] = bom_show["Cost"].map(lambda x: f"{x:,.2f}")
    bom_show = bom_show.drop(columns=["Cost"])
    st.dataframe(bom_show, use_container_width=True, hide_index=True)

with col_cf:
    st.markdown("**Cumulative Savings Trajectory**")
    cf_chart_df = fin["cashflow_df"].set_index("Year")[["Cumulative Savings", "Discounted Cum. CF"]]
    st.line_chart(cf_chart_df)

st.divider()
st.subheader("8. Side-by-Side Scenario Comparison (Cost, ROI & Load Resilience)")

sc_col_a, sc_col_b = st.columns(2)
mode_options = ["On-Grid (No Battery)", "Hybrid (Backup Critical Loads)", "Off-Grid (All Loads)"]

with sc_col_a:
    st.markdown("**Scenario A**")
    sc_a_name = st.text_input("Scenario A Label", value="Scenario A: On-Grid")
    sc_a_mode = st.selectbox("Scenario A Mode", mode_options, index=0)
    sc_a_packs = int(st.number_input("Scenario A Battery Modules (0 = Auto)", min_value=0, max_value=30, value=0, step=1))
    sc_a_autonomy = st.slider("Scenario A Autonomy (Days)", 0.25, 5.0, autonomy_days, 0.25, key="sc_a_aut")
    sc_a_inv_kw = st.number_input("Scenario A Fixed 3P Inv (kW, 0 = Auto)", min_value=0.0, value=selected_3p_inv_kw, step=1.0, key="sc_a_inv")

with sc_col_b:
    st.markdown("**Scenario B**")
    sc_b_name = st.text_input("Scenario B Label", value="Scenario B: Hybrid + Battery")
    sc_b_mode = st.selectbox("Scenario B Mode", mode_options, index=1)
    sc_b_packs = int(st.number_input("Scenario B Battery Modules (0 = Auto)", min_value=0, max_value=30, value=0, step=1))
    sc_b_autonomy = st.slider("Scenario B Autonomy (Days)", 0.25, 5.0, autonomy_days, 0.25, key="sc_b_aut")
    sc_b_inv_kw = st.number_input("Scenario B Fixed 3P Inv (kW, 0 = Auto)", min_value=0.0, value=selected_3p_inv_kw, step=1.0, key="sc_b_inv")

common_sc_kwargs = dict(
    active_df=active,
    meters_df=meters_clean,
    diversity=diversity,
    pf=pf,
    phase_share_ratio=phase_share_ratio,
    safety_margin=safety_margin,
    design_daily_kwh=design_daily_kwh,
    effective_kw=effective_kw,
    peak_surge_kw=peak_surge_kw,
    psh=psh,
    pr=pr,
    panel_watt=panel_watt,
    panel_imp=panel_imp,
    panel_isc=panel_isc,
    v_bounds=v_bounds,
    num_mppts_int=int(num_mppts),
    max_str_int=int(max_str_per_mppt),
    mppt_imp_max=mppt_imp_max,
    mppt_isc_max=mppt_isc_max,
    dod=dod,
    batt_eff=batt_eff,
    inv_eff=inv_eff,
    batt_voltage=batt_voltage,
    pack_kwh=pack_kwh,
    max_c_rate=max_c_rate,
    dc_len_m=dc_len_m,
    dc_max_vd_pct=dc_max_vd_pct,
    batt_len_m=batt_len_m,
    batt_max_vd_pct=batt_max_vd_pct,
    ac_is_3p=ac_is_3p,
    ac_len_m=ac_len_m,
    ac_max_vd_pct=ac_max_vd_pct,
    ac_conductor=ac_conductor,
    has_lps=has_lps,
    price_per_panel=price_per_panel,
    inv_base_cost=inv_base_cost,
    inv_cost_per_kw=inv_cost_per_kw,
    price_per_batt_module=price_per_batt_module,
    price_pv_cable_m=price_pv_cable_m,
    price_batt_cable_m=price_batt_cable_m,
    price_ac_cable_m=price_ac_cable_m,
    price_fuse=price_fuse,
    price_spd=price_spd,
    price_breaker=price_breaker,
    price_rcd=price_rcd,
    structure_install_pct=structure_install_pct,
    panel_panel_misc_cost=panel_panel_misc_cost,
    degradation_pct=degradation_pct,
    tariff_per_kwh=tariff_per_kwh,
    export_tariff_per_kwh=export_tariff_per_kwh,
    tariff_escalation_pct=tariff_escalation_pct,
    discount_rate_pct=discount_rate_pct,
    project_years_int=int(project_years),
)

res_a = evaluate_scenario(
    name=sc_a_name,
    mode=sc_a_mode,
    autonomy_d=sc_a_autonomy,
    fixed_packs=sc_a_packs,
    fixed_3p_inv=sc_a_inv_kw,
    self_cons_override=self_consumption_pct,
    **common_sc_kwargs,
)

res_b = evaluate_scenario(
    name=sc_b_name,
    mode=sc_b_mode,
    autonomy_d=sc_b_autonomy,
    fixed_packs=sc_b_packs,
    fixed_3p_inv=sc_b_inv_kw,
    self_cons_override=self_consumption_pct,
    **common_sc_kwargs,
)

capex_diff = res_b["fin"]["total_capex"] - res_a["fin"]["total_capex"]
sav_diff = res_b["fin"]["annual_savings_y1"] - res_a["fin"]["annual_savings_y1"]
sp_a_txt = f"{res_a['fin']['simple_payback_yrs']:.1f} yrs" if math.isfinite(res_a["fin"]["simple_payback_yrs"]) else "N/A"
sp_b_txt = f"{res_b['fin']['simple_payback_yrs']:.1f} yrs" if math.isfinite(res_b["fin"]["simple_payback_yrs"]) else "N/A"
dp_a_txt = f"{res_a['fin']['disc_payback_yrs']:.1f} yrs" if res_a["fin"]["disc_payback_yrs"] is not None else f"> {int(project_years)} yrs"
dp_b_txt = f"{res_b['fin']['disc_payback_yrs']:.1f} yrs" if res_b["fin"]["disc_payback_yrs"] is not None else f"> {int(project_years)} yrs"

cmp_rows = [
    {
        "Metric": "Architecture Mode",
        res_a["name"]: res_a["mode"],
        res_b["name"]: res_b["mode"],
        "Delta (B - A)": "-",
    },
    {
        "Metric": "Battery Bank",
        res_a["name"]: f"{res_a['installed_kwh']:.2f} kWh ({res_a['num_packs']} pcs)",
        res_b["name"]: f"{res_b['installed_kwh']:.2f} kWh ({res_b['num_packs']} pcs)",
        "Delta (B - A)": f"{(res_b['installed_kwh'] - res_a['installed_kwh']):+.2f} kWh",
    },
    {
        "Metric": "Total CAPEX",
        res_a["name"]: f"{currency}{res_a['fin']['total_capex']:,.0f}",
        res_b["name"]: f"{currency}{res_b['fin']['total_capex']:,.0f}",
        "Delta (B - A)": f"{currency}{capex_diff:+,.0f}",
    },
    {
        "Metric": "Year-1 Monthly Savings",
        res_a["name"]: f"{currency}{res_a['fin']['monthly_savings_y1']:,.0f}/mo",
        res_b["name"]: f"{currency}{res_b['fin']['monthly_savings_y1']:,.0f}/mo",
        "Delta (B - A)": f"{currency}{(sav_diff / 12.0):+,.0f}/mo",
    },
    {
        "Metric": "Year-1 Annual Savings",
        res_a["name"]: f"{currency}{res_a['fin']['annual_savings_y1']:,.0f}/yr",
        res_b["name"]: f"{currency}{res_b['fin']['annual_savings_y1']:,.0f}/yr",
        "Delta (B - A)": f"{currency}{sav_diff:+,.0f}/yr",
    },
    {
        "Metric": "Simple Payback",
        res_a["name"]: sp_a_txt,
        res_b["name"]: sp_b_txt,
        "Delta (B - A)": "-",
    },
    {
        "Metric": "Discounted Payback",
        res_a["name"]: dp_a_txt,
        res_b["name"]: dp_b_txt,
        "Delta (B - A)": "-",
    },
    {
        "Metric": f"{int(project_years)}-Yr Net ROI",
        res_a["name"]: f"{res_a['fin']['roi_pct']:.0f}%",
        res_b["name"]: f"{res_b['fin']['roi_pct']:.0f}%",
        "Delta (B - A)": f"{(res_b['fin']['roi_pct'] - res_a['fin']['roi_pct']):+.0f}%",
    },
    {
        "Metric": "Outage Load Resilience",
        res_a["name"]: res_a["resilience_desc"],
        res_b["name"]: res_b["resilience_desc"],
        "Delta (B - A)": "-",
    },
    {
        "Metric": "Est. Peak Backup Duration",
        res_a["name"]: f"{res_a['backup_hours']:.1f} hrs" if res_a["backup_hours"] > 0 else "0.0 hrs",
        res_b["name"]: f"{res_b['backup_hours']:.1f} hrs" if res_b["backup_hours"] > 0 else "0.0 hrs",
        "Delta (B - A)": f"{(res_b['backup_hours'] - res_a['backup_hours']):+.1f} hrs",
    },
]
cmp_df = pd.DataFrame(cmp_rows)
st.dataframe(cmp_df, use_container_width=True, hide_index=True)

cf_a = res_a["fin"]["cashflow_df"].set_index("Year")["Cumulative Savings"].rename(f"{res_a['name']} (Cum.)")
cf_b = res_b["fin"]["cashflow_df"].set_index("Year")["Cumulative Savings"].rename(f"{res_b['name']} (Cum.)")
st.line_chart(pd.concat([cf_a, cf_b], axis=1))

st.divider()
st.subheader("9. Optimized Meter & 3-Phase Allocation")
if unassigned:
    st.error("Unassigned / Pin conflict loads: " + " | ".join(unassigned))

st.dataframe(summary_df, use_container_width=True, hide_index=True)

st.subheader("10. Per-Phase Breakdown (R / S / T)")
col_table, col_chart = st.columns([1.6, 1.0])

with col_table:
    st.dataframe(phase_df, use_container_width=True, hide_index=True)

with col_chart:
    three_phase_only = phase_df[phase_df["Phase"].isin(["R", "S", "T"])]
    if not three_phase_only.empty:
        pivot_df = three_phase_only.pivot(index="Meter", columns="Phase", values="Load (kW)").fillna(0.0)
        st.bar_chart(pivot_df)
    else:
        st.info("Add at least one 3P meter to view the R / S / T comparison chart.")

st.divider()
st.subheader("11. Export Full Engineering Report (Excel)")

summary_metrics_df = pd.DataFrame([
    {"Parameter": "System Architecture", "Value": system_mode},
    {"Parameter": "Design Daily Energy (kWh)", "Value": round(design_daily_kwh, 2)},
    {"Parameter": "Performance Ratio (%)", "Value": round(pr * 100.0, 2)},
    {"Parameter": "Required PV (kWp)", "Value": round(pv_kwp, 2)},
    {"Parameter": "Installed PV (kWp)", "Value": round(installed_pv_kwp, 2)},
    {"Parameter": "Panels (Installed / Required)", "Value": f"{installed_panels} / {req_panels}"},
    {"Parameter": "Min Inverter (kVA)", "Value": round(rec_inv_kva, 2)},
    {"Parameter": "Installed Battery Bank (kWh)", "Value": round(installed_kwh if system_mode != "On-Grid (No Battery)" else 0.0, 2)},
    {"Parameter": f"Total CAPEX ({currency})", "Value": round(fin["total_capex"], 2)},
    {"Parameter": f"Year-1 Annual Savings ({currency})", "Value": round(fin["annual_savings_y1"], 2)},
    {"Parameter": "Simple Payback (yrs)", "Value": round(fin["simple_payback_yrs"], 2) if math.isfinite(fin["simple_payback_yrs"]) else "N/A"},
    {"Parameter": f"{int(project_years)}-Yr Net ROI (%)", "Value": round(fin["roi_pct"], 1)},
])

excel_bytes = build_excel_report(
    summary_metrics_df=summary_metrics_df,
    bom_df=fin["bom_df"],
    cmp_df=cmp_df,
    cashflow_df=fin["cashflow_df"],
    loads_df=loads_clean,
    meter_summary_df=summary_df,
    phase_df=phase_df,
    cable_df=cable_df,
    prot_df=prot_df,
)

st.download_button(
    label="Download Full Design, Scenario Comparison & BoM (.xlsx)",
    data=excel_bytes,
    file_name="solar_design_scenario_comparison_bom.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

st.divider()
st.subheader("12. Complete Engineering Audit Report — All Factors & Formulas (English)")

active_names_list = active["Appliance"].tolist() if not active.empty else ["None"]
excluded_df = loads_clean[~loads_clean["Select"]]
excluded_names_list = excluded_df["Appliance"].tolist() if not excluded_df.empty else ["None"]
meters_summary_lines = [
    f"- {r['Meter']}: Phase={r['Phase']}, Breaker={r['Amps']:.0f}A, ATS={'ENABLED' if r['ATS'] else 'DISABLED'}"
    for _, r in meters_clean.iterrows()
] or ["- No meters defined"]

_inst_kwh_report = installed_kwh if system_mode != "On-Grid (No Battery)" else 0.0
_packs_report = num_packs if system_mode != "On-Grid (No Battery)" else 0
_usable_kwh_report = _inst_kwh_report * dod * batt_eff
_all_run_kw_report = (active["Qty"] * active["Power (W)"]).sum() / 1000.0 if not active.empty else 0.0
_all_div_kw_report = _all_run_kw_report * diversity
_night_share_frac = night_load_share_pct / 100.0
if "night_load_share_pct" not in locals() and "night_load_share_pct" not in globals():
    night_load_share_pct = 45.0
if "grid_assist_kw" not in locals() and "grid_assist_kw" not in globals():
    grid_assist_kw = 3.0
if "grid_assist_hours" not in locals() and "grid_assist_hours" not in globals():
    grid_assist_hours = 2.0
_night_div_kw_report = _all_div_kw_report * _night_share_frac
_req_kwh_target_hrs = _night_div_kw_report * storage_hours
_cov_hrs_report = (_usable_kwh_report / _night_div_kw_report) if _night_div_kw_report > 0 else 0.0
_grid_assist_kwh_report = min(design_daily_kwh, grid_assist_kw * grid_assist_hours)
_pv_needed_day_report = max(0.0, design_daily_kwh - _grid_assist_kwh_report)
_pv_gen_day_report = installed_pv_kwp * psh * pr
_t_cell_max = t_amb_max + cell_temp_rise

calc_report_lines = [
    "SOLAR PV, INVERTER, BATTERY, BOS & FINANCIAL SIZING — COMPLETE AUDIT REPORT",
    "=" * 78,
    f"Building Template          : {tpl_labels.get(selected_tpl, selected_tpl)}",
    f"System Architecture        : {system_mode}",
    f"Stress-Test All Active     : {'YES' if check_all_active_peak else 'NO'} (Target Storage: {storage_hours:.1f} h)",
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
    "3. COMPLETE LIST OF APPLIED FACTORS & ASSUMPTIONS",
    "-" * 52,
    f"- Design Safety Margin         : {safety_margin:.2f}x",
    f"- Peak Sun Hours (PSH)         : {psh:.2f} h/day",
    f"- Diversity Factor (DF)        : {diversity:.2f}",
    f"- Power Factor (cos phi)       : {pf:.2f}",
    f"- Performance Ratio (PR)       : {pr * 100:.2f}% "
    f"[Inv_Eff={inv_eff:.2f}, Soiling={soiling:.2f}, Temp={temp_factor:.2f}, Cloud={cloud_factor:.2f}, Wiring={wiring_factor:.2f}]",
    f"- Site Ambient Temp Min / Max  : {t_amb_min:.1f} C / {t_amb_max:.1f} C (Cell Temp Rise = +{cell_temp_rise:.1f} C -> T_cell_max = {_t_cell_max:.1f} C)",
    f"- Panel Temp Coeffs            : Beta_Voc = {beta_voc:.2f}%/C, Beta_Vmp = {beta_vmp:.2f}%/C",
    f"- Roof Spacing Factor (1/GCR)  : {area_factor:.2f}x ({mount_type})",
    f"- Max 3P Single-Phase Share    : {max_phase_share_pct:.1f}%",
    f"- Battery Parameters           : DoD = {dod * 100:.0f}%, Round-Trip Eff = {batt_eff * 100:.0f}%, "
    f"Autonomy = {autonomy_days:.3f} days ({storage_hours:.1f} h), Max C-Rate = {max_c_rate:.2f}C, V_nom = {batt_voltage:g}V",
    f"- Day / Night Optimization     : Night Load Share = {night_load_share_pct:.1f}%, "
    f"Max Grid Assist Power = {grid_assist_kw:.2f} kW, Grid Assist Duration = {grid_assist_hours:.1f} h/day",
    f"- Max Voltage Drop Limits      : DC String = {dc_max_vd_pct:.1f}% ({dc_len_m:.1f}m), "
    f"Battery DC = {batt_max_vd_pct:.1f}% ({batt_len_m:.1f}m), AC Feeder = {ac_max_vd_pct:.1f}% ({ac_len_m:.1f}m, {ac_conductor})",
    f"- Financial & Degradation Rates: Self-Cons = {self_consumption_pct:.0f}%, Degradation = {degradation_pct:.2f}%/yr, "
    f"Tariff Esc = {tariff_escalation_pct:.1f}%/yr, Discount = {discount_rate_pct:.1f}%/yr, Horizon = {int(project_years)} yrs",
    "",
    "4. ALL SIZING FORMULAS & STEP-BY-STEP RESULTS",
    "-" * 52,
    "[A] Energy Demand & Bill Cross-Check:",
    "    Formula: E_load = sum(Qty * Power_W * Hours_Day) / 1000",
    "    Formula: E_design = max(E_load, Monthly_Bill_kWh / 30)  [if Bill Cross-Check ON]",
    f"    Result : E_load = {load_daily_kwh:.2f} kWh/day | E_design = {design_daily_kwh:.2f} kWh/day",
    "",
    "[B] PV Array, Panel Count & Roof Area:",
    "    Formula: PR = Inv_Eff * Soiling * Temp_Factor * Cloud_Factor * Wiring_Factor",
    "    Formula: P_pv_req (kWp) = [E_design / (PSH * PR)] * Safety_Margin",
    "    Formula: N_panels_req = ceil((P_pv_req * 1000) / P_panel_Wp)",
    "    Formula: Area_net = N_installed * (Length_m * Width_m) ; Area_roof = Area_net * Area_Factor",
    f"    Result : Required = {pv_kwp:.2f} kWp ({req_panels} panels) | Installed = {installed_pv_kwp:.2f} kWp ({installed_panels} x {panel_watt:.0f} Wp)",
    f"    Result : Net Area = {net_area_m2:.1f} m2 | Required Roof Area = {req_roof_m2:.1f} m2 | Daytime Gen = {_pv_gen_day_report:.2f} kWh/day",
    "",
    "[C] Temperature-Corrected String Voltage & MPPT Window:",
    "    Formula: Voc_cold = Voc_STC * [1 + (Beta_Voc / 100) * (T_amb_min - 25)]",
    "    Formula: Vmp_hot  = Vmp_STC * [1 + (Beta_Vmp / 100) * (T_amb_max + Cell_Rise - 25)]",
    "    Formula: N_min = ceil(MPPT_Vmin / Vmp_hot) ; N_max = floor(min(Inv_Vdc_max, MPPT_Vmax) / Voc_cold)",
    f"    Result : Voc@{t_amb_min:g} C = {v_bounds['voc_cold']:.1f}V | Vmp@{_t_cell_max:g} C = {v_bounds['vmp_hot']:.1f}V | "
    f"Valid String Window = {v_bounds['n_min_vmp']}..{v_bounds['n_max_voc']} panels ({total_strings} strings x {panels_per_string} panels)",
    "",
    "[D] Peak Load, Surge, 3-Phase Unbalance & Inverter Rating:",
    "    Formula: P_running = sum(Qty * Power_W) / 1000 ; P_div = P_running * Diversity",
    "    Formula: P_surge = P_div + max(Power_W * max(Surge - 1, 0)) / 1000",
    "    Formula: P_inv_3P_unbal = max(P_total_3P, P_max_single_phase / Max_Phase_Share)",
    "    Formula: S_inv_min (kVA) = max(P_div / PF, P_surge / 2, P_inv_3P_unbal / PF) * Safety_Margin",
    f"    Result : Running = {_all_run_kw_report:.2f} kW | Diversified = {effective_kw:.2f} kW | Surge Peak = {peak_surge_kw:.2f} kW",
    f"    Result : Unbalanced 3P Req = {max_req_3p_inv_kw:.2f} kW | Min Inverter = {rec_inv_kva:.2f} kVA (DC/AC Ratio = {dc_ac_ratio:.2f})",
    "",
    "[E] Battery Bank, Night Share, Grid Assist & Storage Duration Check:",
    "    Formula: E_batt_energy (kWh) = (E_backup * Autonomy_Days) / (DoD * Batt_Eff * Inv_Eff)",
    "    Formula: E_batt_power (kWh)  = (P_backup / Inv_Eff) / Max_C_Rate",
    "    Formula: E_batt_req = max(E_batt_energy, E_batt_power) ; N_modules = ceil(E_batt_req / Module_kWh)",
    "    Formula: P_night_div = P_div_all_active * (Night_Load_Share_Pct / 100)",
    "    Formula: E_usable = E_installed * DoD * Batt_Eff ; Hours_Covered = E_usable / P_night_div",
    "    Formula: E_grid_assist_day = min(E_design, Grid_Assist_kW * Grid_Assist_Hours)",
    "    Formula: E_pv_day_target = max(0, E_design - E_grid_assist_day)",
    f"    Result : Backup Load = {backup_daily_kwh:.2f} kWh/day | Installed = {_inst_kwh_report:.2f} kWh ({_packs_report} x {pack_kwh:.2f} kWh)",
    f"    Result : Usable = {_usable_kwh_report:.2f} kWh | Night Load = {_night_div_kw_report:.2f} kW for {storage_hours:.1f}h -> "
    f"Needs {_req_kwh_target_hrs:.2f} kWh (Covers ~{_cov_hrs_report:.1f}h)",
    f"    Result : Grid Assist = {_grid_assist_kwh_report:.2f} kWh/day | PV Daily Target = {_pv_needed_day_report:.2f} kWh/day "
    f"(Est. PV Gen = {_pv_gen_day_report:.2f} kWh/day)",
    "",
    "[F] Cable Sizing, Voltage Drop & Protection (NEC/IEC Rules):",
    "    Formula: %VD_DC = (2 * L * I * rho / S_mm2) / V_sys * 100  [1-Phase AC uses 2*L, 3-Phase AC uses sqrt(3)*L]",
    "    Formula: PV String Fuse >= 1.56 * Isc_cold ; DC/AC Breaker >= 1.25 * I_continuous",
    "",
    "[G] CAPEX, Annual Savings & Payback:",
    "    Formula: Gen_year(t) = Installed_kWp * PSH * 365 * PR * (1 - Degradation)^(t - 1)",
    "    Formula: Simple_Payback = Total_CAPEX / Year1_Annual_Savings",
    f"    Result : CAPEX = {currency}{fin['total_capex']:,.0f} | Year-1 Gen = {fin['annual_gen_y1_kwh']:,.0f} kWh | "
    f"Year-1 Savings = {currency}{fin['annual_savings_y1']:,.0f}/yr | Simple Payback = {sp_str}",
]
calc_report_text = "\n".join(calc_report_lines)

with st.expander("View Complete Calculation Report & All Formulas (English)", expanded=False):
    st.code(calc_report_text, language="text")

st.download_button(
    label="Download Complete Calculation Report (.txt)",
    data=calc_report_text.encode("utf-8"),
    file_name="complete_engineering_calculation_report.txt",
    mime="text/plain",
)
