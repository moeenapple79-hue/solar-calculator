"""
Bilingual (English / Persian) Visual Engineering Charts for Streamlit & Excel Reports.

Exports:
- MATPLOTLIB_AVAILABLE
- build_24h_energy_flow_chart
- build_phase_balance_chart
- build_scenario_comparison_chart
- build_energy_share_donut_chart
- build_ups_scenario_chart
"""

from __future__ import annotations

from io import BytesIO
import math
import numpy as np
import pandas as pd

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    MATPLOTLIB_AVAILABLE = True
except Exception:
    MATPLOTLIB_AVAILABLE = False

try:
    from i18n import pick_mpl_font, shape_fa_for_mpl
except Exception:
    def pick_mpl_font(lang: str = "en") -> str:
        return "DejaVu Sans"

    def shape_fa_for_mpl(text: str, lang: str = "en") -> str:
        return str(text)


# Professional color palette
NAVY = "#1B365D"
TEAL = "#0E7490"
BLUE = "#2563EB"
AMBER = "#F59E0B"
GREEN = "#10B981"
RED = "#DC2626"
SLATE = "#64748B"
LIGHT_GRID = "#E2E8F0"


def _fa(text: str, lang: str) -> str:
    return shape_fa_for_mpl(text, lang) if lang == "fa" else str(text)


def _setup_axes_style(ax, lang: str = "en") -> None:
    font_name = pick_mpl_font(lang)
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = [font_name, "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    ax.set_facecolor("#FFFFFF")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.grid(axis="y", color=LIGHT_GRID, linestyle="--", linewidth=0.7)
    ax.set_axisbelow(True)
    ax.tick_params(colors="#1E293B", labelsize=8.2)


def _fig_to_png(fig) -> bytes:
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=150, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def _short_scenario_label(name: str, lang: str = "en") -> str:
    s = str(name)
    if lang == "fa":
        if s.startswith("Scenario A"):
            return _fa("سناریو A\n(بهینه)", "fa")
        if s.startswith("Scenario B"):
            return _fa("سناریو B\n(تمام بار DOL)", "fa")
        if s.startswith("Scenario C"):
            return _fa("سناریو C\n(سافت‌استارتر)", "fa")
        if s.startswith("Company Proposal"):
            return _fa("پیشنهاد شرکت\n(دستی)", "fa")
        if s.startswith("UPS-1"):
            return _fa("UPS-1\n(اقتصادی)", "fa")
        if s.startswith("UPS-2"):
            return _fa("UPS-2\n(آسایش)", "fa")
        if s.startswith("UPS-3"):
            return _fa("UPS-3\n(تمام بار DOL)", "fa")
        if s.startswith("UPS-4"):
            return _fa("UPS-4\n(سافت‌استارتر)", "fa")
        return _fa(s[:22], "fa")
    # English compact labels
    if ":" in s:
        head, tail = s.split(":", 1)
        tail = tail.strip()
        if len(tail) > 18:
            tail = tail[:17] + "…"
        return f"{head.strip()}\n({tail})"
    return s[:22]


def _model_24h_load_profile(active_df: pd.DataFrame) -> np.ndarray:
    """Distribute active loads across 24 hours based on Usage Window."""
    hourly = np.zeros(24, dtype=float)
    if active_df is None or active_df.empty:
        return hourly

    # Normalized 24-hour shape weights per usage window
    weights = {
        "Day Only (PV)": np.array([0, 0, 0, 0, 0, 0, 0.2, 0.6, 1.0, 1.2, 1.3, 1.4, 1.4, 1.3, 1.2, 1.0, 0.6, 0.2, 0, 0, 0, 0, 0, 0], dtype=float),
        "Mixed (Day + Evening)": np.array([0.1, 0.1, 0.1, 0.1, 0.1, 0.1, 0.4, 0.6, 0.8, 0.9, 1.0, 1.0, 1.1, 1.1, 1.0, 1.0, 1.1, 1.2, 1.4, 1.5, 1.4, 1.2, 0.8, 0.3], dtype=float),
        "Evening (18-24)": np.array([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0.3, 1.2, 1.6, 1.8, 1.6, 1.2, 0.6], dtype=float),
        "Overnight (18-06)": np.array([1.0, 1.0, 1.0, 1.0, 1.0, 0.8, 0.2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0.2, 0.9, 1.1, 1.1, 1.1, 1.0, 1.0], dtype=float),
        "24h Base (Day + Night)": np.ones(24, dtype=float),
    }
    for k in weights:
        s = weights[k].sum()
        if s > 0:
            weights[k] = weights[k] / s

    for _, row in active_df.iterrows():
        qty = float(row.get("Qty", 1.0))
        p_w = float(row.get("Power (W)", 0.0))
        hrs = float(row.get("Hours/Day", 0.0))
        kwh = (qty * p_w * hrs) / 1000.0
        if kwh <= 0:
            continue
        win = str(row.get("Usage Window", "Mixed (Day + Evening)"))
        w = weights.get(win, weights["Mixed (Day + Evening)"])
        hourly += kwh * w
    return hourly


def build_24h_energy_flow_chart(
    active_df: pd.DataFrame,
    pv_daily_gen_kwh: float,
    req_batt_kwh: float,
    dod: float = 0.85,
    batt_eff: float = 0.95,
    inv_eff: float = 0.94,
    system_mode: str = "Hybrid (Backup Critical Loads)",
    lang: str = "en",
) -> bytes:
    """24-hour modeled PV generation, building load, and battery SOC curve."""
    if not MATPLOTLIB_AVAILABLE:
        return b""

    hours = np.arange(24)
    load_kw = _model_24h_load_profile(active_df)

    # Bell-shaped daytime solar generation (06:00 to 18:00)
    is_no_pv = (system_mode == "Backup Only / UPS (No PV)") or (pv_daily_gen_kwh <= 0)
    if is_no_pv:
        pv_kw = np.zeros(24, dtype=float)
    else:
        raw_sun = np.array([max(0.0, math.sin(math.pi * (h - 6.0) / 12.0)) if 6 <= h <= 18 else 0.0 for h in hours])
        sun_sum = raw_sun.sum()
        pv_kw = (raw_sun / sun_sum) * pv_daily_gen_kwh if sun_sum > 0 else np.zeros(24)

    # Simulate Battery SOC (%) across 24h
    has_batt = (system_mode != "On-Grid (No Battery)") and (req_batt_kwh > 0)
    soc_pct = np.zeros(24, dtype=float)
    if has_batt:
        min_soc = max(5.0, (1.0 - dod) * 100.0)
        soc = 60.0 if not is_no_pv else 100.0
        for h in range(24):
            net = pv_kw[h] - load_kw[h]
            if net >= 0:
                soc = min(100.0, soc + (net * batt_eff / req_batt_kwh) * 100.0)
            else:
                if is_no_pv:
                    # Grid-charged UPS stays near 100% except illustrative 2h evening outage at 19-20
                    if h in (19, 20):
                        soc = max(min_soc, soc - ((-net) / max(0.5, batt_eff * inv_eff) / req_batt_kwh) * 100.0)
                    else:
                        soc = min(100.0, soc + 15.0)
                else:
                    soc = max(min_soc, soc - ((-net) / max(0.5, batt_eff * inv_eff) / req_batt_kwh) * 100.0)
            soc_pct[h] = soc

    fig, ax1 = plt.subplots(figsize=(7.6, 3.8), dpi=150)
    fig.patch.set_facecolor("#FFFFFF")
    _setup_axes_style(ax1, lang)

    lbl_load = _fa("مصرف ساختمان (kW)", lang) if lang == "fa" else "Building Load (kW)"
    lbl_pv = _fa("تولید خورشیدی (kW)", lang) if lang == "fa" else "Solar PV Gen (kW)"
    lbl_soc = _fa("شارژ باتری SOC (%)", lang) if lang == "fa" else "Battery SOC (%)"

    ax1.bar(hours, load_kw, width=0.68, color=BLUE, alpha=0.82, label=lbl_load)
    if not is_no_pv:
        ax1.plot(hours, pv_kw, color=AMBER, linewidth=2.3, marker="o", markersize=3.5, label=lbl_pv)
        ax1.fill_between(hours, pv_kw, color=AMBER, alpha=0.18)

    ax1.set_xticks(range(0, 24, 2))
    ax1.set_xticklabels([f"{h:02d}:00" for h in range(0, 24, 2)], fontsize=7.6)
    ax1.set_xlabel(_fa("ساعت شبانه‌روز", lang) if lang == "fa" else "Hour of Day", fontsize=8.5, fontweight="bold", color="#1E293B")
    ax1.set_ylabel(_fa("توان ساعتی (kW)", lang) if lang == "fa" else "Hourly Power (kW)", fontsize=8.5, fontweight="bold", color="#1E293B")

    handles, labels = ax1.get_legend_handles_labels()
    if has_batt:
        ax2 = ax1.twinx()
        ax2.spines["top"].set_visible(False)
        ax2.spines["right"].set_color("#CBD5E1")
        ax2.plot(hours, soc_pct, color=GREEN, linestyle="--", linewidth=2.0, label=lbl_soc)
        ax2.set_ylim(0, 112)
        ax2.set_ylabel(_fa("شارژ باتری (%)", lang) if lang == "fa" else "Battery SOC (%)", fontsize=8.5, fontweight="bold", color=GREEN)
        ax2.tick_params(axis="y", colors=GREEN, labelsize=8.0)
        h2, l2 = ax2.get_legend_handles_labels()
        handles += h2
        labels += l2

    title_txt = (
        _fa("شبیه‌سازی ۲۴ ساعته تولید خورشیدی، بار مصرفی و شارژ باتری", lang)
        if lang == "fa"
        else "24-Hour Modeled PV Generation, Building Load & Battery SOC"
    )
    ax1.set_title(title_txt, fontsize=10.0, fontweight="bold", color=NAVY, pad=10)
    ax1.legend(handles, labels, loc="upper center", bbox_to_anchor=(0.5, -0.18), ncol=3, frameon=False, fontsize=8.0)
    fig.tight_layout()
    return _fig_to_png(fig)


def build_phase_balance_chart(
    phase_df: pd.DataFrame,
    pf: float = 0.90,
    proposed_inv_kw: float = 0.0,
    phase_share_ratio: float = 0.50,
    lang: str = "en",
) -> bytes:
    """Horizontal clustered bar chart showing per-phase continuous load vs peak w/ surge."""
    if not MATPLOTLIB_AVAILABLE or phase_df is None or phase_df.empty:
        return b""

    labels_y = [
        f"{str(r.get('Meter', ''))[:20]} [{r.get('Phase', '')}]"
        for _, r in phase_df.iterrows()
    ]
    cont_kw = pd.to_numeric(phase_df.get("Load (kW)", 0.0), errors="coerce").fillna(0.0).values
    surge_kw = pd.to_numeric(phase_df.get("Peak w/ Surge (kW)", 0.0), errors="coerce").fillna(0.0).values

    y = np.arange(len(labels_y))
    h = 0.36
    fig_h = max(3.6, 0.52 * len(labels_y) + 1.4)
    fig, ax = plt.subplots(figsize=(7.6, fig_h), dpi=150)
    fig.patch.set_facecolor("#FFFFFF")
    _setup_axes_style(ax, lang)
    ax.grid(axis="x", color=LIGHT_GRID, linestyle="--", linewidth=0.7)
    ax.grid(axis="y", visible=False)

    lbl_cont = _fa("بار پیوسته هم‌زمان (kW)", lang) if lang == "fa" else "Continuous Load (kW)"
    lbl_surge = _fa("پیک با جریان هجومی (kW)", lang) if lang == "fa" else "Peak w/ Surge (kW)"

    ax.barh(y - h / 2, cont_kw, height=h, color=NAVY, label=lbl_cont)
    ax.barh(y + h / 2, surge_kw, height=h, color=AMBER, alpha=0.88, label=lbl_surge)

    if proposed_inv_kw > 0:
        ph_cap = proposed_inv_kw * phase_share_ratio
        lbl_cap = (
            _fa(f"سقف مجاز هر فاز ({ph_cap:.1f} kW)", lang)
            if lang == "fa"
            else f"Per-Phase Inv. Cap ({ph_cap:.1f} kW)"
        )
        ax.axvline(ph_cap, color=RED, linestyle="--", linewidth=1.4, label=lbl_cap)

    ax.set_yticks(y)
    ax.set_yticklabels(labels_y, fontsize=7.6)
    ax.invert_yaxis()
    ax.set_xlabel(_fa("توان روی هر فاز (kW)", lang) if lang == "fa" else "Per-Phase Power (kW)", fontsize=8.5, fontweight="bold", color="#1E293B")
    ax.set_title(
        _fa("توزیع بار و تعادل فازهای کنتورها (R / S / T)", lang)
        if lang == "fa"
        else "Meter & 3-Phase Load Allocation (Continuous vs. Surge)",
        fontsize=10.0,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.15), ncol=3, frameon=False, fontsize=7.8)
    fig.tight_layout()
    return _fig_to_png(fig)


def build_scenario_comparison_chart(
    scenario_results: list[dict],
    lang: str = "en",
) -> bytes:
    """Clustered column chart comparing Inverter (kW), PV Array (kWp), and Battery (kWh) across scenarios."""
    if not MATPLOTLIB_AVAILABLE or not scenario_results:
        return b""

    names = [_short_scenario_label(r.get("name", ""), lang) for r in scenario_results]
    invs = [float(r.get("proposed_inv_kw", 0.0)) for r in scenario_results]
    pvs = [float(r.get("installed_pv_kwp", 0.0)) for r in scenario_results]
    batts = [float(r.get("req_batt_kwh", 0.0)) for r in scenario_results]

    x = np.arange(len(names))
    w = 0.25
    fig, ax = plt.subplots(figsize=(7.6, 3.8), dpi=150)
    fig.patch.set_facecolor("#FFFFFF")
    _setup_axes_style(ax, lang)

    lbl_inv = _fa("اینورتر (kW)", lang) if lang == "fa" else "Inverter (kW)"
    lbl_pv = _fa("پنل خورشیدی (kWp)", lang) if lang == "fa" else "PV Array (kWp)"
    lbl_batt = _fa("بانک باتری (kWh)", lang) if lang == "fa" else "Battery (kWh)"

    b1 = ax.bar(x - w, invs, width=w, color=NAVY, label=lbl_inv)
    b2 = ax.bar(x, pvs, width=w, color=AMBER, label=lbl_pv)
    b3 = ax.bar(x + w, batts, width=w, color=TEAL, label=lbl_batt)

    max_v = max(invs + pvs + batts + [10.0])
    for bars in (b1, b2, b3):
        for bar in bars:
            val = bar.get_height()
            if val > 0:
                ax.text(
                    bar.get_x() + bar.get_width() / 2.0,
                    val + max_v * 0.018,
                    f"{val:.1f}" if val % 1 else f"{val:.0f}",
                    ha="center",
                    va="bottom",
                    fontsize=7.3,
                    fontweight="bold",
                    color="#1E293B",
                )

    ax.set_xticks(x)
    ax.set_xticklabels(names, fontsize=8.0)
    ax.set_ylim(0, max_v * 1.18)
    ax.set_ylabel(_fa("ظرفیت (kW / kWp / kWh)", lang) if lang == "fa" else "Capacity (kW / kWp / kWh)", fontsize=8.5, fontweight="bold", color="#1E293B")
    ax.set_title(
        _fa("مقایسه سناریوهای خورشیدی + باتری و پیشنهاد شرکت", lang)
        if lang == "fa"
        else "Solar + Battery Scenarios & Company Proposal Comparison",
        fontsize=10.0,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.18), ncol=3, frameon=False, fontsize=8.0)
    fig.tight_layout()
    return _fig_to_png(fig)


def build_energy_share_donut_chart(
    active_df: pd.DataFrame,
    energy_split: dict,
    lang: str = "en",
) -> bytes:
    """Two-panel donut chart: (Left) Time-of-Day Energy Split, (Right) Top Category Energy Share."""
    if not MATPLOTLIB_AVAILABLE:
        return b""

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.6, 3.6), dpi=150)
    fig.patch.set_facecolor("#FFFFFF")
    font_name = pick_mpl_font(lang)
    plt.rcParams["font.family"] = "sans-serif"
    plt.rcParams["font.sans-serif"] = [font_name, "DejaVu Sans"]

    # Panel 1: Time of Day Split
    day_e = max(0.0, float(energy_split.get("total_day_kwh", 0.0)))
    eve_e = max(0.0, float(energy_split.get("total_evening_kwh", 0.0)))
    late_e = max(0.0, float(energy_split.get("total_late_night_kwh", 0.0)))
    tod_vals = [day_e, eve_e, late_e]
    tod_labels = (
        [_fa("روز (PV)", lang), _fa("عصر (18-24)", lang), _fa("بامداد (00-06)", lang)]
        if lang == "fa"
        else ["Daytime (PV)", "Evening (18-24)", "Late Night (00-06)"]
    )
    tod_colors = [AMBER, BLUE, NAVY]
    if sum(tod_vals) > 0:
        nz = [(v, l, c) for v, l, c in zip(tod_vals, tod_labels, tod_colors) if v > 0.01]
        ax1.pie(
            [x[0] for x in nz],
            labels=[f"{x[1]}\n({x[0]:.1f} kWh)" for x in nz],
            colors=[x[2] for x in nz],
            autopct="%1.0f%%",
            startangle=120,
            pctdistance=0.75,
            wedgeprops=dict(width=0.44, edgecolor="white"),
            textprops=dict(fontsize=7.6, color="#1E293B"),
        )
    ax1.set_title(
        _fa("سهم انرژی بر اساس زمان شبانه‌روز", lang) if lang == "fa" else "Daily Energy by Time-of-Day",
        fontsize=9.3,
        fontweight="bold",
        color=NAVY,
    )

    # Panel 2: Category Share
    cat_map: dict[str, float] = {}
    if active_df is not None and not active_df.empty:
        for _, r in active_df.iterrows():
            kwh = (float(r.get("Qty", 1.0)) * float(r.get("Power (W)", 0.0)) * float(r.get("Hours/Day", 0.0))) / 1000.0
            if kwh > 0:
                cat = str(r.get("Category", "Other")).strip() or "Other"
                cat_map[cat] = cat_map.get(cat, 0.0) + kwh

    if cat_map:
        sorted_cats = sorted(cat_map.items(), key=lambda kv: kv[1], reverse=True)
        top_cats = sorted_cats[:5]
        if len(sorted_cats) > 5:
            other_sum = sum(v for _, v in sorted_cats[5:])
            top_cats.append(("Other", other_sum))
        cat_palette = [NAVY, TEAL, BLUE, AMBER, GREEN, SLATE]
        try:
            from i18n import opt_label
        except Exception:
            def opt_label(v, l): return v
        c_labels = [_fa(opt_label(k, lang), lang) if lang == "fa" else k for k, _ in top_cats]
        c_vals = [v for _, v in top_cats]
        ax2.pie(
            c_vals,
            labels=[f"{l}\n({v:.1f})" for l, v in zip(c_labels, c_vals)],
            colors=cat_palette[: len(c_vals)],
            autopct="%1.0f%%",
            startangle=120,
            pctdistance=0.75,
            wedgeprops=dict(width=0.44, edgecolor="white"),
            textprops=dict(fontsize=7.4, color="#1E293B"),
        )
    ax2.set_title(
        _fa("سهم مصرف روزانه به تفکیک بخش‌ها", lang) if lang == "fa" else "Daily Energy by Category (kWh)",
        fontsize=9.3,
        fontweight="bold",
        color=NAVY,
    )

    fig.tight_layout()
    return _fig_to_png(fig)


def build_ups_scenario_chart(
    ups_results: list[dict],
    lang: str = "en",
) -> bytes:
    """Clustered column chart comparing Inverter (kW) & Battery (kWh) for UPS-Only (No PV) scenarios."""
    if not MATPLOTLIB_AVAILABLE or not ups_results:
        return b""

    names = [_short_scenario_label(r.get("name", ""), lang) for r in ups_results]
    invs = [float(r.get("proposed_inv_kw", 0.0)) for r in ups_results]
    batts = [float(r.get("req_batt_kwh", 0.0)) for r in ups_results]

    x = np.arange(len(names))
    w = 0.34
    fig, ax = plt.subplots(figsize=(7.6, 3.8), dpi=150)
    fig.patch.set_facecolor("#FFFFFF")
    _setup_axes_style(ax, lang)

    lbl_inv = _fa("اینورتر UPS (kW)", lang) if lang == "fa" else "UPS Inverter (kW)"
    lbl_batt = _fa("بانک باتری (kWh)", lang) if lang == "fa" else "Battery Bank (kWh)"

    b1 = ax.bar(x - w / 2, invs, width=w, color=NAVY, label=lbl_inv)
    b2 = ax.bar(x + w / 2, batts, width=w, color=TEAL, label=lbl_batt)

    max_v = max(invs + batts + [10.0])
    for bars in (b1, b2):
        for bar in bars:
            val = bar.get_height()
            if val > 0:
                ax.text(
                    bar.get_x() + bar.get_width() / 2.0,
                    val + max_v * 0.018,
                    f"{val:.1f}" if val % 1 else f"{val:.0f}",
                    ha="center",
                    va="bottom",
                    fontsize=7.5,
                    fontweight="bold",
                    color="#1E293B",
                )

    ax.set_xticks(x)
    ax.set_xticklabels(names, fontsize=8.0)
    ax.set_ylim(0, max_v * 1.18)
    ax.set_ylabel(_fa("ظرفیت (kW / kWh)", lang) if lang == "fa" else "Capacity (kW / kWh)", fontsize=8.5, fontweight="bold", color="#1E293B")
    ax.set_title(
        _fa("مقایسه سناریوهای مستقل UPS (بدون پنل خورشیدی)", lang)
        if lang == "fa"
        else "UPS-Only Scenarios Comparison (Inverter + Battery, No PV)",
        fontsize=10.0,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.18), ncol=2, frameon=False, fontsize=8.0)
    fig.tight_layout()
    return _fig_to_png(fig)
