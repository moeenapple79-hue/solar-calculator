from __future__ import annotations

from io import BytesIO
import math
import pandas as pd

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import numpy as np
    MATPLOTLIB_AVAILABLE = True
except Exception:
    MATPLOTLIB_AVAILABLE = False

NAVY = "#1B365D"
TEAL = "#0E7490"
AMBER = "#F59E0B"
EMERALD = "#10B981"
BLUE = "#2563EB"
ORANGE = "#F97316"
RED = "#DC2626"
SLATE = "#94A3B8"
DARK_TEXT = "#1E293B"
MUTED_TEXT = "#475569"
GRID_COLOR = "#E2E8F0"
BG_COLOR = "#FFFFFF"

CATEGORY_PALETTE = [
    "#1B365D",
    "#0E7490",
    "#2563EB",
    "#F59E0B",
    "#10B981",
    "#F97316",
    "#6366F1",
    "#64748B",
]


def _fig_to_png_bytes(fig, dpi: int = 150) -> bytes:
    buf = BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, bbox_inches="tight", facecolor=BG_COLOR)
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def _style_axes(ax):
    ax.set_facecolor(BG_COLOR)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.tick_params(colors=MUTED_TEXT, labelsize=8.5)
    ax.grid(axis="y", color=GRID_COLOR, linestyle="--", linewidth=0.7, alpha=0.85)
    ax.set_axisbelow(True)


def _hourly_weights_for_window(window: str) -> list[float]:
    """Return 24 non-negative hourly weights summing to 1.0 for each Usage Window."""
    w = [0.0] * 24
    if window == "Day Only (PV)":
        for h, val in [(8, 0.5), (9, 1.0), (10, 1.3), (11, 1.5), (12, 1.6), (13, 1.5), (14, 1.3), (15, 1.0), (16, 0.7), (17, 0.4)]:
            w[h] = val
    elif window == "Evening (18-24)":
        for h, val in [(18, 0.9), (19, 1.2), (20, 1.4), (21, 1.4), (22, 1.1), (23, 0.7)]:
            w[h] = val
    elif window == "Overnight (18-06)":
        for h in list(range(18, 24)) + list(range(0, 6)):
            w[h] = 1.0
    elif window == "24h Base (Day + Night)":
        w = [1.0] * 24
    else:
        day_profile = [(9, 0.7), (10, 0.9), (11, 1.0), (12, 1.1), (13, 1.1), (14, 1.0), (15, 0.9), (16, 0.8), (17, 0.7)]
        eve_profile = [(18, 0.9), (19, 1.2), (20, 1.3), (21, 1.3), (22, 1.0), (23, 0.7)]
        d_sum = sum(v for _, v in day_profile)
        e_sum = sum(v for _, v in eve_profile)
        for h, val in day_profile:
            w[h] = 0.5 * (val / d_sum)
        for h, val in eve_profile:
            w[h] = 0.5 * (val / e_sum)

    total = sum(w)
    if total <= 0:
        return [1.0 / 24.0] * 24
    return [v / total for v in w]


def build_24h_energy_flow_chart(
    active_df: pd.DataFrame,
    pv_daily_gen_kwh: float,
    req_batt_kwh: float,
    dod: float,
    batt_eff: float,
    inv_eff: float,
    system_mode: str,
) -> bytes | None:
    if not MATPLOTLIB_AVAILABLE:
        return None

    hours = np.arange(24)
    load_kw = np.zeros(24, dtype=float)

    if active_df is not None and not active_df.empty:
        for _, row in active_df.iterrows():
            e_kwh = (float(row.get("Qty", 1.0)) * float(row.get("Power (W)", 0.0)) * float(row.get("Hours/Day", 0.0))) / 1000.0
            if e_kwh <= 0:
                continue
            win = str(row.get("Usage Window", "Mixed (Day + Evening)"))
            weights = _hourly_weights_for_window(win)
            load_kw += e_kwh * np.array(weights, dtype=float)

    is_no_pv = system_mode == "Backup Only / UPS (No PV)"
    is_no_batt = system_mode == "On-Grid (No Battery)"

    pv_kw = np.zeros(24, dtype=float)
    if (not is_no_pv) and pv_daily_gen_kwh > 0:
        raw_pv = np.zeros(24, dtype=float)
        for h in range(6, 19):
            raw_pv[h] = max(0.0, math.sin(math.pi * (h - 6.0) / 12.0) ** 1.35)
        s = raw_pv.sum()
        if s > 0:
            pv_kw = raw_pv * (pv_daily_gen_kwh / s)

    min_soc_frac = max(0.05, 1.0 - float(dod))
    eta_ch = math.sqrt(max(0.5, float(batt_eff)))
    eta_dis = math.sqrt(max(0.5, float(batt_eff))) * max(0.5, float(inv_eff))

    direct_pv_kw = np.zeros(24, dtype=float)
    batt_dis_kw = np.zeros(24, dtype=float)
    grid_def_kw = np.zeros(24, dtype=float)
    pv_charge_kw = np.zeros(24, dtype=float)
    soc_pct = np.zeros(24, dtype=float)

    has_batt = (not is_no_batt) and (req_batt_kwh > 0)
    soc_kwh = req_batt_kwh * 0.90 if has_batt else 0.0

    for cycle in range(2):
        for h in range(24):
            l_val = load_kw[h]
            p_val = pv_kw[h]

            if is_no_pv:
                if has_batt and (18 <= h <= 23):
                    avail_ac = max(0.0, (soc_kwh - req_batt_kwh * min_soc_frac) * eta_dis)
                    from_b = min(l_val, avail_ac)
                    soc_kwh -= from_b / eta_dis if eta_dis > 0 else 0.0
                    from_g = max(0.0, l_val - from_b)
                    d_pv, c_pv = 0.0, 0.0
                else:
                    from_b = 0.0
                    from_g = l_val
                    d_pv, c_pv = 0.0, 0.0
                    if has_batt and (6 <= h <= 17):
                        headroom = max(0.0, req_batt_kwh - soc_kwh)
                        charge_step = min(headroom, req_batt_kwh * 0.15)
                        soc_kwh += charge_step
            else:
                d_pv = min(l_val, p_val)
                surplus = max(0.0, p_val - l_val)
                deficit = max(0.0, l_val - p_val)

                if has_batt:
                    headroom = max(0.0, req_batt_kwh - soc_kwh)
                    accepted_pv = min(surplus, headroom / eta_ch if eta_ch > 0 else 0.0)
                    soc_kwh += accepted_pv * eta_ch
                    c_pv = accepted_pv

                    avail_ac = max(0.0, (soc_kwh - req_batt_kwh * min_soc_frac) * eta_dis)
                    from_b = min(deficit, avail_ac)
                    soc_kwh -= from_b / eta_dis if eta_dis > 0 else 0.0
                    from_g = max(0.0, deficit - from_b)
                else:
                    c_pv = 0.0
                    from_b = 0.0
                    from_g = deficit

            if cycle == 1:
                direct_pv_kw[h] = d_pv
                batt_dis_kw[h] = from_b
                grid_def_kw[h] = from_g
                pv_charge_kw[h] = c_pv
                soc_pct[h] = (soc_kwh / req_batt_kwh * 100.0) if has_batt else 0.0

    fig, ax1 = plt.subplots(figsize=(8.6, 4.2), dpi=150)
    _style_axes(ax1)

    bar_w = 0.72
    if not is_no_pv:
        ax1.bar(hours, direct_pv_kw, width=bar_w, color=AMBER, alpha=0.88, label="Direct PV to Load (kW)")
        ax1.bar(
            hours,
            pv_charge_kw,
            bottom=direct_pv_kw,
            width=bar_w,
            color=EMERALD,
            alpha=0.40,
            edgecolor=EMERALD,
            linewidth=0.6,
            label="Surplus PV Charging Battery (kW)",
        )
    if has_batt:
        ax1.bar(
            hours,
            batt_dis_kw,
            bottom=direct_pv_kw,
            width=bar_w,
            color=BLUE,
            alpha=0.85,
            label="Battery Discharge to Load (kW)",
        )
    if grid_def_kw.sum() > 0.01:
        grid_label = "Grid Supply / Outage Margin (kW)" if is_no_pv else "Grid Assist / Deficit (kW)"
        ax1.bar(
            hours,
            grid_def_kw,
            bottom=direct_pv_kw + batt_dis_kw,
            width=bar_w,
            color=SLATE,
            alpha=0.75,
            label=grid_label,
        )

    if not is_no_pv and pv_kw.max() > 0:
        ax1.plot(hours, pv_kw, color="#D97706", linewidth=2.1, marker="o", markersize=3.2, label="PV Generation Curve (kW)")
    ax1.plot(hours, load_kw, color=DARK_TEXT, linewidth=1.8, linestyle="-", label="Modeled Load Profile (kW)")

    ax1.set_xticks(range(0, 24, 2))
    ax1.set_xticklabels([f"{h:02d}:00" for h in range(0, 24, 2)], fontsize=8)
    ax1.set_xlabel("Time of Day (24-Hour Modeled Cycle)", fontsize=9, color=DARK_TEXT, fontweight="bold")
    ax1.set_ylabel("Power (kW)", fontsize=9, color=DARK_TEXT, fontweight="bold")

    y_max = max(float(load_kw.max()) if len(load_kw) else 1.0, float(pv_kw.max()) if len(pv_kw) else 1.0, 1.0)
    ax1.set_ylim(0, y_max * 1.25)

    handles1, labels1 = ax1.get_legend_handles_labels()

    if has_batt:
        ax2 = ax1.twinx()
        ax2.spines["top"].set_visible(False)
        ax2.spines["right"].set_color("#CBD5E1")
        ax2.plot(hours, soc_pct, color=NAVY, linewidth=2.0, linestyle="--", label="Battery SOC (%)")
        ax2.axhline(min_soc_frac * 100.0, color=RED, linewidth=0.9, linestyle=":", alpha=0.7)
        ax2.set_ylabel("Battery State of Charge (%)", fontsize=9, color=NAVY, fontweight="bold")
        ax2.set_ylim(0, 108)
        ax2.tick_params(axis="y", colors=NAVY, labelsize=8.5)
        handles2, labels2 = ax2.get_legend_handles_labels()
        handles1 += handles2
        labels1 += labels2

    title_mode = "UPS / Outage Backup Profile" if is_no_pv else "24-Hour Modeled PV, Load & Battery Flow"
    ax1.set_title(
        f"{title_mode}\n(Illustrative profile derived from PSH, Usage Windows & {req_batt_kwh:.1f} kWh Battery)",
        fontsize=10.5,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax1.legend(
        handles1,
        labels1,
        loc="upper center",
        bbox_to_anchor=(0.5, -0.18),
        ncol=3,
        frameon=False,
        fontsize=7.8,
    )
    fig.tight_layout()
    return _fig_to_png_bytes(fig)


def build_phase_balance_chart(
    phase_df: pd.DataFrame,
    pf: float,
    proposed_inv_kw: float,
    phase_share_ratio: float,
) -> bytes | None:
    if not MATPLOTLIB_AVAILABLE or phase_df is None or phase_df.empty:
        return None

    df = phase_df.copy()
    labels = [f"{r['Meter']} | {r['Phase']}" for _, r in df.iterrows()]
    cont_kw = df["Load (kW)"].astype(float).to_numpy()
    peak_surge_kw = df["Peak w/ Surge (kW)"].astype(float).to_numpy() if "Peak w/ Surge (kW)" in df.columns else cont_kw
    surge_delta_kw = np.maximum(0.0, peak_surge_kw - cont_kw)
    breaker_amps = df["Breaker Limit (A)"].astype(float).to_numpy()
    safe_pf = pf if pf > 0 else 0.90
    breaker_kw = (230.0 * breaker_amps * safe_pf) / 1000.0
    util_pct = df["Breaker Util (%)"].astype(float).to_numpy() if "Breaker Util (%)" in df.columns else np.zeros(len(df))

    n_rows = len(df)
    fig_h = max(3.2, 0.68 * n_rows + 1.6)
    fig, ax = plt.subplots(figsize=(8.6, fig_h), dpi=150)
    _style_axes(ax)
    ax.grid(axis="x", color=GRID_COLOR, linestyle="--", linewidth=0.7, alpha=0.85)
    ax.grid(axis="y", visible=False)

    y_pos = np.arange(n_rows)
    bar_h = 0.52

    ax.barh(y_pos, cont_kw, height=bar_h, color=NAVY, alpha=0.92, label="Continuous Diversified Load (kW)")
    if surge_delta_kw.sum() > 0.01:
        ax.barh(
            y_pos,
            surge_delta_kw,
            left=cont_kw,
            height=bar_h,
            color=ORANGE,
            alpha=0.82,
            label="Motor Starting Surge Delta (kW)",
        )

    for idx in range(n_rows):
        b_lim = breaker_kw[idx]
        ax.plot(
            [b_lim, b_lim],
            [idx - 0.34, idx + 0.34],
            color=RED,
            linewidth=2.2,
            linestyle="-",
            label="Meter Breaker Limit (kW)" if idx == 0 else None,
        )

    if proposed_inv_kw > 0:
        has_3p_rows = any(str(p) in ("R", "S", "T") for p in df["Phase"])
        inv_phase_cap = proposed_inv_kw * phase_share_ratio if has_3p_rows else proposed_inv_kw
        ax.axvline(
            inv_phase_cap,
            color=TEAL,
            linewidth=1.7,
            linestyle="--",
            label=f"Inverter Phase Cap ({inv_phase_cap:.1f} kW)",
        )
        max_x = max(float(peak_surge_kw.max()), float(breaker_kw.max()), inv_phase_cap, 1.0)
    else:
        max_x = max(float(peak_surge_kw.max()), float(breaker_kw.max()), 1.0)

    ax.set_xlim(0, max_x * 1.42)
    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=8.5, color=DARK_TEXT)
    ax.invert_yaxis()
    ax.set_xlabel("Phase Power (kW)", fontsize=9, color=DARK_TEXT, fontweight="bold")

    for idx in range(n_rows):
        total_w = cont_kw[idx] + surge_delta_kw[idx]
        txt = f" {cont_kw[idx]:.2f} kW (Peak {total_w:.2f} | {util_pct[idx]:.0f}% Brk)"
        ax.text(total_w + max_x * 0.015, idx, txt, va="center", ha="left", fontsize=7.8, color=DARK_TEXT)

    ax.set_title(
        "Meter & Phase Load Allocation (Continuous vs. Surge Peak & Limits)",
        fontsize=10.5,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.20),
        ncol=2,
        frameon=False,
        fontsize=8.0,
    )
    fig.tight_layout()
    return _fig_to_png_bytes(fig)


def build_scenario_comparison_chart(scenario_results: list[dict]) -> bytes | None:
    if not MATPLOTLIB_AVAILABLE or not scenario_results:
        return None

    short_labels = []
    inv_vals = []
    pv_vals = []
    batt_vals = []

    for r in scenario_results:
        raw_name = str(r.get("name", "Scenario"))
        if ":" in raw_name:
            p1, p2 = raw_name.split(":", 1)
            short_labels.append(f"{p1.strip()}\n{p2.strip()}")
        else:
            short_labels.append(raw_name)
        inv_vals.append(float(r.get("proposed_inv_kw", 0.0)))
        pv_vals.append(float(r.get("installed_pv_kwp", 0.0)))
        batt_vals.append(float(r.get("req_batt_kwh", 0.0)))

    x = np.arange(len(scenario_results))
    w = 0.25

    fig, ax = plt.subplots(figsize=(8.6, 4.0), dpi=150)
    _style_axes(ax)

    b1 = ax.bar(x - w, inv_vals, width=w, color=NAVY, label="Inverter Rating (kW)")
    b2 = ax.bar(x, pv_vals, width=w, color=AMBER, label="Installed PV Array (kWp)")
    b3 = ax.bar(x + w, batt_vals, width=w, color=TEAL, label="Battery Capacity (kWh)")

    max_v = max(max(inv_vals, default=0.0), max(pv_vals, default=0.0), max(batt_vals, default=0.0), 1.0)
    ax.set_ylim(0, max_v * 1.24)

    for bars, fmt in [(b1, "{:g}"), (b2, "{:.1f}"), (b3, "{:.1f}")]:
        for bar in bars:
            h = bar.get_height()
            label_txt = "0" if h <= 1e-6 else fmt.format(h)
            ax.text(
                bar.get_x() + bar.get_width() / 2.0,
                h + max_v * 0.018,
                label_txt,
                ha="center",
                va="bottom",
                fontsize=7.8,
                fontweight="bold",
                color=DARK_TEXT,
            )

    ax.set_xticks(x)
    ax.set_xticklabels(short_labels, fontsize=8.0, color=DARK_TEXT)
    ax.set_ylabel("Capacity (kW / kWp / kWh)", fontsize=9, color=DARK_TEXT, fontweight="bold")
    ax.set_title(
        "Scenario Comparison: Inverter, PV Array & Battery Sizing",
        fontsize=10.5,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.22),
        ncol=3,
        frameon=False,
        fontsize=8.2,
    )
    fig.tight_layout()
    return _fig_to_png_bytes(fig)


def build_energy_share_donut_chart(
    active_df: pd.DataFrame,
    energy_split: dict,
) -> bytes | None:
    if not MATPLOTLIB_AVAILABLE:
        return None

    cat_totals = {}
    if active_df is not None and not active_df.empty:
        for _, row in active_df.iterrows():
            cat = str(row.get("Category", "Other")).strip() or "Other"
            e = (float(row.get("Qty", 1.0)) * float(row.get("Power (W)", 0.0)) * float(row.get("Hours/Day", 0.0))) / 1000.0
            if e > 0:
                cat_totals[cat] = cat_totals.get(cat, 0.0) + e

    total_cat_kwh = sum(cat_totals.values())
    if total_cat_kwh <= 0:
        return None

    sorted_cats = sorted(cat_totals.items(), key=lambda kv: kv[1], reverse=True)
    cat_labels = []
    cat_values = []
    other_sum = 0.0
    for k, v in sorted_cats:
        if len(sorted_cats) > 5 and (v / total_cat_kwh) < 0.03:
            other_sum += v
        else:
            cat_labels.append(k)
            cat_values.append(v)
    if other_sum > 0:
        cat_labels.append("Other")
        cat_values.append(other_sum)

    tod_raw = [
        ("Daytime (PV Direct)", float(energy_split.get("total_day_kwh", 0.0)), AMBER),
        ("Evening Peak (18-24)", float(energy_split.get("total_evening_kwh", 0.0)), BLUE),
        ("After Midnight (00-06)", float(energy_split.get("total_late_night_kwh", 0.0)), NAVY),
    ]
    tod_items = [(lbl, val, clr) for lbl, val, clr in tod_raw if val > 1e-4]
    total_tod_kwh = sum(v for _, v, _ in tod_items)

    fig, (ax_l, ax_r) = plt.subplots(1, 2, figsize=(8.8, 4.0), dpi=150)
    fig.patch.set_facecolor(BG_COLOR)

    colors_l = [CATEGORY_PALETTE[i % len(CATEGORY_PALETTE)] for i in range(len(cat_values))]
    wedges_l, _ = ax_l.pie(
        cat_values,
        colors=colors_l,
        startangle=140,
        wedgeprops=dict(width=0.40, edgecolor="white", linewidth=1.5),
    )
    ax_l.text(0, 0.06, f"{total_cat_kwh:.1f}", ha="center", va="center", fontsize=13, fontweight="bold", color=NAVY)
    ax_l.text(0, -0.14, "kWh/day", ha="center", va="center", fontsize=8.5, color=MUTED_TEXT)
    ax_l.set_title("Daily Energy by Load Category", fontsize=10, fontweight="bold", color=NAVY, pad=8)
    leg_l = [f"{lbl}: {val:.1f} kWh ({val/total_cat_kwh*100:.0f}%)" for lbl, val in zip(cat_labels, cat_values)]
    ax_l.legend(wedges_l, leg_l, loc="upper center", bbox_to_anchor=(0.5, -0.02), ncol=1, frameon=False, fontsize=7.8)

    if total_tod_kwh > 0:
        tod_labels = [x[0] for x in tod_items]
        tod_vals = [x[1] for x in tod_items]
        tod_colors = [x[2] for x in tod_items]
        wedges_r, _ = ax_r.pie(
            tod_vals,
            colors=tod_colors,
            startangle=140,
            wedgeprops=dict(width=0.40, edgecolor="white", linewidth=1.5),
        )
        ax_r.text(0, 0.06, f"{total_tod_kwh:.1f}", ha="center", va="center", fontsize=13, fontweight="bold", color=NAVY)
        ax_r.text(0, -0.14, "kWh/day", ha="center", va="center", fontsize=8.5, color=MUTED_TEXT)
        ax_r.set_title("Daily Energy by Time Window", fontsize=10, fontweight="bold", color=NAVY, pad=8)
        leg_r = [f"{lbl}: {val:.1f} kWh ({val/total_tod_kwh*100:.0f}%)" for lbl, val in zip(tod_labels, tod_vals)]
        ax_r.legend(wedges_r, leg_r, loc="upper center", bbox_to_anchor=(0.5, -0.02), ncol=1, frameon=False, fontsize=7.8)
    else:
        ax_r.axis("off")

    fig.tight_layout()
    return _fig_to_png_bytes(fig)
def build_ups_scenario_chart(ups_results: list[dict]) -> bytes | None:
    if not MATPLOTLIB_AVAILABLE or not ups_results:
        return None

    short_labels = []
    inv_vals = []
    batt_vals = []

    for r in ups_results:
        raw_name = str(r.get("name", "UPS"))
        if ":" in raw_name:
            p1, p2 = raw_name.split(":", 1)
            short_labels.append(f"{p1.strip()}\n{p2.strip()}")
        else:
            short_labels.append(raw_name)
        inv_vals.append(float(r.get("proposed_inv_kw", 0.0)))
        batt_vals.append(float(r.get("req_batt_kwh", 0.0)))

    x = np.arange(len(ups_results))
    w = 0.34

    fig, ax = plt.subplots(figsize=(8.6, 3.9), dpi=150)
    _style_axes(ax)

    b1 = ax.bar(x - w / 2.0, inv_vals, width=w, color=NAVY, label="Inverter Rating (kW)")
    b2 = ax.bar(x + w / 2.0, batt_vals, width=w, color=BLUE, label="Battery Capacity (kWh)")

    max_v = max(max(inv_vals, default=0.0), max(batt_vals, default=0.0), 1.0)
    ax.set_ylim(0, max_v * 1.24)

    for bars, fmt in [(b1, "{:g}"), (b2, "{:.1f}")]:
        for bar in bars:
            h = bar.get_height()
            label_txt = "0" if h <= 1e-6 else fmt.format(h)
            ax.text(
                bar.get_x() + bar.get_width() / 2.0,
                h + max_v * 0.018,
                label_txt,
                ha="center",
                va="bottom",
                fontsize=8.0,
                fontweight="bold",
                color=DARK_TEXT,
            )

    ax.set_xticks(x)
    ax.set_xticklabels(short_labels, fontsize=8.0, color=DARK_TEXT)
    ax.set_ylabel("Capacity (kW / kWh)", fontsize=9, color=DARK_TEXT, fontweight="bold")
    ax.set_title(
        "UPS-Only Scenarios (No PV, Grid-Charged): Inverter & Battery Sizing",
        fontsize=10.5,
        fontweight="bold",
        color=NAVY,
        pad=10,
    )
    ax.legend(
        loc="upper center",
        bbox_to_anchor=(0.5, -0.22),
        ncol=2,
        frameon=False,
        fontsize=8.2,
    )
    fig.tight_layout()
    return _fig_to_png_bytes(fig)
