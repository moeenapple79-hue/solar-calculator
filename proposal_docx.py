"""
Persian Comparative Multi-Scenario Technical Proposal Generator (.docx)
for Solar PV, Hybrid Inverter & Battery Storage Systems (RAIMAX / Payesh Energy).

Supports three print-calibrated visual themes:
- "color_hatched" (Default): Navy (#1B365D) + Teal (#0E7490) brand palette with soft
  green/amber/red status fills AND diagonal Word hatching patterns (thinDiagStripe /
  thinDiagCross) + high-contrast symbols (✓ / ▲ / ✕) so the exact same file looks
  vibrant on screen AND prints clearly on black-and-white printers.
- "color": Vibrant color palette without diagonal hatching.
- "bw_hatched": High-contrast grayscale + diagonal hatching optimized for laser B&W printing.
"""

from __future__ import annotations

from io import BytesIO
import re
import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


# -------------------- THEME PALETTES --------------------
THEMES = {
    "color_hatched": {
        "primary": "1B365D",       # Navy
        "accent": "0E7490",        # Teal (Company Proposal highlight)
        "accent_soft": "EBF3FA",   # Soft blue column highlight
        "zebra": "F4F7FA",
        "callout_bg": "FEF7E6",
        "callout_border": "D97706",
        "border": "CBD5E1",
        "text_dark": RGBColor(0x1E, 0x29, 0x3B),
        "text_muted": RGBColor(0x47, 0x55, 0x69),
        "text_navy": RGBColor(0x1B, 0x36, 0x5D),
        "text_ok": RGBColor(0x06, 0x5F, 0x46),
        "text_warn": RGBColor(0x92, 0x40, 0x0E),
        "text_err": RGBColor(0x99, 0x1B, 0x1B),
        # Status cells: (val_pattern, pattern_color, fill_hex)
        "shd_ok": ("clear", "auto", "E8F8EE"),
        "shd_warn": ("thinDiagStripe", "D97706", "FEF7E6"),
        "shd_err": ("thinDiagCross", "DC2626", "FDECEC"),
        "use_hatch": True,
        "legend": (
            "راهنمای وضعیت‌ها (رنگی + هاشور مناسب چاپ سیاه‌وسفید):   "
            "سبز ساده: ✓ پاسخگو با حاشیه مطمئن   |   "
            "نارنجی با هاشور مورب (///): ▲ مدیریت‌شده / نزدیک سقف   |   "
            "قرمز با هاشور متقاطع (XXX): ✕ اضافه‌بار (قطع می‌شود)"
        ),
    },
    "color": {
        "primary": "1B365D",
        "accent": "0E7490",
        "accent_soft": "EBF3FA",
        "zebra": "F4F7FA",
        "callout_bg": "FEF7E6",
        "callout_border": "D97706",
        "border": "CBD5E1",
        "text_dark": RGBColor(0x1E, 0x29, 0x3B),
        "text_muted": RGBColor(0x47, 0x55, 0x69),
        "text_navy": RGBColor(0x1B, 0x36, 0x5D),
        "text_ok": RGBColor(0x06, 0x5F, 0x46),
        "text_warn": RGBColor(0x92, 0x40, 0x0E),
        "text_err": RGBColor(0x99, 0x1B, 0x1B),
        "shd_ok": ("clear", "auto", "E8F8EE"),
        "shd_warn": ("clear", "auto", "FEF7E6"),
        "shd_err": ("clear", "auto", "FDECEC"),
        "use_hatch": False,
        "legend": (
            "راهنمای رنگ‌بندی:   "
            "سبز: ✓ پاسخگو با حاشیه مطمئن   |   "
            "زرد/نارنجی: ▲ مدیریت‌شده / لبِ مرز   |   "
            "قرمز: ✕ اضافه‌بار (قطع می‌شود)"
        ),
    },
    "bw_hatched": {
        "primary": "1B365D",
        "accent": "334155",
        "accent_soft": "EEF2F6",
        "zebra": "F4F6F8",
        "callout_bg": "F8FAFC",
        "callout_border": "475569",
        "border": "94A3B8",
        "text_dark": RGBColor(0x11, 0x18, 0x27),
        "text_muted": RGBColor(0x47, 0x55, 0x69),
        "text_navy": RGBColor(0x11, 0x18, 0x27),
        "text_ok": RGBColor(0x11, 0x18, 0x27),
        "text_warn": RGBColor(0x1E, 0x29, 0x3B),
        "text_err": RGBColor(0x11, 0x18, 0x27),
        "shd_ok": ("clear", "auto", "FFFFFF"),
        "shd_warn": ("thinDiagStripe", "94A3B8", "FFFFFF"),
        "shd_err": ("thinDiagCross", "475569", "E2E8F0"),
        "use_hatch": True,
        "legend": (
            "راهنمای جدول (مناسب چاپ سیاه‌وسفید):   "
            "سفید ساده: ✓ پاسخگو بدون محدودیت   |   "
            "هاشور مورب (///): ▲ نیازمند مدیریت بار / نزدیک سقف   |   "
            "هاشور متقاطع تیره (XXX): ✕ اضافه‌بار (قطع می‌شود)"
        ),
    },
}


# -------------------- LOW-LEVEL OOXML RTL & STYLING HELPERS --------------------
def _set_cell_shd(cell, fill_hex: str, val: str = "clear", pattern_color: str = "auto") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="{val}" w:color="{pattern_color}" w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top=80, bottom=80, left=110, right=110) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f"</w:tcMar>"
    )
    tcPr.append(tcMar)


def _set_table_borders(table, border_color: str = "CBD5E1", sz: str = "4") -> None:
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{border_color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _set_table_rtl(table) -> None:
    tblPr = table._tbl.tblPr
    if tblPr.find(qn("w:bidiVisual")) is None:
        tblPr.append(OxmlElement("w:bidiVisual"))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER


def _set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def _set_row_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def _set_para_rtl(para, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=2, space_after=4, line_spacing=1.18) -> None:
    pPr = para._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        pPr.append(OxmlElement("w:bidi"))
    para.alignment = align
    pf = para.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing


def _add_run(
    para,
    text: str,
    font_name: str = "Tahoma",
    size_pt: float = 9.0,
    bold: bool = False,
    color: RGBColor | None = None,
    rtl: bool = True,
):
    run = para.add_run(str(text))
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    if rtl:
        if rPr.find(qn("w:rtl")) is None:
            rPr.append(OxmlElement("w:rtl"))
    return run


def _write_cell(
    cell,
    text: str,
    font_name: str,
    size_pt: float = 8.2,
    bold: bool = False,
    color: RGBColor | None = None,
    align=WD_ALIGN_PARAGRAPH.CENTER,
    rtl: bool = True,
    fill_hex: str | None = None,
    shd_val: str = "clear",
    pattern_color: str = "auto",
) -> None:
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(cell, top=65, bottom=65, left=85, right=85)
    if fill_hex is not None:
        _set_cell_shd(cell, fill_hex, val=shd_val, pattern_color=pattern_color)
    lines = str(text).split("\n")
    for idx, ln in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        _set_para_rtl(p, align=align, space_before=1, space_after=1, line_spacing=1.12)
        _add_run(p, ln, font_name=font_name, size_pt=size_pt, bold=bold, color=color, rtl=rtl)


def _add_section_heading(doc: Document, title: str, font_name: str, theme: dict) -> None:
    p = doc.add_paragraph()
    _set_para_rtl(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=9, space_after=4, line_spacing=1.15)
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="10" w:space="2" w:color="{theme["primary"]}"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)
    _add_run(p, title, font_name=font_name, size_pt=10.5, bold=True, color=theme["text_navy"], rtl=True)


def _add_bullet(doc: Document, lead: str, body: str, font_name: str, theme: dict) -> None:
    p = doc.add_paragraph()
    _set_para_rtl(p, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=1.5, space_after=2.5, line_spacing=1.18)
    _add_run(p, "▪  ", font_name=font_name, size_pt=8.5, bold=True, color=theme["text_navy"], rtl=True)
    if lead:
        _add_run(p, f"{lead}: ", font_name=font_name, size_pt=8.6, bold=True, color=theme["text_dark"], rtl=True)
    _add_run(p, body, font_name=font_name, size_pt=8.6, bold=False, color=theme["text_dark"], rtl=True)


def _fa_scenario_header(sr: dict) -> tuple[str, bool]:
    """Return compact Persian column header & whether this column is the Company Proposal highlight."""
    name = str(sr.get("name", ""))
    is_man = bool(sr.get("is_manual", False)) or name.startswith("Company Proposal")
    ikw = float(sr.get("proposed_inv_kw", 0.0))
    bkwh = float(sr.get("req_batt_kwh", 0.0))
    if is_man:
        return f"پیشنهاد اصلی شرکت ★\n({ikw:g} kW / {bkwh:.0f} kWh)", True
    if name.startswith("Scenario A"):
        return f"سناریو A (بهینه / مرجع پایه)\n({ikw:g} kW / {bkwh:.0f} kWh)", False
    if name.startswith("Scenario B"):
        return f"سناریو B (تمام بار DOL)\n({ikw:g} kW / {bkwh:.0f} kWh)", False
    if name.startswith("Scenario C"):
        return f"سناریو C (سافت‌استارتر/VFD)\n({ikw:g} kW / {bkwh:.0f} kWh)", False
    return f"{name}\n({ikw:g} kW / {bkwh:.0f} kWh)", False


def _format_sim_status_fa(raw_val: str) -> tuple[str, str]:
    """Return (localized_text_with_symbol, status_kind: 'ok'|'warn'|'err'|'neutral')."""
    s = str(raw_val)
    if s.startswith("OK (") or "پاسخگو" in s:
        m = re.search(r"\((\d+%)", s)
        pct = f"\n({m.group(1)} — حاشیه مطمئن)" if m else ""
        return f"✓ پاسخگو{pct}", "ok"
    if s.startswith("Managed (") or "مدیریت" in s:
        m = re.search(r"\((\d+%)", s)
        pct = f"\n({m.group(1)} — مدیریت بار)" if m else ""
        return f"▲ پاسخگو{pct}", "warn"
    if s.startswith("Tight (") or "لبِ مرز" in s:
        m = re.search(r"\((\d+%)", s)
        pct = f"\n({m.group(1)} — لبِ مرز قطع)" if m else ""
        return f"▲ مدیریت بار{pct}", "warn"
    if s.startswith("OVERLOAD (") or "اضافه‌بار" in s:
        m = re.search(r"\((\d+%)", s)
        pct = f"\n({m.group(1)} — قطع می‌شود)" if m else ""
        return f"✕ اضافه‌بار{pct}", "err"
    return s, "neutral"


def _localize_sim_row_label(label: str) -> str:
    try:
        from i18n import localize_text_snippet
        return localize_text_snippet(label, "fa")
    except Exception:
        return str(label)


def _localize_driver(text: str) -> str:
    try:
        from i18n import localize_text_snippet
        return localize_text_snippet(text, "fa")
    except Exception:
        return str(text)


# -------------------- MAIN PROPOSAL BUILDER --------------------
def build_persian_proposal_docx(
    proposal_title: str = "",
    proposal_subtitle_en: str = "TECHNICAL PROPOSAL",
    client_name: str = "",
    project_title: str = "",
    project_location: str = "",
    contact_person: str = "",
    proposal_number: str = "",
    proposal_date: str = "",
    provider_company: str = "",
    provider_brand: str = "",
    provider_website: str = "www.payesh.energy",
    provider_email: str = "info@payesh.energy",
    provider_phone: str = "+98 21 91 07 0148",
    prepared_by: str = "",
    system_mode: str = "Hybrid (Backup Critical Loads)",
    installed_panels: int = 0,
    panel_watt: float = 700.0,
    installed_pv_kwp: float = 0.0,
    proposed_inv_kw: float = 0.0,
    ac_is_3p: bool = True,
    installed_kwh: float = 0.0,
    daily_gen_min_kwh: float = 0.0,
    daily_gen_max_kwh: float = 0.0,
    included_solar_cable_m: int = 50,
    excluded_loads_fa: str = "",
    meters_df: pd.DataFrame | None = None,
    font_name: str = "Tahoma",
    include_appendix: bool = False,
    mppt_df: pd.DataFrame | None = None,
    meter_summary_df: pd.DataFrame | None = None,
    cable_df: pd.DataFrame | None = None,
    prot_df: pd.DataFrame | None = None,
    batt_voltage: float = 400.0,
    batt_ah: float = 0.0,
    # Extended comparative multi-scenario & theme parameters
    scenario_results: list[dict] | None = None,
    scenario_matrix_df: pd.DataFrame | None = None,
    simultaneous_df: pd.DataFrame | None = None,
    ups_results: list[dict] | None = None,
    heavy_loads: list[str] | None = None,
    include_scenarios: bool = True,
    proposal_theme: str = "color_hatched",
    inv_surge_factor: float = 1.5,
    phase_share_ratio: float = 0.50,
    dod: float = 0.90,
    batt_eff: float = 0.96,
    inv_eff: float = 0.94,
) -> bytes:
    """
    Generate a clean, RTL Persian Technical Proposal (.docx) featuring:
    - Executive Header Banner & Project Metadata Grid
    - Recommended Package Summary
    - Comparative Multi-Scenario Table (Auto Scenarios A/B/C + Highlighted Company Proposal ★)
    - Simultaneous Building Load vs. Inverter Check Table (with Color + Hatching for B&W print clarity)
    - Optional UPS-Only Comparison & Engineering Appendix (Meters, MPPT, Cables & BoS)
    """
    theme = THEMES.get(proposal_theme, THEMES["color_hatched"])
    doc = Document()

    # Page setup: A4, compact executive margins
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.4)
    sec.bottom_margin = Cm(1.4)
    sec.left_margin = Cm(1.5)
    sec.right_margin = Cm(1.5)

    brand_en = provider_brand.strip() or "RAIMAX"
    company_fa = provider_company.strip() or "پایش انرژی (RAIMAX)"
    is_no_pv = (system_mode == "Backup Only / UPS (No PV)") or (int(installed_panels) <= 0)
    is_no_batt = (system_mode == "On-Grid (No Battery)") or (float(installed_kwh) <= 0.0)
    phase_fa = "سه‌فاز ۴۰۰ ولت" if ac_is_3p else "تک‌فاز ۲۳۰ ولت"
    mode_fa_map = {
        "Hybrid (Backup Critical Loads)": "هیبرید خورشیدی + برق اضطراری",
        "Off-Grid (All Loads)": "آف‌گرید مستقل (خورشیدی + باتری)",
        "Backup Only / UPS (No PV)": "برق اضطراری UPS (بدون پنل خورشیدی)",
        "On-Grid (No Battery)": "متصل به شبکه On-Grid (بدون باتری)",
    }
    mode_fa = mode_fa_map.get(system_mode, system_mode)

    title_main = proposal_title.strip() or (
        "پیشنهاد فنی سیستم برق اضطراری (UPS)" if is_no_pv else "پیشنهاد فنی سیستم خورشیدی هیبرید و برق اضطراری"
    )
    white_rgb = RGBColor(0xFF, 0xFF, 0xFF)

    # ==================== TABLE 1: HEADER BANNER ====================
    hdr_tbl = doc.add_table(rows=1, cols=2)
    _set_table_rtl(hdr_tbl)
    hdr_tbl.autofit = False
    _set_table_borders(hdr_tbl, border_color=theme["primary"], sz="6")

    c_right = hdr_tbl.cell(0, 0)
    c_left = hdr_tbl.cell(0, 1)
    c_right.width = Cm(12.2)
    c_left.width = Cm(5.8)

    _set_cell_shd(c_right, theme["primary"])
    _set_cell_margins(c_right, top=120, bottom=120, left=140, right=160)
    c_right.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p_hr1 = c_right.paragraphs[0]
    _set_para_rtl(p_hr1, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=3)
    _add_run(p_hr1, title_main, font_name=font_name, size_pt=12.5, bold=True, color=white_rgb, rtl=True)
    p_hr2 = c_right.add_paragraph()
    _set_para_rtl(p_hr2, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=0)
    sub_line = project_title.strip() or f"ارائه و مقایسه فنی سناریوهای {mode_fa}"
    _add_run(p_hr2, sub_line, font_name=font_name, size_pt=8.8, bold=False, color=RGBColor(0xE2, 0xE8, 0xF0), rtl=True)

    _set_cell_shd(c_left, theme["accent"])
    _set_cell_margins(c_left, top=100, bottom=100, left=120, right=120)
    c_left.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p_hl1 = c_left.paragraphs[0]
    _set_para_rtl(p_hl1, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=2)
    _add_run(p_hl1, f"{brand_en}\n{proposal_subtitle_en}", font_name=font_name, size_pt=9.2, bold=True, color=white_rgb, rtl=False)
    p_hl2 = c_left.add_paragraph()
    _set_para_rtl(p_hl2, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=1, space_after=0)
    _add_run(p_hl2, f"{provider_website}\n{provider_phone}", font_name=font_name, size_pt=7.5, bold=False, color=white_rgb, rtl=False)

    # Small spacer
    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_before = Pt(2)
    sp0.paragraph_format.space_after = Pt(2)

    # ==================== TABLE 2: PROJECT & DOCUMENT METADATA ====================
    meters_summary_str = "—"
    if meters_df is not None and not meters_df.empty:
        n_m = len(meters_df)
        n_3p = int((meters_df["Phase"].astype(str) == "3P").sum()) if "Phase" in meters_df.columns else 0
        n_1p = n_m - n_3p
        parts = []
        if n_3p > 0:
            parts.append(f"{n_3p} کنتور سه‌فاز")
        if n_1p > 0:
            parts.append(f"{n_1p} کنتور تک‌فاز")
        meters_summary_str = " + ".join(parts) if parts else f"{n_m} کنتور"

    meta_rows = [
        ("کارفرما:", client_name.strip() or "—", "شماره سند:", proposal_number.strip() or "—"),
        ("موقعیت پروژه:", project_location.strip() or "—", "تاریخ ارائه:", proposal_date.strip() or "—"),
        ("انشعاب موجود:", meters_summary_str, "معماری سیستم:", f"{mode_fa} ({phase_fa})"),
        ("رابط / تماس:", contact_person.strip() or "—", "ارائه‌دهنده:", prepared_by.strip() or company_fa),
    ]
    meta_tbl = doc.add_table(rows=len(meta_rows) + 1, cols=4)
    _set_table_rtl(meta_tbl)
    meta_tbl.autofit = False
    _set_table_borders(meta_tbl, border_color=theme["border"], sz="4")
    _set_row_header(meta_tbl.rows[0])
    meta_widths = [Cm(3.0), Cm(6.0), Cm(3.0), Cm(6.0)]
    meta_headers = ["عنوان", "مشخصات پروژه", "عنوان", "مشخصات سند"]
    for ci, h_txt in enumerate(meta_headers):
        meta_tbl.cell(0, ci).width = meta_widths[ci]
        _write_cell(meta_tbl.cell(0, ci), h_txt, font_name, size_pt=8.3, bold=True, color=white_rgb, fill_hex=theme["primary"])

    for ri, (k1, v1, k2, v2) in enumerate(meta_rows, start=1):
        _set_row_cant_split(meta_tbl.rows[ri])
        bg = theme["zebra"] if ri % 2 == 1 else "FFFFFF"
        vals = [(k1, True, theme["text_navy"]), (v1, False, theme["text_dark"]), (k2, True, theme["text_navy"]), (v2, False, theme["text_dark"])]
        for ci, (txt, is_b, col_rgb) in enumerate(vals):
            meta_tbl.cell(ri, ci).width = meta_widths[ci]
            _write_cell(
                meta_tbl.cell(ri, ci),
                txt,
                font_name,
                size_pt=8.2,
                bold=is_b,
                color=col_rgb,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                fill_hex=bg,
            )

    # ==================== SECTION 1: RECOMMENDED SOLUTION SUMMARY ====================
    _add_section_heading(doc, "۱. خلاصه مشخصات پکیج پیشنهادی و راهکار مهندسی", font_name, theme)

    usable_ac_kwh = installed_kwh * dod * batt_eff * inv_eff if not is_no_batt else 0.0
    surge_cap_kw = proposed_inv_kw * inv_surge_factor
    ph_cap_max = proposed_inv_kw * phase_share_ratio if ac_is_3p else proposed_inv_kw
    ph_cap_bal = proposed_inv_kw / 3.0 if ac_is_3p else proposed_inv_kw

    _add_bullet(
        doc,
        "اینورتر مرکزی پیشنهادی",
        f"ظرفیت {proposed_inv_kw:g} کیلووات ({phase_fa}) با توان هجومی ایمن تا {surge_cap_kw:.1f} kW"
        + (f" و سقف توان هر فاز {ph_cap_bal:.1f} تا {ph_cap_max:.1f} kW (پشتیبانی بار نامتقارن تا {phase_share_ratio * 100:.0f}٪)." if ac_is_3p else "."),
        font_name,
        theme,
    )
    if not is_no_batt:
        _add_bullet(
            doc,
            "بانک باتری ذخیره انرژی",
            f"ظرفیت کل {installed_kwh:.1f} کیلووات‌ساعت ({batt_ah:.0f} Ah در ولتاژ {batt_voltage:g}V) معادل حدود {usable_ac_kwh:.1f} kWh انرژی خالص قابل استفاده AC.",
            font_name,
            theme,
        )
    if not is_no_pv:
        gen_str = (
            f"تولید روزانه تخمینی حدود {daily_gen_min_kwh:.0f} تا {daily_gen_max_kwh:.0f} kWh/روز"
            if daily_gen_max_kwh > 0
            else ""
        )
        _add_bullet(
            doc,
            "آرایه پنل خورشیدی",
            f"{installed_panels} عدد پنل {panel_watt:g} وات (جمعاً {installed_pv_kwp:.2f} kWp) — {gen_str}"
            + (f" به همراه {included_solar_cable_m} متر کابل خورشیدی استاندارد." if included_solar_cable_m > 0 else "."),
            font_name,
            theme,
        )
    if excluded_loads_fa.strip():
        _add_bullet(
            doc,
            "بارهای خارج از مدار اضطراری",
            f"{excluded_loads_fa.strip()} (تغذیه صرفاً از برق شهر جهت بهینه‌سازی هزینه و افزایش دوام باتری).",
            font_name,
            theme,
        )

    # ==================== SECTION 2: COMPARATIVE SCENARIOS TABLE (TABLE 3) ====================
    if include_scenarios and scenario_results:
        _add_section_heading(doc, "۲. مقایسه جامع سناریوهای مهندسی و پکیج پیشنهادی شرکت", font_name, theme)
        intro_sc = doc.add_paragraph()
        _set_para_rtl(intro_sc, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=1, space_after=4)
        _add_run(
            intro_sc,
            "به‌منظور تصمیم‌گیری شفاف بر اساس تعادل بین هزینه سرمایه‌گذاری و سطح آسایش در زمان قطعی برق، مشخصات کلیدی هر سناریو در جدول زیر مقایسه شده است:",
            font_name=font_name,
            size_pt=8.4,
            color=theme["text_dark"],
        )

        n_sc = len(scenario_results)
        col_headers = ["شاخص تصمیم‌گیری"]
        highlight_cols: set[int] = set()
        for idx_s, sr in enumerate(scenario_results, start=1):
            h_lbl, is_hl = _fa_scenario_header(sr)
            col_headers.append(h_lbl)
            if is_hl:
                highlight_cols.add(idx_s)

        def _fmt_phase_cap(r: dict) -> str:
            ikw = float(r.get("proposed_inv_kw", 0.0))
            if ac_is_3p:
                return f"{ikw * phase_share_ratio:.1f} kW هر فاز\n(متعادل: {ikw / 3.0:.1f} kW)"
            return f"{ikw:.1f} kW تک‌فاز"

        def _fmt_pv_cell(r: dict) -> str:
            if r.get("is_no_pv"):
                return "بدون پنل (UPS)"
            return f"{int(r.get('installed_panels', 0))} × {float(r.get('panel_watt', 0)):g}W\n({float(r.get('installed_pv_kwp', 0)):.2f} kWp)"

        def _fmt_batt_cell(r: dict) -> str:
            bk = float(r.get("req_batt_kwh", 0.0))
            if bk <= 0:
                return "ندارد (On-Grid)"
            usable = bk * dod * batt_eff * inv_eff
            return f"{bk:.1f} kWh ({float(r.get('req_batt_ah', 0)):.0f} Ah)\nقابل استفاده AC: {usable:.1f} kWh"

        def _fmt_autonomy_cell(r: dict) -> str:
            bk = float(r.get("req_batt_kwh", 0.0))
            eff_kw = float(r.get("effective_kw", 0.0))
            if bk <= 0 or eff_kw <= 0:
                return "—"
            usable = bk * dod * batt_eff * inv_eff
            return f"حدود {usable / eff_kw:.1f} ساعت\n(در بار هم‌زمان {eff_kw:.1f} kW)"

        comp_rows = [
            ("اینورتر استاندارد پیشنهادی", lambda r: f"{float(r['proposed_inv_kw']):g} kW ({phase_fa})\nسقف هجومی: {float(r['proposed_inv_kw']) * inv_surge_factor:.1f} kW"),
            ("سقف توان هر فاز اینورتر", _fmt_phase_cap),
            ("ظرفیت بانک باتری", _fmt_batt_cell),
            ("آرایه پنل خورشیدی", _fmt_pv_cell),
            ("تولید روزانه و نسبت DC/AC", lambda r: "بدون پنل (UPS)" if r.get("is_no_pv") else f"{float(r['pv_daily_gen_kwh']):.1f} kWh/روز\n(DC/AC: {float(r['dc_ac_ratio']):.2f})"),
            ("فضای بام موردنیاز (تخت / پرگولا)", lambda r: "0 m²" if r.get("is_no_pv") else f"تخت: {float(r['req_roof_m2']):.0f} m²\nپرگولا: ~{float(r['req_roof_m2']) / 1.85 * 1.15:.0f} m²"),
            ("بار متصل / هم‌زمان و پیک هجومی", lambda r: f"{float(r['running_kw']):.1f} / {float(r['effective_kw']):.1f} kW\nپیک هجومی: {float(r['peak_surge_kw']):.1f} kW"),
            ("دوام تخمینی باتری (بار هم‌زمان)", _fmt_autonomy_cell),
            ("معیار تعیین‌کننده ظرفیت", lambda r: _localize_driver(r.get("inv_driver", ""))),
        ]

        sc_tbl = doc.add_table(rows=len(comp_rows) + 1, cols=n_sc + 1)
        _set_table_rtl(sc_tbl)
        sc_tbl.autofit = False
        _set_table_borders(sc_tbl, border_color=theme["border"], sz="4")
        _set_row_header(sc_tbl.rows[0])

        w_metric = Cm(4.2)
        w_each = Cm(round((18.0 - 4.2) / max(1, n_sc), 2))
        for ci, h_txt in enumerate(col_headers):
            sc_tbl.cell(0, ci).width = w_metric if ci == 0 else w_each
            bg_h = theme["accent"] if ci in highlight_cols else theme["primary"]
            _write_cell(sc_tbl.cell(0, ci), h_txt, font_name, size_pt=8.1, bold=True, color=white_rgb, fill_hex=bg_h)

        for ri, (m_lbl, fn) in enumerate(comp_rows, start=1):
            _set_row_cant_split(sc_tbl.rows[ri])
            base_bg = theme["zebra"] if ri % 2 == 1 else "FFFFFF"
            sc_tbl.cell(ri, 0).width = w_metric
            _write_cell(
                sc_tbl.cell(ri, 0),
                m_lbl,
                font_name,
                size_pt=8.0,
                bold=True,
                color=theme["text_navy"],
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                fill_hex=base_bg,
            )
            for ci, sr in enumerate(scenario_results, start=1):
                sc_tbl.cell(ri, ci).width = w_each
                is_hl = ci in highlight_cols
                cell_bg = theme["accent_soft"] if is_hl else base_bg
                _write_cell(
                    sc_tbl.cell(ri, ci),
                    fn(sr),
                    font_name,
                    size_pt=7.9,
                    bold=is_hl and ri in (1, 3),
                    color=theme["text_navy"] if is_hl else theme["text_dark"],
                    align=WD_ALIGN_PARAGRAPH.CENTER,
                    fill_hex=cell_bg,
                )

    # ==================== SECTION 3: SIMULTANEOUS LOAD VS INVERTER MATRIX (COLOR + HATCH) ====================
    if include_scenarios and simultaneous_df is not None and not simultaneous_df.empty:
        _add_section_heading(doc, "۳. جدول مقایسه توان لحظه‌ای واقعی ساختمان با ظرفیت اینورتر (در قطعی برق)", font_name, theme)
        intro_sim = doc.add_paragraph()
        _set_para_rtl(intro_sim, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=1, space_after=3)
        _add_run(
            intro_sim,
            "در لحظه قطعی برق شهر، کل توان لحظه‌ای مصرفی ساختمان از اینورتر مرکزی عبور می‌کند. جدول زیر رفتار هر سناریو را در حالات مختلف هم‌زمانی بارها نشان می‌دهد:",
            font_name=font_name,
            size_pt=8.3,
            color=theme["text_dark"],
        )

        sim_cols = list(simultaneous_df.columns)
        n_sim_cols = len(sim_cols)
        sim_tbl = doc.add_table(rows=len(simultaneous_df) + 1, cols=n_sim_cols)
        _set_table_rtl(sim_tbl)
        sim_tbl.autofit = False
        _set_table_borders(sim_tbl, border_color=theme["border"], sz="4")
        _set_row_header(sim_tbl.rows[0])

        w_cond = Cm(4.8)
        w_load = Cm(2.8)
        n_sc_sim = max(1, n_sim_cols - 2)
        w_sc_sim = Cm(round((18.0 - 7.6) / n_sc_sim, 2))
        sim_hl_cols: set[int] = set()

        for ci, col_name in enumerate(sim_cols):
            w_c = w_cond if ci == 0 else (w_load if ci == 1 else w_sc_sim)
            sim_tbl.cell(0, ci).width = w_c
            if ci == 0:
                h_txt = "حالت مصرف هم‌زمان در قطعی برق"
            elif ci == 1:
                h_txt = "توان لحظه‌ای واقعی\n(kW / kVA)"
            else:
                if str(col_name).startswith("Company Proposal"):
                    sim_hl_cols.add(ci)
                    h_txt = "پیشنهاد اصلی شرکت ★"
                elif str(col_name).startswith("Scenario A"):
                    h_txt = "سناریو A\n(مرجع پایه)"
                elif str(col_name).startswith("Scenario B"):
                    h_txt = "سناریو B\n(تمام بار DOL)"
                elif str(col_name).startswith("Scenario C"):
                    h_txt = "سناریو C\n(سافت‌استارتر)"
                else:
                    h_txt = str(col_name)
            bg_h = theme["accent"] if ci in sim_hl_cols else theme["primary"]
            _write_cell(sim_tbl.cell(0, ci), h_txt, font_name, size_pt=7.9, bold=True, color=white_rgb, fill_hex=bg_h)

        for r_idx, (_, srow) in enumerate(simultaneous_df.iterrows(), start=1):
            _set_row_cant_split(sim_tbl.rows[r_idx])
            base_bg = theme["zebra"] if r_idx % 2 == 1 else "FFFFFF"
            for ci, col_name in enumerate(sim_cols):
                w_c = w_cond if ci == 0 else (w_load if ci == 1 else w_sc_sim)
                sim_tbl.cell(r_idx, ci).width = w_c
                raw_v = str(srow[col_name])
                if ci == 0:
                    _write_cell(
                        sim_tbl.cell(r_idx, ci),
                        _localize_sim_row_label(raw_v),
                        font_name,
                        size_pt=7.8,
                        bold=(r_idx == 1),
                        color=theme["text_navy"] if r_idx == 1 else theme["text_dark"],
                        align=WD_ALIGN_PARAGRAPH.RIGHT,
                        fill_hex=base_bg,
                    )
                elif ci == 1:
                    _write_cell(
                        sim_tbl.cell(r_idx, ci),
                        raw_v,
                        font_name,
                        size_pt=7.8,
                        bold=False,
                        color=theme["text_dark"],
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        fill_hex=base_bg,
                        rtl=False,
                    )
                else:
                    disp_txt, kind = _format_sim_status_fa(raw_v)
                    if kind == "ok":
                        s_val, s_col, s_fill = theme["shd_ok"]
                        txt_c = theme["text_ok"]
                    elif kind == "warn":
                        s_val, s_col, s_fill = theme["shd_warn"]
                        txt_c = theme["text_warn"]
                    elif kind == "err":
                        s_val, s_col, s_fill = theme["shd_err"]
                        txt_c = theme["text_err"]
                    else:
                        s_val, s_col, s_fill = ("clear", "auto", theme["accent_soft"] if ci in sim_hl_cols else base_bg)
                        txt_c = theme["text_navy"] if ci in sim_hl_cols else theme["text_dark"]

                    _write_cell(
                        sim_tbl.cell(r_idx, ci),
                        disp_txt,
                        font_name,
                        size_pt=7.6,
                        bold=(kind != "neutral" or r_idx == 1),
                        color=txt_c,
                        align=WD_ALIGN_PARAGRAPH.CENTER,
                        fill_hex=s_fill,
                        shd_val=s_val,
                        pattern_color=s_col,
                    )

        # Print/Color Legend right below Simultaneous Matrix
        p_leg = doc.add_paragraph()
        _set_para_rtl(p_leg, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=3, space_after=4)
        _add_run(p_leg, theme["legend"], font_name=font_name, size_pt=7.6, bold=True, color=theme["text_muted"])

        # Highlight Callout Box for 3-Phase Per-Phase Rule
        if ac_is_3p:
            note_tbl = doc.add_table(rows=1, cols=1)
            _set_table_rtl(note_tbl)
            note_tbl.autofit = False
            _set_table_borders(note_tbl, border_color=theme["callout_border"], sz="6")
            nc = note_tbl.cell(0, 0)
            nc.width = Cm(18.0)
            _write_cell(
                nc,
                f"نکته کلیدی درباره انشعاب سه‌فاز و تعادل فازها: در اینورتر سه‌فاز با پشتیبانی نامتعادلی تا {phase_share_ratio * 100:.0f}٪، "
                f"توزیع متعادل مصرف‌کننده‌های سنگین (کولرهای گازی و پمپ‌ها) روی سه فاز R / S / T الزامی است تا از اضافه‌بار تک‌فاز در قطعی برق جلوگیری شود.",
                font_name,
                size_pt=7.9,
                bold=False,
                color=theme["text_dark"],
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                fill_hex=theme["callout_bg"],
            )

    # ==================== SECTION 4: ENGINEERING APPENDIX (OPTIONAL) ====================
    if include_appendix:
        doc.add_page_break()
        _add_section_heading(doc, "۴. پیوست مهندسی (کنتورها، استرینگ‌بندی MPPT، کابل‌ها و حفاظت BoS)", font_name, theme)

        def _append_df_table(sub_title: str, df_in: pd.DataFrame | None, table_kind: str) -> None:
            if df_in is None or df_in.empty:
                return
            try:
                from i18n import localize_dataframe
                df_loc = localize_dataframe(df_in, table_kind, "fa")
            except Exception:
                df_loc = df_in.copy()

            p_sub = doc.add_paragraph()
            _set_para_rtl(p_sub, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=6, space_after=2)
            _add_run(p_sub, sub_title, font_name=font_name, size_pt=9.2, bold=True, color=theme["text_navy"])

            cols = list(df_loc.columns)
            tbl = doc.add_table(rows=len(df_loc) + 1, cols=len(cols))
            _set_table_rtl(tbl)
            tbl.autofit = False
            _set_table_borders(tbl, border_color=theme["border"], sz="4")
            _set_row_header(tbl.rows[0])
            col_w = Cm(round(18.0 / max(1, len(cols)), 2))

            for ci, c_name in enumerate(cols):
                tbl.cell(0, ci).width = col_w
                _write_cell(tbl.cell(0, ci), str(c_name), font_name, size_pt=7.6, bold=True, color=white_rgb, fill_hex=theme["primary"])

            for ri, (_, r_data) in enumerate(df_loc.iterrows(), start=1):
                _set_row_cant_split(tbl.rows[ri])
                bg = theme["zebra"] if ri % 2 == 1 else "FFFFFF"
                for ci, c_name in enumerate(cols):
                    tbl.cell(ri, ci).width = col_w
                    _write_cell(
                        tbl.cell(ri, ci),
                        str(r_data[c_name]),
                        font_name,
                        size_pt=7.4,
                        bold=(ci == 0),
                        color=theme["text_dark"],
                        align=WD_ALIGN_PARAGRAPH.CENTER if ci > 0 else WD_ALIGN_PARAGRAPH.RIGHT,
                        fill_hex=bg,
                    )

        _append_df_table("۴-۱. خلاصه کنتورها و تعادل سه‌فاز", meter_summary_df, "meter_summary")
        if not is_no_pv:
            _append_df_table("۴-۲. آرایش استرینگ‌ها و کنترل پنجره ولتاژ MPPT", mppt_df, "mppt")
        _append_df_table("۴-۳. سایزینگ کابل‌های DC و AC و افت ولتاژ", cable_df, "cables")
        _append_df_table("۴-۴. تجهیزات حفاظتی تابلو (BoS)", prot_df, "protection")

    # Footer
    footer_p = sec.footer.paragraphs[0]
    _set_para_rtl(footer_p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0)
    _add_run(
        footer_p,
        f"{company_fa}  |  {provider_website}  |  {provider_email}  |  {provider_phone}",
        font_name=font_name,
        size_pt=7.5,
        color=theme["text_muted"],
        rtl=False,
    )

    out_buf = BytesIO()
    doc.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()
