from __future__ import annotations

from io import BytesIO
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

NAVY_HEX = "1B365D"
TEAL_HEX = "0E7490"
LIGHT_BG_HEX = "F1F5F9"
ALT_ROW_HEX = "F8FAFC"
BORDER_HEX = "CBD5E1"
TEXT_DARK = RGBColor(0x1E, 0x29, 0x3B)
TEXT_MUTED = RGBColor(0x47, 0x55, 0x69)
NAVY_RGB = RGBColor(0x1B, 0x36, 0x5D)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

DEFAULT_PROPOSAL_TITLE_FA = "پروپوزال فنی"
DEFAULT_PROPOSAL_SUBTITLE_EN = "TECHNICAL PROPOSAL"
DEFAULT_PROVIDER_COMPANY_FA = "شرکت پایش انرژی مبنا"
DEFAULT_PROVIDER_BRAND_FA = "برند راهکارهای ذخیره‌سازی انرژی: RAIMAX"
DEFAULT_CLIENT_NAME_FA = "جناب آقای ..."
DEFAULT_PROJECT_TITLE_FA = "سیستم خورشیدی و ذخیره‌سازی انرژی ساختمان مسکونی"
DEFAULT_PROJECT_LOCATION_FA = "تهران"

PERSIAN_NUM_WORDS = {
    0: "صفر",
    1: "یک",
    2: "دو",
    3: "سه",
    4: "چهار",
    5: "پنج",
    6: "شش",
    7: "هفت",
    8: "هشت",
    9: "نه",
    10: "ده",
}


def _num_word(n: int) -> str:
    return PERSIAN_NUM_WORDS.get(n, str(n))


def _fmt_num(val: float, decimals: int = 0) -> str:
    if decimals == 0 or abs(val - round(val)) < 1e-6:
        return f"{int(round(val))}"
    return f"{val:.{decimals}f}"


def _resolve_fa_text(val: str, default_fa: str) -> str:
    s = (val or "").strip()
    if not s or s.lower() == "auto":
        return default_fa
    return s


def _set_paragraph_rtl(paragraph, rtl: bool = True):
    pPr = paragraph._p.get_or_add_pPr()
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1" if rtl else "0")
    pPr.append(bidi)


def _add_styled_run(
    paragraph,
    text: str,
    font_name: str = "Tahoma",
    size_pt: float = 10.0,
    bold: bool = False,
    color: RGBColor = TEXT_DARK,
    rtl: bool = True,
):
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)

    rtl_el = OxmlElement("w:rtl")
    rtl_el.set(qn("w:val"), "1" if rtl else "0")
    rPr.append(rtl_el)
    return run


def _set_table_rtl(table):
    tblPr = table._tbl.tblPr
    bidi_visual = OxmlElement("w:bidiVisual")
    tblPr.append(bidi_visual)


def _set_table_borders(table, border_color: str = BORDER_HEX):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), border_color)
        borders.append(el)
    tblPr.append(borders)


def _set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tcPr.append(shd)


def _set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 130, right: int = 130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _add_section_heading(doc: Document, title: str, font_name: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.keep_with_next = True
    _set_paragraph_rtl(p, True)

    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "10")
    bottom.set(qn("w:space"), "3")
    bottom.set(qn("w:color"), TEAL_HEX)
    pBdr.append(bottom)
    pPr.append(pBdr)

    _add_styled_run(p, title, font_name=font_name, size_pt=12.0, bold=True, color=NAVY_RGB, rtl=True)
    return p


def _add_body_paragraph(doc: Document, text: str, font_name: str, space_after: float = 5.0, bold: bool = False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.35
    _set_paragraph_rtl(p, True)
    _add_styled_run(p, text, font_name=font_name, size_pt=9.5, bold=bold, color=TEXT_DARK, rtl=True)
    return p


def _add_bullet_paragraph(doc: Document, text: str, font_name: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.right_indent = Cm(0.5)
    p.paragraph_format.line_spacing = 1.3
    _set_paragraph_rtl(p, True)
    _add_styled_run(p, f"•  {text}", font_name=font_name, size_pt=9.5, color=TEXT_DARK, rtl=True)
    return p


def _add_styled_table(
    doc: Document,
    headers: list[str],
    rows: list[list[str]],
    col_widths_cm: list[float],
    font_name: str,
    rtl: bool = True,
):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    if rtl:
        _set_table_rtl(table)
    _set_table_borders(table)

    for idx, w in enumerate(col_widths_cm):
        table.columns[idx].width = Cm(w)

    hdr_cells = table.rows[0].cells
    trPr = table.rows[0]._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))

    for idx, text in enumerate(headers):
        cell = hdr_cells[idx]
        cell.width = Cm(col_widths_cm[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_shading(cell, NAVY_HEX)
        _set_cell_margins(cell, top=100, bottom=100, left=110, right=110)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        _set_paragraph_rtl(p, rtl)
        _add_styled_run(p, str(text), font_name=font_name, size_pt=9.5, bold=True, color=WHITE_RGB, rtl=rtl)

    for r_idx, row_vals in enumerate(rows):
        row_cells = table.rows[r_idx + 1].cells
        bg = ALT_ROW_HEX if r_idx % 2 == 1 else "FFFFFF"
        for c_idx, val in enumerate(row_vals):
            cell = row_cells[c_idx]
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_shading(cell, bg)
            _set_cell_margins(cell, top=80, bottom=80, left=110, right=110)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.25
            _set_paragraph_rtl(p, rtl)
            _add_styled_run(
                p,
                str(val),
                font_name=font_name,
                size_pt=9.0,
                bold=(c_idx == 0),
                color=TEXT_DARK,
                rtl=rtl,
            )
    return table


def _describe_meters_fa(meters_df: pd.DataFrame) -> tuple[str, str, int]:
    if meters_df is None or meters_df.empty:
        return "کنتور موجود", "وجود کنتور برق ساختمان", 0

    n_total = len(meters_df)
    n_3p = int((meters_df["Phase"] == "3P").sum())
    n_1p = int((meters_df["Phase"] == "1P").sum())

    if n_total == 1:
        short_phrase = "کنتور سه‌فاز موجود" if n_3p == 1 else "کنتور تک‌فاز موجود"
        detail_phrase = f"وجود یک کنتور {'سه‌فاز' if n_3p == 1 else 'تک‌فاز'}"
    else:
        short_phrase = f"{_num_word(n_total)} کنتور موجود"
        parts = []
        if n_1p > 0:
            parts.append(f"{_num_word(n_1p)} کنتور تک‌فاز")
        if n_3p > 0:
            parts.append(f"{_num_word(n_3p)} کنتور سه‌فاز")
        detail_phrase = "وجود " + " و ".join(parts)

    return short_phrase, detail_phrase, n_total


def build_persian_proposal_docx(
    proposal_title: str,
    proposal_subtitle_en: str,
    client_name: str,
    project_title: str,
    project_location: str,
    contact_person: str,
    proposal_number: str,
    proposal_date: str,
    provider_company: str,
    provider_brand: str,
    provider_website: str,
    provider_email: str,
    provider_phone: str,
    prepared_by: str,
    system_mode: str,
    installed_panels: int,
    panel_watt: float,
    installed_pv_kwp: float,
    proposed_inv_kw: float,
    ac_is_3p: bool,
    installed_kwh: float,
    num_packs: int = 0,
    pack_kwh: float = 0.0,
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
    batt_voltage: float = 0.0,
    batt_ah: float = 0.0,
) -> bytes:
    doc = Document()

    is_ongrid = system_mode == "On-Grid (No Battery)"
    is_offgrid = system_mode == "Off-Grid (All Loads)"
    is_no_pv = system_mode == "Backup Only / UPS (No PV)"

    default_title_fa = (
        "سیستم برق اضطراری و ذخیره‌سازی انرژی (UPS)"
        if is_no_pv
        else DEFAULT_PROJECT_TITLE_FA
    )

    proposal_title = _resolve_fa_text(proposal_title, DEFAULT_PROPOSAL_TITLE_FA)
    proposal_subtitle_en = (proposal_subtitle_en or DEFAULT_PROPOSAL_SUBTITLE_EN).strip()
    provider_company = _resolve_fa_text(provider_company, DEFAULT_PROVIDER_COMPANY_FA)
    provider_brand = _resolve_fa_text(provider_brand, DEFAULT_PROVIDER_BRAND_FA)
    client_name = _resolve_fa_text(client_name, DEFAULT_CLIENT_NAME_FA)
    project_title = _resolve_fa_text(project_title, default_title_fa)
    project_location = _resolve_fa_text(project_location, DEFAULT_PROJECT_LOCATION_FA)

    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(1.8)
        section.bottom_margin = Cm(1.8)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)

    phase_fa = "سه‌فاز" if ac_is_3p else "تک‌فاز"
    phase_en = "3ph" if ac_is_3p else "1ph"
    if is_ongrid:
        inv_type_fa = "آن‌گرید"
        inv_type_en = "On-Grid"
    elif is_offgrid:
        inv_type_fa = "آف‌گرید"
        inv_type_en = "Off-Grid"
    elif is_no_pv:
        inv_type_fa = "هیبریدی / پشتیبان (UPS)"
        inv_type_en = "Hybrid / UPS"
    else:
        inv_type_fa = "هیبریدی"
        inv_type_en = "Hybrid"

    inv_kw_str = _fmt_num(proposed_inv_kw, 1)
    pv_kwp_str = _fmt_num(installed_pv_kwp, 1)
    batt_kwh_str = _fmt_num(installed_kwh, 1)
    panel_w_str = _fmt_num(panel_watt, 0)
    gen_min_str = _fmt_num(daily_gen_min_kwh, 0)
    gen_max_str = _fmt_num(daily_gen_max_kwh, 0)

    meters_short, meters_detail, n_meters = _describe_meters_fa(meters_df)
    excluded_clean = (excluded_loads_fa or "").strip()
    if excluded_clean.lower() == "central chiller":
        excluded_clean = "چیلر مرکزی"
    has_excluded = bool(excluded_clean)

    # ==================== TOP BANNER ====================
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = False
    _set_table_rtl(banner)
    b_cell = banner.rows[0].cells[0]
    b_cell.width = Cm(17.4)
    _set_cell_shading(b_cell, NAVY_HEX)
    _set_cell_margins(b_cell, top=180, bottom=180, left=180, right=180)

    bp1 = b_cell.paragraphs[0]
    bp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp1.paragraph_format.space_after = Pt(4)
    _set_paragraph_rtl(bp1, True)
    _add_styled_run(bp1, proposal_title, font_name=font_name, size_pt=16.0, bold=True, color=WHITE_RGB, rtl=True)

    bp2 = b_cell.add_paragraph()
    bp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp2.paragraph_format.space_after = Pt(4)
    _set_paragraph_rtl(bp2, True)
    _add_styled_run(bp2, project_title, font_name=font_name, size_pt=12.0, bold=True, color=RGBColor(0xE0, 0xF2, 0xFE), rtl=True)

    bp3 = b_cell.add_paragraph()
    bp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp3.paragraph_format.space_after = Pt(0)
    _set_paragraph_rtl(bp3, False)
    _add_styled_run(bp3, proposal_subtitle_en, font_name="Calibri", size_pt=10.0, bold=True, color=RGBColor(0xCB, 0xD5, 0xE1), rtl=False)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # ==================== CLIENT & PROVIDER INFO ====================
    _add_section_heading(doc, "اطلاعات مشتری و پروژه", font_name)
    client_rows = [
        ["مشتری / کارفرما", client_name or "-"],
        ["عنوان پروژه", project_title or "-"],
        ["محل پروژه", project_location or "-"],
        ["شخص تماس", contact_person or "-"],
        ["شماره پیشنهاد / تماس", proposal_number or "-"],
        ["تاریخ پیشنهاد", proposal_date or "-"],
    ]
    _add_styled_table(
        doc,
        headers=["مشخصه", "شرح"],
        rows=client_rows,
        col_widths_cm=[5.4, 12.0],
        font_name=font_name,
        rtl=True,
    )

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    prov_tbl = doc.add_table(rows=1, cols=2)
    prov_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    prov_tbl.autofit = False
    _set_table_rtl(prov_tbl)
    _set_table_borders(prov_tbl)

    c_right = prov_tbl.rows[0].cells[0]
    c_left = prov_tbl.rows[0].cells[1]
    c_right.width = Cm(10.0)
    c_left.width = Cm(7.4)
    _set_cell_shading(c_right, LIGHT_BG_HEX)
    _set_cell_shading(c_left, LIGHT_BG_HEX)
    _set_cell_margins(c_right, top=100, bottom=100, left=120, right=120)
    _set_cell_margins(c_left, top=100, bottom=100, left=120, right=120)

    pr1 = c_right.paragraphs[0]
    pr1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr1.paragraph_format.space_after = Pt(2)
    _set_paragraph_rtl(pr1, True)
    _add_styled_run(pr1, "اطلاعات ارائه‌دهنده", font_name=font_name, size_pt=9.5, bold=True, color=NAVY_RGB, rtl=True)

    pr2 = c_right.add_paragraph()
    pr2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr2.paragraph_format.space_after = Pt(2)
    _set_paragraph_rtl(pr2, True)
    _add_styled_run(pr2, provider_company, font_name=font_name, size_pt=9.5, bold=True, color=TEXT_DARK, rtl=True)

    pr3 = c_right.add_paragraph()
    pr3.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    pr3.paragraph_format.space_after = Pt(2)
    _set_paragraph_rtl(pr3, True)
    _add_styled_run(pr3, provider_brand, font_name=font_name, size_pt=9.0, color=TEXT_MUTED, rtl=True)

    if (prepared_by or "").strip():
        pr4 = c_right.add_paragraph()
        pr4.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pr4.paragraph_format.space_after = Pt(0)
        _set_paragraph_rtl(pr4, True)
        _add_styled_run(pr4, f"مسئول تهیه: {prepared_by.strip()}", font_name=font_name, size_pt=9.0, bold=True, color=TEXT_DARK, rtl=True)

    pl1 = c_left.paragraphs[0]
    pl1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pl1.paragraph_format.space_after = Pt(2)
    _set_paragraph_rtl(pl1, False)
    _add_styled_run(pl1, provider_website, font_name="Calibri", size_pt=9.5, bold=True, color=NAVY_RGB, rtl=False)

    pl2 = c_left.add_paragraph()
    pl2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pl2.paragraph_format.space_after = Pt(2)
    _set_paragraph_rtl(pl2, False)
    _add_styled_run(pl2, provider_email, font_name="Calibri", size_pt=9.5, color=TEXT_DARK, rtl=False)

    pl3 = c_left.add_paragraph()
    pl3.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pl3.paragraph_format.space_after = Pt(0)
    _set_paragraph_rtl(pl3, False)
    _add_styled_run(pl3, provider_phone, font_name="Calibri", size_pt=9.5, color=TEXT_DARK, rtl=False)

    # ==================== 1. EXECUTIVE SUMMARY ====================
    _add_section_heading(doc, "خلاصه پیشنهاد", font_name)

    loc_part = f" در منطقه {project_location}" if project_location.strip() else ""
    excl_summary_part = (
        f" بار {excluded_clean} بنا به درخواست کارفرما در انتخاب ظرفیت این سیستم لحاظ نشده است."
        if has_excluded
        else ""
    )

    if is_no_pv:
        _add_body_paragraph(
            doc,
            f"برای {project_title}{loc_part}، سیستم پیشنهادی یک سامانه ذخیره‌سازی و برق پشتیبان (بدون پنل خورشیدی در فاز اول) "
            f"با ظرفیت باتری {batt_kwh_str} کیلووات ساعت و توان خروجی {inv_kw_str} کیلووات {phase_fa} می‌باشد. "
            "باتری در زمان وصل بودن برق شهر به‌صورت خودکار شارژ شده و در هنگام قطعی برق، تغذیه بدون وقفه بارهای منتخب را بر عهده می‌گیرد. "
            f"این سیستم قابلیت افزودن پنل خورشیدی در آینده را نیز دارا می‌باشد.{excl_summary_part}",
            font_name=font_name,
        )
    else:
        batt_summary_part = (
            f"با سیستم ذخیره‌ساز {batt_kwh_str} کیلووات ساعت و "
            if not is_ongrid
            else "به‌صورت متصل به شبکه (بدون باتری) و "
        )
        goal_part = (
            "هدف سیستم، استفاده از انرژی خورشیدی در ۲۴ ساعت، ایجاد برق پشتیبان برای بارهای منتخب و کاهش وابستگی به شبکه است."
            if not is_ongrid
            else "هدف سیستم، تأمین بخش عمده مصرف روزانه از انرژی خورشیدی و کاهش قابل‌توجه وابستگی به شبکه است."
        )
        _add_body_paragraph(
            doc,
            f"برای {project_title}{loc_part}، سیستم پیشنهادی یک سیستم خورشیدی با توان تولید {gen_min_str} الی {gen_max_str} "
            f"کیلووات ساعت روزانه، {batt_summary_part}توان خروجی {inv_kw_str} کیلووات {phase_fa} می‌باشد. "
            f"{goal_part}{excl_summary_part}",
            font_name=font_name,
        )

    if n_meters > 0:
        _add_body_paragraph(
            doc,
            f"نحوه اتصال اینورتر{' و باتری' if not is_ongrid else ''} به {meters_short} در این مرحله قطعی نشده است. "
            "آرایش نهایی پس از بررسی تابلوهای برق، توزیع بار بین کنتورها، وضعیت فازها و تعیین مدارهای Backup در محل تصمیم‌گیری خواهد شد.",
            font_name=font_name,
        )

    # ==================== 2. PROPOSED SYSTEM SPECS ====================
    _add_section_heading(doc, "مشخصات سیستم پیشنهادی", font_name)

    batt_spec_val = f"{batt_kwh_str} kWh" if not is_ongrid else "ندارد (On-Grid)"
    if is_ongrid:
        batt_spec_desc = "بهره‌برداری متصل به شبکه بدون بانک باتری"
    elif batt_voltage > 0 and batt_ah > 0:
        batt_spec_desc = f"ظرفیت نامی کل ذخیره‌ساز انرژی (معادل {_fmt_num(batt_ah, 0)} Ah در ولتاژ {_fmt_num(batt_voltage, 1)} V)"
    else:
        batt_spec_desc = "ظرفیت نامی کل سیستم ذخیره‌ساز انرژی"

    if is_no_pv:
        spec_rows = [
            ["پنل خورشیدی", "ندارد (فاز اول بدون PV)", "قابل افزودن در آینده روی ورودی‌های MPPT اینورتر"],
            ["اینورتر", f"{inv_kw_str} kW - {phase_en} {inv_type_en}", "شارژ هوشمند از شبکه، سوئیچ خودکار هنگام قطعی و آماده اتصال به پنل خورشیدی"],
            ["باتری", batt_spec_val, batt_spec_desc],
            ["منبع شارژ", "شبکه برق شهر", "شارژ خودکار پس از وصل مجدد برق شهر"],
        ]
    else:
        inv_desc = (
            "قابل استفاده برای مدیریت شبکه، خورشیدی، باتری و بار"
            if not is_ongrid
            else "قابل استفاده برای تبدیل توان خورشیدی و همگام‌سازی با شبکه"
        )
        spec_rows = [
            ["پنل خورشیدی", f"{installed_panels} عدد × {panel_w_str} W", f"ظرفیت کل آرایه: {pv_kwp_str} kWp"],
            ["اینورتر", f"{inv_kw_str} kW - {phase_en} {inv_type_en}", inv_desc],
            ["باتری", batt_spec_val, batt_spec_desc],
            ["کابل Solar", f"{included_solar_cable_m} متر", "کابل مازاد در صورت نیاز با هزینه کارفرما"],
            ["فروش مازاد به شبکه", "قابل بررسی در آینده", "منوط به قابلیت مدل نهایی، اخذ مجوزها و الزامات قانونی/فنی شبکه"],
            ["تولید روزانه", f"{gen_min_str} kWh - {gen_max_str} kWh", f"{gen_min_str} الی {gen_max_str} کیلووات ساعت به صورت روزانه"],
        ]

    _add_styled_table(
        doc,
        headers=["مولفه", "مقدار پیشنهادی", "توضیح"],
        rows=spec_rows,
        col_widths_cm=[3.8, 4.8, 8.8],
        font_name=font_name,
        rtl=True,
    )

    # ==================== 3. SYSTEM OPERATING ARCHITECTURE ====================
    _add_section_heading(doc, "معماری عملکرد سیستم", font_name)

    if is_no_pv:
        arch_text = (
            f"اینورتر {inv_type_fa} {phase_fa} {inv_kw_str} kW به شبکه برق شهر و بانک باتری {batt_kwh_str} kWh متصل می‌شود. "
            "خروجی Backup پس از تعیین آرایش تابلوها برای بارهای منتخب پروژه تعریف خواهد شد و در صورت نیاز در آینده، "
            "پنل خورشیدی مستقیماً به همین اینورتر اضافه می‌گردد."
        )
        arch_rows = [
            ["شبکه برقرار (عادی)", "شبکه برق شهر", "تأمین بارهای ساختمان از شبکه و شارژ خودکار بانک باتری تا سطح کامل"],
            ["قطع شبکه برق شهر", "بانک باتری", "سوئیچ خودکار و تغذیه بارهای Backup تا سقف توان اینورتر و انرژی قابل استفاده باتری"],
            ["توسعه آتی (افزودن PV)", "خورشیدی + شبکه + باتری", "امکان نصب پنل خورشیدی بدون نیاز به تعویض اینورتر و باتری"],
        ]
    elif not is_ongrid:
        arch_text = (
            f"آرایه خورشیدی {pv_kwp_str} kWp از طریق حفاظت‌های DC به اینورتر {inv_type_fa} {phase_fa} "
            f"{inv_kw_str} kW متصل می‌شود. باتری {batt_kwh_str} kWh نیز به بخش ذخیره‌سازی اینورتر متصل خواهد شد. "
            "خروجی Backup پس از تعیین آرایش تابلوها، برای بارهای منتخب پروژه تعریف می‌شود."
        )
        arch_rows = [
            ["شبکه برقرار / روز", "خورشیدی + شبکه + باتری", "اولویت بهره‌برداری با تولید خورشیدی و مدیریت شارژ باتری مطابق تنظیمات نهایی"],
            ["قطع شبکه / روز", "خورشیدی + باتری", "تولید لحظه‌ای خورشیدی در تأمین بار مشارکت کرده و برداشت از باتری را کاهش می‌دهد"],
            ["قطع شبکه / شب یا تابش کم", "باتری", "بارهای Backup تا حدود ظرفیت مجاز اینورتر و انرژی قابل استفاده باتری تغذیه می‌شوند"],
            ["مازاد تولید در آینده", "تزریق احتمالی به شبکه", "فقط پس از اخذ مجوزهای لازم و تأیید الزامات فنی و قانونی"],
        ]
    else:
        arch_text = (
            f"آرایه خورشیدی {pv_kwp_str} kWp از طریق حفاظت‌های DC به اینورتر متصل به شبکه {phase_fa} "
            f"{inv_kw_str} kW متصل شده و انرژی تولیدی به‌طور مستقیم در تأمین بارهای روزانه ساختمان مشارکت می‌کند."
        )
        arch_rows = [
            ["شبکه برقرار / روز", "خورشیدی + شبکه", "اولویت تأمین بار با انرژی خورشیدی و جبران کسری توان از طریق شبکه برق"],
            ["شبکه برقرار / شب یا تابش کم", "شبکه", "تأمین کامل بارها از طریق شبکه سراسری برق"],
            ["قطع شبکه", "قطع خودکار (Anti-Islanding)", "توقف ایمن تزریق اینورتر مطابق استانداردهای ایمنی شبکه"],
            ["مازاد تولید در آینده", "تزریق احتمالی به شبکه", "فقط پس از اخذ مجوزهای لازم و تأیید الزامات فنی و قانونی"],
        ]

    _add_body_paragraph(doc, arch_text, font_name=font_name)
    _add_styled_table(
        doc,
        headers=["وضعیت بهره‌برداری", "منبع انرژی", "منطق عملکرد"],
        rows=arch_rows,
        col_widths_cm=[4.2, 4.2, 9.0],
        font_name=font_name,
        rtl=True,
    )

    # ==================== 4. METERS & FINAL CONNECTION ====================
    _add_section_heading(doc, f"بررسی {meters_short} و اتصال نهایی", font_name)
    _add_body_paragraph(
        doc,
        f"{meters_detail}، تعیین معماری اتصال را به یک موضوع اجرایی مهم تبدیل می‌کند. در این پیشنهاد هیچ آرایش اتصال مشخصی قطعی فرض نشده است. "
        "قبل از نصب باید مشخص شود اینورتر روی کدام بخش از شبکه داخلی قرار می‌گیرد و کدام مدارها از طریق تابلو Backup تغذیه خواهند شد.",
        font_name=font_name,
    )
    for bullet in [
        "بررسی تابلوهای اصلی و فرعی و مسیر تغذیه هر کنتور",
        "شناسایی بارهای متصل به هر کنتور و توزیع بار بین فازها",
        "بررسی امکان انتقال مدارهای منتخب به تابلو Backup مشترک",
        "تعیین محل نهایی اینورتر، باتری و تجهیزات حفاظتی",
        "کنترل الزامات ایمنی، ارت، حفاظت AC/DC و جداسازی شبکه",
    ]:
        _add_bullet_paragraph(doc, bullet, font_name=font_name)

    # ==================== 5. PRE-INSTALLATION REQUIREMENTS ====================
    _add_section_heading(doc, "الزامات اجرایی و کنترل‌های پیش از نصب", font_name)
    req_rows = [
        ["ضروری", f"بررسی تابلوها و {meters_short}", "تعیین معماری اتصال اینورتر و Backup"],
        ["ضروری", "تفکیک بارهای ضروری و غیرضروری", "مدیریت بار و جلوگیری از اضافه‌بار اینورتر"],
        ["ضروری", "کنترل جریان راه‌اندازی پمپ‌ها و بارهای موتوری", "تأیید توان لحظه‌ای و Surge سیستم"],
        ["ضروری", "تعیین محل اینورتر و باتری با تهویه و دسترسی مناسب", "ایمنی و بهره‌برداری صحیح"],
        ["ضروری", "کنترل مسیر و طول واقعی کابل AC/DC", "تأیید کابل‌کشی و هزینه اقلام اضافه"],
    ]
    if not is_no_pv:
        req_rows.insert(0, ["ضروری", "بازدید محل نصب پنل‌ها و بررسی سایه‌اندازی", "نهایی‌سازی Layout و آرایش پنل‌ها"])
        req_rows.append(["ضروری", "کنترل سازه و محل پایه‌های پنل", "تعیین زیرسازی و بتن‌ریزی موردنیاز"])

    _add_styled_table(
        doc,
        headers=["اولویت", "کنترل موردنیاز", "کاربرد"],
        rows=req_rows,
        col_widths_cm=[2.2, 7.8, 7.4],
        font_name=font_name,
        rtl=True,
    )

    # ==================== 6. SOLAR CABLE & CIVIL WORKS (Only if PV) ====================
    if not is_no_pv:
        _add_section_heading(doc, "کابل خورشیدی و زیرسازی", font_name)
        _add_body_paragraph(
            doc,
            f"در دامنه فعلی سیستم {included_solar_cable_m} متر کابل Solar در نظر گرفته شده است. در صورتی که پس از تعیین محل دقیق پنل‌ها، "
            f"اینورتر و مسیر کابل‌کشی، طول کابل موردنیاز بیش از {included_solar_cable_m} متر باشد، هزینه کابل مازاد بر عهده کارفرما خواهد بود.",
            font_name=font_name,
        )
        _add_body_paragraph(
            doc,
            "مصالح موردنیاز برای بتن‌ریزی و زیرسازی پایه‌های پنل، از جمله سیمان، ماسه، شن و سایر مصالح ساختمانی موردنیاز، "
            "توسط کارفرما تأمین خواهد شد. ابعاد و محل پایه‌ها پس از نهایی شدن Layout سازه تعیین می‌شود.",
            font_name=font_name,
        )

    # ==================== 7. EXPANDABILITY ====================
    _add_section_heading(doc, "قابلیت توسعه سیستم", font_name)
    if is_no_pv:
        _add_body_paragraph(
            doc,
            "اینورتر پیشنهادی از نوع هیبریدی بوده و دارای ورودی‌های MPPT برای اتصال مستقیم پنل خورشیدی است. "
            "کارفرما می‌تواند در آینده بدون تعویض اینورتر و بانک باتری، آرایه خورشیدی را به سیستم اضافه نماید.",
            font_name=font_name,
        )
    else:
        _add_body_paragraph(
            doc,
            f"اینورتر پیشنهادی از نوع {inv_type_en} است. در صورت پشتیبانی مدل نهایی اینورتر از تزریق به شبکه و فراهم بودن الزامات اتصال، "
            "امکان بررسی فروش یا تزریق انرژی مازاد در آینده وجود دارد. فعال‌سازی این قابلیت منوط به اخذ مجوزهای لازم از مراجع ذی‌ربط و رعایت "
            "ضوابط فنی و قانونی شبکه برق است و در وضعیت فعلی به‌عنوان تعهد فروش برق تلقی نمی‌شود.",
            font_name=font_name,
        )

    # ==================== 8. LIMITATIONS & EXCLUSIONS ====================
    _add_section_heading(doc, "محدودیت‌ها و موارد خارج از دامنه فعلی", font_name)
    lim_rows = []
    if has_excluded:
        lim_rows.append([
            f"بار {excluded_clean}",
            "بنا به درخواست کارفرما در سایزینگ و انتخاب ظرفیت این سیستم لحاظ نشده است",
        ])
    if not is_no_pv:
        lim_rows.extend([
            [f"کابل Solar بیش از {included_solar_cable_m} متر", "هزینه مقدار مازاد بر عهده کارفرما است"],
            ["سیمان، ماسه، شن و مصالح بتن‌ریزی پایه‌ها", "تأمین توسط کارفرما"],
            ["مجوز فروش/تزریق برق به شبکه", "منوط به اخذ مجوز؛ هزینه و فرآیند آن در دامنه فعلی تعیین نشده است"],
        ])
    lim_rows.append([
        "تغییرات احتمالی تابلوها و آرایش کنتورها",
        "پس از بازدید مشخص و در صورت ایجاد هزینه اضافی جداگانه تعیین می‌شود",
    ])
    _add_styled_table(
        doc,
        headers=["مورد", "وضعیت"],
        rows=lim_rows,
        col_widths_cm=[6.4, 11.0],
        font_name=font_name,
        rtl=True,
    )

    # ==================== 9. TECHNICAL SUMMARY ====================
    _add_section_heading(doc, "جمع‌بندی فنی", font_name)
    excl_end_part = f" {excluded_clean} خارج از سایزینگ است و" if has_excluded else ""
    if is_no_pv:
        _add_body_paragraph(
            doc,
            f"پیشنهاد این مرحله: اینورتر {inv_type_fa} {phase_fa} {inv_kw_str} kW + باتری {batt_kwh_str} kWh "
            f"(بدون پنل خورشیدی، با قابلیت افزودن پنل در آینده).{excl_end_part} نحوه اتصال سیستم به {meters_short} "
            "پس از بررسی اجرایی در محل نهایی خواهد شد.",
            font_name=font_name,
            bold=True,
        )
    else:
        batt_end_part = f" + باتری {batt_kwh_str} kWh" if not is_ongrid else ""
        _add_body_paragraph(
            doc,
            f"پیشنهاد این مرحله: {installed_panels} پنل {panel_w_str}W با ظرفیت {pv_kwp_str} kWp + "
            f"اینورتر {inv_type_fa} {phase_fa} {inv_kw_str} kW{batt_end_part} + با توانایی تولید روزانه "
            f"{gen_min_str} الی {gen_max_str} کیلووات ساعت.{excl_end_part} نحوه اتصال سیستم به {meters_short} "
            "پس از بررسی اجرایی در محل نهایی خواهد شد.",
            font_name=font_name,
            bold=True,
        )

    # ==================== OPTIONAL ENGINEERING APPENDIX ====================
    if include_appendix:
        doc.add_page_break()
        _add_section_heading(doc, "پیوست مهندسی — جداول طراحی و تجهیزات حفاظتی (BoS)", font_name)

        def _append_df(title_fa: str, df: pd.DataFrame | None):
            if df is None or df.empty:
                return
            _add_body_paragraph(doc, title_fa, font_name=font_name, bold=True, space_after=3.0)
            cols = [str(c) for c in df.columns]
            n_cols = len(cols)
            w_each = round(17.4 / max(1, n_cols), 2)
            rows_data = [[str(v) for v in row] for row in df.values.tolist()]
            _add_styled_table(
                doc,
                headers=cols,
                rows=rows_data,
                col_widths_cm=[w_each] * n_cols,
                font_name="Calibri",
                rtl=False,
            )
            doc.add_paragraph().paragraph_format.space_after = Pt(4)

        if not is_no_pv:
            _append_df("۱. چیدمان استرینگ‌ها و ورودی‌های MPPT", mppt_df)
        _append_df("خلاصه تراز بار کنتورها و فازها", meter_summary_df)
        _append_df("سایزینگ کابل‌های DC و AC", cable_df)
        _append_df("تجهیزات حفاظتی (فیوز، برق‌گیر SPD، کلید و محافظ جان)", prot_df)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()
