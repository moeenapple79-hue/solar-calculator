"""
Centralized Bilingual (English / Persian) Internationalization (i18n) Module
for the Solar PV, Inverter, Battery & Proposal Generator.

Design Principles:
- All internal data keys, DataFrame column IDs, session_state canonical values,
  and Cloud/JSON payloads stay in English for 100% compatibility across languages.
- All UI labels, option formatters, engine output DataFrames, Excel sheets, and
  Matplotlib chart texts are translated dynamically when lang == "fa".
- Includes a zero-dependency pure-Python Persian contextual glyph shaper & BiDi
  reorderer for Matplotlib (also supports arabic_reshaper + python-bidi if installed).
"""

from __future__ import annotations

import re
import pandas as pd

# Optional third-party Persian shaping libraries (auto-used if installed)
try:
    import arabic_reshaper  # type: ignore
    from bidi.algorithm import get_display as _bidi_get_display  # type: ignore
    _HAS_EXT_BIDI = True
except Exception:
    _HAS_EXT_BIDI = False


# ==============================================================================
# 1. PURE-PYTHON PERSIAN CONTEXTUAL SHAPER + BiDi REORDERER FOR MATPLOTLIB
# ==============================================================================
# Forms tuple: (isolated, final, initial, medial) — None if letter does not join left
_FA_FORMS: dict[str, tuple[str, str, str | None, str | None]] = {
    "\u0622": ("\ufe81", "\ufe82", None, None),          # آ
    "\u0623": ("\ufe83", "\ufe84", None, None),          # أ
    "\u0624": ("\ufe85", "\ufe86", None, None),          # ؤ
    "\u0625": ("\ufe87", "\ufe88", None, None),          # إ
    "\u0626": ("\ufe89", "\ufe8a", "\ufe8b", "\ufe8c"),  # ئ
    "\u0627": ("\ufe8d", "\ufe8e", None, None),          # ا
    "\u0628": ("\ufe8f", "\ufe90", "\ufe91", "\ufe92"),  # ب
    "\u067e": ("\ufb56", "\ufb57", "\ufb58", "\ufb59"),  # پ
    "\u0629": ("\ufe93", "\ufe94", None, None),          # ة
    "\u062a": ("\ufe95", "\ufe96", "\ufe97", "\ufe98"),  # ت
    "\u062b": ("\ufe99", "\ufe9a", "\ufe9b", "\ufe9c"),  # ث
    "\u062c": ("\ufe9d", "\ufe9e", "\ufe9f", "\ufea0"),  # ج
    "\u0686": ("\ufb7a", "\ufb7b", "\ufb7c", "\ufb7d"),  # چ
    "\u062d": ("\ufea1", "\ufea2", "\ufea3", "\ufea4"),  # ح
    "\u062e": ("\ufea5", "\ufea6", "\ufea7", "\ufea8"),  # خ
    "\u062f": ("\ufea9", "\ufeaa", None, None),          # د
    "\u0630": ("\ufeab", "\ufeac", None, None),          # ذ
    "\u0631": ("\ufead", "\ufeae", None, None),          # ر
    "\u0632": ("\ufeaf", "\ufeb0", None, None),          # ز
    "\u0698": ("\ufb8a", "\ufb8b", None, None),          # ژ
    "\u0633": ("\ufeb1", "\ufeb2", "\ufeb3", "\ufeb4"),  # س
    "\u0634": ("\ufeb5", "\ufeb6", "\ufeb7", "\ufeb8"),  # ش
    "\u0635": ("\ufeb9", "\ufeba", "\ufebb", "\ufebc"),  # ص
    "\u0636": ("\ufebd", "\ufebe", "\ufebf", "\ufec0"),  # ض
    "\u0637": ("\ufec1", "\ufec2", "\ufec3", "\ufec4"),  # ط
    "\u0638": ("\ufec5", "\ufec6", "\ufec7", "\ufec8"),  # ظ
    "\u0639": ("\ufec9", "\ufeca", "\ufecb", "\ufecc"),  # ع
    "\u063a": ("\ufecd", "\ufece", "\ufecf", "\ufed0"),  # غ
    "\u0641": ("\ufed1", "\ufed2", "\ufed3", "\ufed4"),  # ف
    "\u0642": ("\ufed5", "\ufed6", "\ufed7", "\ufed8"),  # ق
    "\u0643": ("\ufed9", "\ufeda", "\ufedb", "\ufedc"),  # ك
    "\u06a9": ("\ufb8e", "\ufb8f", "\ufb90", "\ufb91"),  # ک
    "\u06af": ("\ufb92", "\ufb93", "\ufb94", "\ufb95"),  # گ
    "\u0644": ("\ufedd", "\ufede", "\ufedf", "\ufee0"),  # ل
    "\u0645": ("\ufee1", "\ufee2", "\ufee3", "\ufee4"),  # م
    "\u0646": ("\ufee5", "\ufee6", "\ufee7", "\ufee8"),  # ن
    "\u0647": ("\ufee9", "\ufeea", "\ufeeb", "\ufeec"),  # ه
    "\u0648": ("\ufeed", "\ufeee", None, None),          # و
    "\u0649": ("\ufeef", "\ufef0", None, None),          # ى
    "\u064a": ("\ufef1", "\ufef2", "\ufef3", "\ufef4"),  # ي
    "\u06cc": ("\ufbfc", "\ufbfd", "\ufbfe", "\ufbff"),  # ی
    "\u0621": ("\ufe80", "\ufe80", None, None),          # ء
    "\u0640": ("\u0640", "\u0640", "\u0640", "\u0640"),  # tatweel
}

_LAM_ALEF: dict[str, tuple[str, str]] = {
    "\u0622": ("\ufef5", "\ufef6"),  # لآ
    "\u0623": ("\ufef7", "\ufef8"),  # لأ
    "\u0625": ("\ufef9", "\ufefa"),  # لإ
    "\u0627": ("\ufefb", "\ufefc"),  # لا
}

_MIRROR_MAP = str.maketrans("()[]{}<>", ")(][}{><")


def _has_rtl(text: str) -> bool:
    return any("\u0600" <= ch <= "\u06ff" or "\ufb50" <= ch <= "\ufeff" for ch in text)


def _is_rtl_char(ch: str) -> bool:
    return ("\u0600" <= ch <= "\u06ff") or ("\ufb50" <= ch <= "\ufeff")


def _reshape_persian_word(s: str) -> str:
    """Convert raw Persian/Arabic characters to Arabic Presentation Forms-B glyphs."""
    chars = list(s)
    n = len(chars)
    out: list[str] = []
    i = 0
    while i < n:
        ch = chars[i]
        if ch == "\u200c":  # ZWNJ breaks joining cleanly
            i += 1
            continue
        # Handle Lam + Alef ligature
        if ch == "\u0644" and (i + 1) < n and chars[i + 1] in _LAM_ALEF:
            prev_joins_left = (
                i > 0
                and chars[i - 1] in _FA_FORMS
                and _FA_FORMS[chars[i - 1]][2] is not None
            )
            lig_iso, lig_fin = _LAM_ALEF[chars[i + 1]]
            out.append(lig_fin if prev_joins_left else lig_iso)
            i += 2
            continue

        if ch not in _FA_FORMS:
            out.append(ch)
            i += 1
            continue

        iso, fin, ini, med = _FA_FORMS[ch]
        prev_joins = (
            i > 0
            and chars[i - 1] in _FA_FORMS
            and _FA_FORMS[chars[i - 1]][2] is not None
        )
        next_joins = (
            (i + 1) < n
            and chars[i + 1] in _FA_FORMS
            and ini is not None
        )
        if prev_joins and next_joins and med is not None:
            out.append(med)
        elif prev_joins:
            out.append(fin)
        elif next_joins and ini is not None:
            out.append(ini)
        else:
            out.append(iso)
        i += 1
    return "".join(out)


def _mpl_has_native_bidi() -> bool:
    """
    Matplotlib >= 3.11 integrates libraqm + HarfBuzz + SheenBidi natively and
    shapes/reorders RTL scripts (Persian/Arabic) automatically.
    Pre-shaping or manually reversing text on Matplotlib >= 3.11 causes double-BiDi
    reordering (rendering Persian backwards).
    """
    try:
        import matplotlib  # type: ignore
        ver_str = str(getattr(matplotlib, "__version__", "0.0"))
        parts = re.findall(r"\d+", ver_str)
        if len(parts) >= 2:
            return (int(parts[0]), int(parts[1])) >= (3, 11)
    except Exception:
        pass
    return False


def _is_ltr_token(tok: str) -> bool:
    if not tok:
        return False
    ch = tok[0]
    return (ch.isascii() and ch.isalnum()) or ("۰" <= ch <= "۹") or ("٠" <= ch <= "٩")


def _bidi_reorder_line(line: str) -> str:
    """Visual RTL reorder preserving LTR runs (Latin words, ASCII & Persian/Arabic digits, units like kW/kVA/400V)."""
    shaped = _reshape_persian_word(line)
    # Tokenize into LTR runs (Latin/ASCII digits/Persian digits) vs RTL/neutral segments
    tokens = re.findall(
        r"[A-Za-z0-9۰-۹٠-٩][A-Za-z0-9۰-۹٠-٩._/%:+\-]*|[^A-Za-z0-9۰-۹٠-٩]+",
        shaped,
    )
    visual_parts: list[str] = []
    for tok in reversed(tokens):
        if _is_ltr_token(tok):
            visual_parts.append(tok)
        else:
            visual_parts.append(tok[::-1].translate(_MIRROR_MAP))
    return "".join(visual_parts)


def shape_fa_for_mpl(text: str, lang: str = "fa") -> str:
    """
    Prepare Persian text for Matplotlib rendering with automatic version gating:
    - Matplotlib >= 3.11 (libraqm/HarfBuzz/SheenBidi): pass logical UTF-8 text straight through.
    - Matplotlib < 3.11 (legacy FreeType): reshape contextual glyphs & apply visual BiDi reorder.
    """
    s = str(text)
    if lang != "fa" or not _has_rtl(s):
        return s

    if _mpl_has_native_bidi():
        # Matplotlib 3.11+ natively shapes & reorders Persian/Arabic via libraqm.
        return s

    lines = s.split("\n")
    out_lines: list[str] = []
    for ln in lines:
        if not _has_rtl(ln):
            out_lines.append(ln)
        elif _HAS_EXT_BIDI:
            try:
                out_lines.append(_bidi_get_display(arabic_reshaper.reshape(ln)))
            except Exception:
                out_lines.append(_bidi_reorder_line(ln))
        else:
            out_lines.append(_bidi_reorder_line(ln))
    return "\n".join(out_lines)


def pick_mpl_font(lang: str = "en") -> str:
    """
    Select the best installed Matplotlib font for English or Persian rendering.
    For Persian ('fa'), verifies the font contains BOTH Latin ASCII (for kW/kVA/%)
    and Arabic Presentation Forms-B glyphs (for connected Persian letters) so zero
    missing-glyph boxes appear.
    """
    if lang != "fa":
        return "DejaVu Sans"
    try:
        import matplotlib.font_manager as fm
        available = {f.name for f in fm.fontManager.ttflist}
        # Fonts known to include BOTH full Latin ASCII + Persian Presentation Forms-B
        for cand in ("Vazirmatn", "Vazir", "Tahoma", "DejaVu Sans", "FreeSans"):
            if cand in available:
                return cand
    except Exception:
        pass
    return "DejaVu Sans"


# ==============================================================================
# 2. THEME-AWARE RTL / LTR CSS (DARK + LIGHT MODE SAFE)
# ==============================================================================
def get_theme_css(lang: str = "en") -> str:
    base_nav = """
    div[data-testid="stRadio"] div[role="radiogroup"] {
        display: flex !important;
        flex-wrap: wrap !important;
        gap: 0.4rem !important;
        background: var(--secondary-background-color, #1E293B) !important;
        padding: 0.45rem !important;
        border-radius: 0.65rem !important;
        border: 1px solid rgba(148, 163, 184, 0.35) !important;
    }
    div[data-testid="stRadio"] div[role="radiogroup"] label {
        background: var(--background-color, #0E1117) !important;
        border: 1px solid rgba(148, 163, 184, 0.38) !important;
        border-radius: 0.45rem !important;
        padding: 0.36rem 0.78rem !important;
        margin: 0 !important;
        transition: all 0.12s ease-in-out !important;
        cursor: pointer !important;
    }
    div[data-testid="stRadio"] div[role="radiogroup"] label:hover {
        border-color: #3B82F6 !important;
        filter: brightness(1.08);
    }
    div[data-testid="stRadio"] div[role="radiogroup"] label p,
    div[data-testid="stRadio"] div[role="radiogroup"] label span,
    div[data-testid="stRadio"] div[role="radiogroup"] label div[data-testid="stMarkdownContainer"] {
        color: var(--text-color, #FAFAFA) !important;
        font-weight: 500 !important;
        opacity: 1 !important;
    }
    div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"],
    div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) {
        background: #2563EB !important;
        border-color: #60A5FA !important;
    }
    div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"] p,
    div[data-testid="stRadio"] div[role="radiogroup"] label[data-checked="true"] span,
    div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) p,
    div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) span,
    div[data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) div {
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }
    @supports selector(:has(*)) {
        div[data-testid="stRadio"] div[role="radiogroup"] label > div:first-child {
            display: none !important;
        }
    }
    div[data-testid="stMetric"] {
        background: var(--secondary-background-color, rgba(30, 41, 59, 0.35)) !important;
        border: 1px solid rgba(148, 163, 184, 0.22) !important;
        border-radius: 0.55rem !important;
        padding: 0.6rem 0.78rem !important;
    }
    div[data-testid="stMetricValue"],
    div[data-testid="stMetricValue"] > div {
        font-size: clamp(1.05rem, 1.45vw, 1.55rem) !important;
        line-height: 1.25 !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }
    """

    if lang != "fa":
        return f"<style>{base_nav}</style>"

    fa_rtl = """
    @import url('https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;500;600;700&display=swap');
    html, body, [class*="css"], .stApp, section[data-testid="stSidebar"] {
        font-family: 'Vazirmatn', 'Tahoma', 'DejaVu Sans', sans-serif !important;
    }
    .stApp .main .block-container,
    section[data-testid="stSidebar"] .stSidebarContent,
    section[data-testid="stSidebar"] > div {
        direction: rtl !important;
        text-align: right !important;
    }
    div[data-testid="stMarkdownContainer"],
    div[data-testid="stAlert"],
    div[data-testid="stCaptionContainer"],
    div[data-testid="stExpander"] summary,
    label[data-testid="stWidgetLabel"] {
        direction: rtl !important;
        text-align: right !important;
    }
    div[data-testid="stMetric"] {
        direction: rtl !important;
        text-align: right !important;
        display: flex !important;
        flex-direction: column !important;
        align-items: stretch !important;
    }
    div[data-testid="stMetricLabel"] {
        width: 100% !important;
        display: flex !important;
        justify-content: flex-start !important;
        direction: rtl !important;
        text-align: right !important;
    }
    div[data-testid="stMetricLabel"] > div,
    div[data-testid="stMetricLabel"] p {
        direction: rtl !important;
        unicode-bidi: plaintext !important;
        text-align: right !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }
    div[data-testid="stMetricValue"] {
        width: 100% !important;
        display: flex !important;
        justify-content: flex-end !important;
        direction: ltr !important;
        unicode-bidi: isolate !important;
        text-align: right !important;
    }
    div[data-testid="stMetricValue"] > div,
    div[data-testid="stMetricValue"] * {
        direction: ltr !important;
        unicode-bidi: isolate !important;
        font-size: clamp(1.05rem, 1.45vw, 1.55rem) !important;
        line-height: 1.25 !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
        text-align: right !important;
    }
    div[data-testid="stMetricDelta"] {
        width: 100% !important;
        display: flex !important;
        justify-content: flex-start !important;
        direction: rtl !important;
        text-align: right !important;
    }
    div[data-testid="stMetricDelta"] > div {
        direction: rtl !important;
        unicode-bidi: plaintext !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
        text-align: right !important;
    }
    input[type="number"] {
        direction: ltr !important;
        text-align: left !important;
    }
    """
    return f"<style>{base_nav}\n{fa_rtl}</style>"


# ==============================================================================
# 3. UI TRANSLATION DICTIONARY (EN <-> FA)
# ==============================================================================
TEXTS: dict[str, dict[str, str]] = {
    # Header & Language
    "app_title": {
        "en": "Solar PV, Inverter, Battery & Proposal Generator",
        "fa": "نرم‌افزار طراحی سیستم خورشیدی، اینورتر، باتری و تولید پروپوزال",
    },
    "lang_label": {"en": "Language / زبان", "fa": "زبان / Language"},
    "active_cloud_proj": {
        "en": "Active Cloud Project: **{name}**",
        "fa": "پروژه فعال در فضای ابری: **{name}**",
    },
    "imported_draft_proj": {
        "en": "Imported Draft (Not saved to Cloud yet): **{name}**",
        "fa": "پیش‌نویس واردشده از فایل (هنوز در کلاد ذخیره نشده): **{name}**",
    },

    # Top KPIs
    "kpi_daily_energy": {"en": "Daily Energy", "fa": "مصرف روزانه"},
    "kpi_ups_grid_charged": {"en": "UPS (Grid Charged)", "fa": "UPS (شارژ از شبکه)"},
    "kpi_pv_gen": {"en": "PV Gen: {val} kWh/d", "fa": "تولید خورشیدی: {val} kWh/d"},
    "kpi_installed_pv": {"en": "Installed PV", "fa": "توان آرایه پنل"},
    "kpi_none_ups": {"en": "None (UPS)", "fa": "بدون پنل (UPS)"},
    "kpi_no_solar": {"en": "No Solar Panels", "fa": "بدون پنل خورشیدی"},
    "kpi_proposed_inv": {"en": "Proposed Inverter", "fa": "اینورتر پیشنهادی"},
    "kpi_min_kva": {"en": "Min: {val} kVA", "fa": "حداقل محاسباتی: {val} kVA"},
    "kpi_batt_cap": {"en": "Battery Capacity", "fa": "ظرفیت بانک باتری"},
    "kpi_none": {"en": "None", "fa": "ندارد"},
    "kpi_on_grid": {"en": "On-Grid", "fa": "متصل به شبکه (On-Grid)"},
    "kpi_req_roof": {"en": "Required Roof", "fa": "فضای بام موردنیاز"},
    "kpi_no_pv": {"en": "No PV", "fa": "بدون پنل"},
    "kpi_net_area": {"en": "Net: {val} m2", "fa": "مساحت خالص: {val} m²"},

    # Sidebar Expanders & Widgets
    "sb_cloud_exp": {"en": "0. Cloud Projects (Database)", "fa": "۰. مدیریت پروژه‌ها (دیتابیس کلاد و JSON)"},
    "sb_sys_exp": {"en": "1. System & Battery", "fa": "۱. معماری سیستم و بانک باتری"},
    "sb_pv_exp": {"en": "2. PV Panel, Site Temp & Roof", "fa": "۲. پنل خورشیدی، دمای سایت و بام"},
    "sb_inv_exp": {"en": "3. Inverter & MPPT Limits", "fa": "۳. محدودیت‌های اینورتر و MPPT"},
    "sb_cab_exp": {"en": "4. Cabling & Key Factors", "fa": "۴. کابل‌کشی و ضرایب کلیدی طراحی"},

    "sb_sys_mode": {"en": "System Architecture", "fa": "معماری سیستم"},
    "sb_dur_ups": {"en": "Grid Outage Backup Duration (Hours)", "fa": "مدت پشتیبانی قطعی برق (ساعت)"},
    "sb_dur_pv": {"en": "Night / Outage Backup Duration (Hours)", "fa": "مدت پشتیبانی شب / قطعی برق (ساعت)"},
    "sb_dur_help": {
        "en": "Duration without grid/solar power that the battery must cover.",
        "fa": "مدت زمانی که در نبود برق شهر و آفتاب باید توسط باتری پوشش داده شود.",
    },
    "sb_cloud_buf": {"en": "Daytime Cloud / Shade Buffer (%)", "fa": "ذخیره ابری / سایه‌اندازی روزانه (٪)"},
    "sb_cloud_buf_help": {
        "en": "Extra battery reserve as a percentage of daytime PV-covered load to handle clouds or temporary shading.",
        "fa": "درصد ذخیره اضافه باتری برای پوشش بارهای روزانه در ساعات ابری یا سایه موقت.",
    },
    "sb_batt_method": {"en": "Battery Sizing Method", "fa": "روش سایزینگ بانک باتری"},
    "sb_batt_rule": {"en": "Battery-to-Inverter Sizing Rule", "fa": "قاعده نسبت باتری به اینورتر"},
    "sb_batt_preset": {"en": "Battery Preset", "fa": "پیش‌فرض نوع باتری"},
    "sb_batt_volt": {"en": "Nominal Battery Voltage (V)", "fa": "ولتاژ نامی بانک باتری (V)"},
    "sb_batt_crate": {"en": "Battery Max Continuous C-Rate", "fa": "حداکثر نرخ تخلیه پیوسته (C-Rate)"},
    "sb_batt_len": {"en": "Battery Cable Length - One-Way (m)", "fa": "طول کابل یک‌طرفه باتری تا اینورتر (متر)"},

    "sb_panel_preset": {"en": "PV Panel Preset", "fa": "پیش‌فرض پنل خورشیدی"},
    "sb_panel_watt": {"en": "Panel Power (Wp)", "fa": "توان هر پنل (Wp)"},
    "sb_panel_len": {"en": "Panel Length (m)", "fa": "طول پنل (متر)"},
    "sb_panel_wid": {"en": "Panel Width (m)", "fa": "عرض پنل (متر)"},
    "sb_tmin": {"en": "Min Ambient Temp (C)", "fa": "حداقل دمای محیط زمستان (°C)"},
    "sb_tmax": {"en": "Max Ambient Temp (C)", "fa": "حداکثر دمای محیط تابستان (°C)"},

    "sb_inv_preset": {"en": "Inverter Preset", "fa": "پیش‌فرض اینورتر"},
    "sb_inv_fixed": {"en": "Fixed Inverter Rating (kW, 0 = Auto)", "fa": "ظرفیت ثابت اینورتر (kW، عدد 0 = خودکار)"},
    "sb_inv_surge": {"en": "Inverter Safe Surge Factor (x Rated)", "fa": "ضریب تحمل هجومی ایمن اینورتر (برابر نامی)"},
    "sb_inv_dcac": {"en": "Max PV DC/AC Ratio", "fa": "حداکثر نسبت مجاز DC به AC پنل"},
    "sb_inv_full_peak": {"en": "Enforce Full Connected Load Peak Check", "fa": "اعمال چک پیک هم‌زمان ۱۰۰٪ بار متصل"},

    "sb_dc_len": {"en": "DC String Length - One-Way (m)", "fa": "طول کابل DC استرینگ - یک‌طرفه (متر)"},
    "sb_ac_len": {"en": "AC Output Length - One-Way (m)", "fa": "طول کابل AC خروجی - یک‌طرفه (متر)"},
    "sb_psh": {"en": "Peak Sun Hours (PSH)", "fa": "ساعات اوج تابش آفتاب (PSH)"},
    "sb_diversity": {"en": "Diversity Factor", "fa": "ضریب هم‌زمانی بارها (Diversity)"},
    "sb_pf": {"en": "Power Factor (cos phi)", "fa": "ضریب توان (cos φ)"},
    "sb_inv_eff": {"en": "Inverter Efficiency", "fa": "راندمان اینورتر"},
    "sb_margin": {"en": "Design Safety Margin", "fa": "ضریب اطمینان طراحی"},

    # Cloud Sidebar
    "btn_new_proj": {"en": "New Project (Reset Workspace)", "fa": "پروژه جدید (بازنشانی فرم)"},
    "lbl_proj_name": {"en": "Project Name", "fa": "نام پروژه"},
    "btn_save_cloud": {"en": "Save to Cloud", "fa": "ذخیره در کلاد"},
    "btn_refresh": {"en": "Refresh", "fa": "بروزرسانی"},
    "lbl_saved_cloud": {"en": "Saved Cloud Projects", "fa": "پروژه‌های ذخیره‌شده در کلاد"},
    "btn_load_proj": {"en": "Load Project", "fa": "بارگذاری پروژه"},
    "chk_confirm_del": {"en": "Confirm delete", "fa": "تأیید حذف پروژه"},
    "btn_delete": {"en": "Delete", "fa": "حذف"},
    "chk_overwrite": {"en": "Overwrite existing cloud project", "fa": "جایگزینی روی پروژه هم‌نام موجود"},
    "lbl_local_json": {"en": "Local JSON Backup (Offline / Archive)", "fa": "نسخه پشتیبان محلی JSON (آفلاین)"},
    "btn_export_json": {"en": "Export Project (.json)", "fa": "دانلود فایل پروژه (.json)"},
    "lbl_import_json": {"en": "Import Project (.json)", "fa": "آپلود فایل پروژه (.json)"},
    "btn_load_json": {"en": "Load Uploaded JSON as New Draft", "fa": "بارگذاری JSON به‌عنوان پیش‌نویس جدید"},
    "btn_test_cloud": {"en": "Test Cloud Config", "fa": "تست اتصال دیتابیس کلاد"},

    # Tab 1: Loads & Meters
    "t1_bldg_type": {"en": "Building Type", "fa": "نوع ساختمان / الگوی پیش‌فرض"},
    "t1_caption": {
        "en": "Usage Window separates Daytime (PV), Evening Peak (18-24), Overnight (18-06), and 24h Base loads. Backup Max Hours: 0 = automatic from Usage Window; set >0 to explicitly override that load's backup hours.",
        "fa": "ستون «بازه مصرف» بارهای روز (تأمین مستقیم از خورشید)، اوج عصر (۱۸-۲۴)، شبانه (۱۸-۰۶) و ۲۴ ساعته را تفکیک می‌کند. در ستون «سقف ساعت بکاپ»، عدد 0 یعنی محاسبه خودکار از بازه مصرف و عدد بزرگ‌تر از 0 یعنی تعیین دستی ساعت پشتیبانی.",
    },
    "t1_meters_hdr": {"en": "Meters & ATS Setup", "fa": "تنظیم کنتورها و کلیدهای ATS"},
    "t1_loads_hdr": {"en": "Appliances & Pin/Lock Loads", "fa": "فهرست مصرف‌کننده‌ها و قفل روی فاز/کنتور"},
    "t1_quick_exp": {
        "en": "Quick Add Load (Appliance Bank & Manual Entry)",
        "fa": "افزودن سریع بار (بانک وسایل ذخیره‌شده و ورود دستی)",
    },
    "t1_bank_hdr": {
        "en": "**1. Select from Appliance Bank ({n} saved items — auto-collected from uploaded projects)**",
        "fa": "**۱. انتخاب از بانک وسایل ({n} وسیله ذخیره‌شده — جمع‌آوری خودکار از پروژه‌های آپلودشده)**",
    },
    "t1_bank_sort": {"en": "Sort Bank By", "fa": "مرتب‌سازی بانک بر اساس"},
    "t1_bank_filter": {"en": "Filter Content Group", "fa": "فیلتر گروه محتوایی بار"},
    "t1_bank_sync": {"en": "Sync Table Loads -> Bank", "fa": "ذخیره بارهای جدول فعلی در بانک"},
    "t1_bank_ribbon": {
        "en": "Saved Appliances Ribbon (Type to Search)",
        "fa": "نوار انتخاب وسایل ذخیره‌شده (برای جستجو تایپ کنید)",
    },
    "t1_bank_add_btn": {"en": "Add from Bank", "fa": "افزودن از بانک"},
    "t1_bank_empty": {
        "en": "No saved appliances match this filter yet. Upload a project JSON or add a custom load below.",
        "fa": "هنوز وسیله‌ای در این فیلتر ذخیره نشده است. یک پروژه JSON آپلود کنید یا از فرم زیر بار جدید بسازید.",
    },
    "t1_manual_hdr": {"en": "**2. Add Custom New Load Manually**", "fa": "**۲. افزودن دستی مصرف‌کننده جدید**"},
    "t1_save_bank_chk": {
        "en": "Also save this load to the reusable Appliance Bank",
        "fa": "ذخیره هم‌زمان این بار در بانک وسایل برای پروژه‌های بعدی",
    },
    "t1_add_load_btn": {"en": "Add Load", "fa": "افزودن به جدول بارها"},

    # Tab 2: PV, MPPT & Roof
    "t2_hdr": {"en": "PV Array & Inverter Overview", "fa": "نمای کلی آرایه خورشیدی و ظرفیت اینورتر"},
    "t2_m_daily": {"en": "Daily Energy (Design)", "fa": "انرژی روزانه طراحی"},
    "t2_m_pr": {"en": "Performance Ratio (PR)", "fa": "راندمان کل سیستم (PR)"},
    "t2_m_req_pv": {"en": "Required PV Array", "fa": "آرایه PV موردنیاز (تئوری)"},
    "t2_m_conn_div": {"en": "Connected / Diversified", "fa": "بار متصل / هم‌زمان"},
    "t2_m_inv": {"en": "Proposed Commercial Inv.", "fa": "اینورتر استاندارد پیشنهادی"},
    "t2_ups_info": {
        "en": "Backup Only / UPS (No PV) mode selected: PV array, roof area, and MPPT stringing are skipped. The inverter is sized for loads, motor surge, and phase balance, and charges the battery from the grid.",
        "fa": "حالت «فقط پشتیبان / UPS بدون پنل» انتخاب شده است: محاسبات پنل، بام و استرینگ MPPT غیرفعال است و اینورتر بر اساس بارها، جریان هجومی و تعادل فاز سایز می‌شود.",
    },
    "t2_str_hdr": {"en": "Panel Count, Roof Area & MPPT Stringing", "fa": "تعداد پنل، فضای بام و استرینگ‌بندی MPPT"},
    "t2_auto_str": {"en": "Auto-optimize string layout", "fa": "چیدمان خودکار استرینگ‌ها (در صورت محدودیت بام تیک را بردارید)"},
    "t2_total_str": {"en": "Total Strings", "fa": "تعداد کل استرینگ‌ها"},
    "t2_pps": {"en": "Panels per String", "fa": "تعداد پنل در هر استرینگ"},
    "t2_p_inst_req": {"en": "Panels (Installed / Req)", "fa": "تعداد پنل (نصبی / موردنیاز)"},
    "t2_p_dc": {"en": "Installed DC Array", "fa": "توان DC نصب‌شده"},
    "t2_p_net": {"en": "Net Panel Area", "fa": "مساحت خالص پنل‌ها"},
    "t2_p_roof": {"en": "Required Roof Area", "fa": "فضای بام موردنیاز"},
    "t2_p_win": {"en": "String Voltage Window", "fa": "بازه مجاز پنل در استرینگ"},

    # Tab 3: Battery & Day/Night
    "t3_hdr": {"en": "Total Battery Capacity & Day / Evening / Overnight Balance", "fa": "ظرفیت بانک باتری و تراز انرژی روز / عصر / شب"},
    "t3_ongrid_info": {"en": "On-Grid mode selected: no battery bank is required.", "fa": "حالت متصل به شبکه (On-Grid) انتخاب شده است: بانک باتری موردنیاز نیست."},
    "t3_no_crit_warn": {"en": "No active load is assigned for battery backup (check 'Select' and 'Critical').", "fa": "هیچ بار فعالی برای پشتیبانی باتری انتخاب نشده است (تیک «انتخاب» و «اضطراری» را در تب ۱ بررسی کنید)."},
    "t3_b1": {"en": "Battery Energy Need (AC)", "fa": "انرژی خام موردنیاز باتری (AC)"},
    "t3_b2": {"en": "Total Battery Capacity", "fa": "ظرفیت کل بانک باتری"},
    "t3_b3": {"en": "Capacity @ {v}V", "fa": "ظرفیت آمپرساعت در {v}V"},
    "t3_b4": {"en": "Usable AC / Max Cont. Power", "fa": "انرژی قابل استفاده AC / توان پیوسته"},
    "t3_tod_hdr": {"en": "Time-of-Day Energy Profile & Recharge Balance", "fa": "پروفیل انرژی ساعات شبانه‌روز و تراز شارژ خورشیدی"},
    "t3_t1_pv": {"en": "Daytime (PV Direct)", "fa": "مصرف روزانه (مستقیم از خورشید)"},
    "t3_t1_grid": {"en": "Grid-Served Portion", "fa": "بخش تأمین‌شده از شبکه"},
    "t3_t2": {"en": "Evening Peak (18-24)", "fa": "اوج مصرف عصر (۱۸ تا ۲۴)"},
    "t3_t3": {"en": "After Midnight (00-06)", "fa": "مصرف بامداد (۰۰ تا ۰۶)"},
    "t3_t4": {"en": "Cloud Buffer ({pct}%)", "fa": "ذخیره ابری ({pct}٪)"},
    "t3_t4_nopv": {"en": "Cloud / Shade Buffer", "fa": "ذخیره ابری / سایه"},
    "t3_t5_ups": {"en": "Est. Grid Recharge Time", "fa": "زمان تخمینی شارژ از شبکه"},
    "t3_t5_pv": {"en": "PV Day + Recharge Balance", "fa": "تراز تولید خورشیدی (روز + شارژ)"},

    # Tab 4: Meters & 3-Phase
    "t4_hdr": {"en": "Optimized Meter & 3-Phase Allocation", "fa": "توزیع بهینه بارها روی کنتورها و فازهای R / S / T"},

    # Tab 5: Cables & Protection
    "t5_hdr": {"en": "DC / AC Cable Sizing & Protection Devices (BoS)", "fa": "سایزینگ کابل‌های DC / AC و تجهیزات حفاظتی (BoS)"},

    # Tab 6: Scenario Comparison
    "t6_hdr": {"en": "Engineering Scenario Comparison (Auto Scenarios A & B + Company Proposal)", "fa": "مقایسه سناریوهای مهندسی (سناریوهای خودکار A و B + پیشنهاد شرکت)"},
    "t6_cap": {
        "en": "Scenarios A and B always remain pure engineering calculations. Enable **Company Proposal (Manual)** below (or in Tab 7) to add your custom commercial package alongside A and B as the final comparison column.",
        "fa": "سناریوهای A و B همیشه محاسبات مهندسی خالص باقی می‌مانند. با فعال کردن بخش **پیشنهاد شرکت (دستی)** در زیر (یا تب ۷)، پکیج تجاری پیشنهادی شما به‌عنوان ستون نهایی کنار A و B مقایسه می‌شود.",
    },
    "t6_heavy_lbl": {
        "en": "Heavy / Optional Loads (Grid-Only in Optimized A / UPS-1 & UPS-2; Included in Full-Load Scenarios)",
        "fa": "بارهای سنگین / اختیاری (در سناریو A و UPS-1/2 فقط روی برق شهر؛ در سناریوهای تمام‌بار روی اینورتر)",
    },
    "t6_chk_vfd": {"en": "Include Soft-Starter / VFD", "fa": "افزودن سناریو سافت‌استارتر / اینورتر موتور (VFD)"},
    "t6_vfd_cap": {"en": "Soft-Start / VFD Cap (x)", "fa": "سقف هجومی سافت‌استارتر (برابر)"},
    "t6_chk_ups": {"en": "Include UPS-Only Matrix (No PV)", "fa": "نمایش ماتریس سناریوهای UPS (بدون پنل)"},
    "t6_ups_s": {"en": "UPS Short (h)", "fa": "قطعی کوتاه UPS (ساعت)"},
    "t6_ups_l": {"en": "UPS Extended (h)", "fa": "قطعی طولانی UPS (ساعت)"},
    "t6_man_exp": {
        "en": "Company Proposal (Manual Scenario — Added as Final Column)",
        "fa": "پیشنهاد شرکت (سناریو دستی — افزوده به ستون آخر جدول‌ها)",
    },
    "t6_man_chk": {
        "en": "Add Company Proposal (Manual) as Final Column in Scenarios & Proposal",
        "fa": "افزودن «پیشنهاد شرکت (دستی)» به ستون آخر سناریوها و خروجی پروپوزال",
    },
    "t6_copy_a": {"en": "Copy Baseline from Scenario A", "fa": "کپی مقادیر پایه از سناریو A"},
    "t6_m_inv": {"en": "Company Inverter (kW)", "fa": "اینورتر پیشنهادی شرکت (kW)"},
    "t6_m_batt": {"en": "Company Battery (kWh)", "fa": "باتری پیشنهادی شرکت (kWh)"},
    "t6_m_panels": {"en": "Company Panel Count (pcs)", "fa": "تعداد پنل پیشنهادی (عدد)"},
    "t6_m_pwatt": {"en": "Company Panel Wattage (Wp)", "fa": "توان هر پنل (Wp)"},
    "t6_sec1": {"en": "### 1. Solar + Battery Scenarios (Auto A & B + Optional Company Proposal)", "fa": "### ۱. سناریوهای خورشیدی + باتری (خودکار A و B + پیشنهاد اختیاری شرکت)"},
    "t6_sim_hdr": {"en": "#### Simultaneous Building Load vs. Inverter Capacity Check (During Grid Outage)", "fa": "#### بررسی توان لحظه‌ای هم‌زمان ساختمان در برابر ظرفیت اینورتر (در زمان قطعی برق)"},
    "t6_sim_cap": {
        "en": "Shows how each scenario's inverter handles real-time simultaneous power draws during a blackout (including per-phase 3P balanced 33% to asymmetric 50% limits).",
        "fa": "نشان می‌دهد اینورتر هر سناریو در حالت‌های مختلف هم‌زمانی بارها در قطعی برق چطور عمل می‌کند (با در نظر گرفتن سقف متعادل ۳۳٪ تا نامتقارن ۵۰٪ هر فاز).",
    },
    "t6_sec2": {"en": "### 2. Independent UPS-Only Scenarios (Inverter + Battery, No Solar Panels)", "fa": "### ۲. سناریوهای مستقل UPS (فقط اینورتر + باتری، بدون پنل خورشیدی)"},
    "t6_fixed_pv_banner": {
        "en": "**Manual PV Roof Limit Active (from Tab 2):** Scenarios A & B are locked to **{ts} strings x {pps} panels = {n} panels ({kwp:.2f} kWp)** instead of auto-sizing panels. Re-enable *'Auto-optimize string layout'* in Tab 2 to unlock automatic PV panel counts.",
        "fa": "**قفل دستی فضای بام فعال است (از تب ۲):** تعداد پنل در سناریوهای A و B روی **{ts} استرینگ × {pps} پنل = {n} پنل ({kwp:.2f} kWp)** فیکس شده است. برای بازگشت به محاسبه خودکار پنل، در تب ۲ تیک «چیدمان خودکار استرینگ‌ها» را فعال کنید.",
    },

    # Tab 7: Proposal (DOCX)
    "t7_hdr": {"en": "Technical Proposal Generator (DOCX)", "fa": "تولیدکننده پروپوزال فنی رسمی (Word / DOCX)"},
    "t7_cap": {
        "en": "By default, proposal equipment specs use **Scenario A (Optimized)** without altering Scenario A or B. Enabling **Company Proposal (Manual)** below automatically adds it as the final column in Tab 6 (Scenario Comparison), updates Tab 8 & Charts, and recalculates all MPPT, cable, and protection tables.",
        "fa": "به‌طور پیش‌فرض مشخصات پروپوزال از **سناریو A (بهینه)** خوانده می‌شود. با فعال کردن **پیشنهاد شرکت (دستی)**، این ستون هم‌زمان به تب ۶ و تب ۸ اضافه شده و تمام محاسبات MPPT، کابل‌ها و حفاظت‌ها مجدداً بازمحاسبه می‌شوند.",
    },
    "t7_client": {"en": "Client Name", "fa": "نام کارفرما"},
    "t7_title": {"en": "Project Title", "fa": "عنوان پروژه"},
    "t7_loc": {"en": "Project Location", "fa": "موقعیت پروژه"},
    "t7_contact": {"en": "Contact Person", "fa": "نام رابط / تماس"},
    "t7_num": {"en": "Proposal Number", "fa": "شماره سند پروپوزال"},
    "t7_date": {"en": "Proposal Date", "fa": "تاریخ ارائه"},
    "t7_excl": {"en": "Excluded Loads", "fa": "بارهای خارج از مدار اضطراری"},
    "t7_cable": {"en": "Included Solar Cable (m)", "fa": "کابل خورشیدی شامل پکیج (متر)"},
    "t7_var": {"en": "Daily Gen Variance (+/- %)", "fa": "بازه تلورانس تولید روزانه (٪ ±)"},
    "t7_prep": {"en": "Prepared By", "fa": "تهیه‌کننده"},
    "t7_eq_hdr": {"en": "### Proposal Equipment Sizing (Synced with Tab 6 'Company Proposal: Manual Spec')", "fa": "### مشخصات تجهیزات پروپوزال (همگام با ستون «پیشنهاد شرکت» در تب ۶)"},
    "t7_man_chk": {"en": "Use Company Proposal (Manual) — Synced with Tab 6 Comparison Column", "fa": "استفاده از پیشنهاد شرکت (دستی) — همگام با ستون مقایسه تب ۶"},
    "t7_sync_a": {"en": "Sync Inputs from Scenario A", "fa": "کپی مقادیر از سناریو A"},
    "t7_prev_exp": {"en": "Preview Recalculated Downstream Engineering (MPPT, Cables & Protection for Proposal)", "fa": "پیش‌نمایش مهندسی بازمحاسبه‌شده برای پروپوزال (MPPT، کابل‌ها و حفاظت‌ها)"},
    "t7_inc_appx": {"en": "Include Engineering Appendix", "fa": "افزودن پیوست مهندسی (MPPT، کنتورها و BoS) به فایل Word"},
    "t7_theme_lbl": {"en": "Proposal Visual & Print Style", "fa": "قالب ظاهری و چاپی پروپوزال (مقایسه‌ای)"},
    "t7_inc_scen": {"en": "Include Comparative Scenarios & Simultaneous Load Matrix", "fa": "درج جداول مقایسه سناریوها و چک توان لحظه‌ای در پروپوزال"},
    "t7_inc_charts": {"en": "Include Analytical Visual Charts (Scenarios & 24h Flow)", "fa": "درج نمودارهای تحلیلی (مقایسه سناریوها و تراز ۲۴ ساعته) در پروپوزال"},
    "t7_gen_btn": {"en": "Generate / Refresh Technical Proposal (.docx)", "fa": "تولید / بروزرسانی فایل پروپوزال فنی (.docx)"},
    "t7_dl_btn": {"en": "Download Technical Proposal (.docx)", "fa": "دانلود فایل پروپوزال فنی (.docx)"},

    # Tab 8: Technical Reports
    "t8_hdr": {"en": "Engineering Audit Trail: Full Formulas, Step-by-Step Sizing & Visual Charts", "fa": "گزارش مهندسی جامع: فرمول‌های کامل، محاسبات گام‌به‌گام و نمودارها"},
    "t8_cap": {
        "en": "Transparent step-by-step derivation of all engineering formulas (PR, Load Peaks, 6 Inverter Criteria, String Voltages, Battery Energy/C-Rate/Autonomy, and BoS) exported with native & high-res charts to Excel.",
        "fa": "نمایش شفاف و گام‌به‌گام تمام فرمول‌های طراحی (راندمان PR، پیک بار، ۶ معیار سایزینگ اینورتر، پنجره ولتاژ استرینگ، باتری و BoS) با خروجی اکسل شامل نمودارهای بومی و تصویری.",
    },
    "t8_sync_chk": {
        "en": "Sync Technical Report, BoS, Charts & Excel with Finalized Manual Proposal Specs ({inv:g} kW Inv / {batt:.1f} kWh Batt / {panels} x {pw:g}W)",
        "fa": "همگام‌سازی گزارش فنی، BoS، نمودارها و اکسل با مشخصات نهایی پیشنهاد شرکت ({inv:g} kW اینورتر / {batt:.1f} kWh باتری / {panels}×{pw:g}W)",
    },
    "t8_sc_hdr": {"en": "Scenario Comparison Report (Solar + Battery)", "fa": "گزارش مقایسه سناریوها (خورشیدی + باتری)"},
    "t8_sim_cap": {"en": "Simultaneous Load vs. Inverter Check (exported as 'Simultaneous Load Check' worksheet):", "fa": "بررسی توان هم‌زمان ساختمان با اینورترها (خروجی در شیت مجزای اکسل):"},
    "t8_ups_hdr": {"en": "UPS-Only Scenarios Report (Inverter + Battery, No PV)", "fa": "گزارش سناریوهای UPS (اینورتر + باتری بدون پنل)"},
    "t8_ch_hdr": {"en": "Visual Engineering Charts (Technical Report & Excel Export)", "fa": "نمودارهای مهندسی (گزارش فنی و الحاق خودکار در اکسل)"},
    "t8_ch_cap": {
        "en": "Generated on demand to keep load-table editing instant, and embedded into the 'Visual Charts' worksheet (alongside native editable Excel charts) whenever you export the Excel report.",
        "fa": "نمودارها به‌صورت درخواستی تولید می‌شوند تا ویرایش جداول سریع بماند و هنگام خروجی اکسل در شیت «نمودارها» (کنار نمودارهای بومی اکسل) قرار می‌گیرند.",
    },
    "t8_ch_btn": {"en": "Generate / Refresh Visual Engineering Charts", "fa": "تولید / بروزرسانی نمودارهای مهندسی"},
    "t8_xl_btn": {"en": "Generate / Refresh Engineering Audit Report (.xlsx)", "fa": "تولید / بروزرسانی گزارش اکسل مهندسی (.xlsx)"},
    "t8_xl_dl": {"en": "Download Full Engineering Audit Report (.xlsx)", "fa": "دانلود گزارش کامل اکسل مهندسی (.xlsx)"},

    # Sidebar Tooltips & Help Texts
    "help_batt_method": {
        "en": "Auto Max picks the largest of Energy, C-Rate, and Inverter Ratio. Direct Package sizes directly by the chosen Inverter Ratio (while showing actual backup hours).",
        "fa": "حالت «حداکثر خودکار» بزرگ‌ترین مقدار بین انرژی، C-Rate و نسبت اینورتر را انتخاب می‌کند. حالت «پکیج مستقیم» ظرفیت را مستقیم از نسبت اینورتر می‌گیرد و دوام واقعی را نمایش می‌دهد.",
    },
    "help_batt_rule": {
        "en": "Total battery capacity relative to inverter rating: 1x, 1.5x, 2x, or 3x Inverter.",
        "fa": "ظرفیت کل بانک باتری نسبت به توان نامی اینورتر (۱، ۱.۵، ۲ یا ۳ برابر اینورتر).",
    },
    "help_batt_crate": {
        "en": "Continuous discharge C-rate limit (e.g., 0.5C for LV LiFePO4, 0.8C-1.0C for HV LiFePO4).",
        "fa": "حداکثر نرخ تخلیه پیوسته مجاز باتری (معمولاً 0.5C برای ولتاژ پایین LV و 0.8C تا 1.0C برای ولتاژ بالا HV).",
    },
    "help_inv_surge": {
        "en": "Safe short-term overload factor for motor starting without tripping (typically 1.5x for hybrid inverters).",
        "fa": "ضریب ایمن اضافه‌بار کوتاه‌مدت اینورتر هنگام استارت موتور بدون تریپ شدن (معمولاً ۱.۵ برابر توان نامی).",
    },
    "help_inv_dcac": {
        "en": "Maximum allowed PV array kWp divided by Inverter kW to prevent heavy clipping (typically 1.20-1.25).",
        "fa": "حداکثر نسبت مجاز توان پنل (kWp) به توان اینورتر (kW) برای جلوگیری از کلیپینگ شدید (معمولاً ۱.۲۰ تا ۱.۲۵).",
    },
    "help_inv_full_peak": {
        "en": "Ensures the inverter can handle all selected appliances running simultaneously (running_kw / PF).",
        "fa": "تضمین می‌کند اینورتر بتواند ۱۰۰٪ بارهای انتخاب‌شده را در صورت روشن شدن هم‌زمان تحمل کند (running_kw / PF).",
    },
    "help_bank_sync": {
        "en": "Copy all loads in the current table into the reusable bank (keeps existing entries; adds (2), (3) if specs differ).",
        "fa": "کپی تمام بارهای جدول فعلی در بانک وسایل قابل استفاده مجدد (موارد قبلی حفظ می‌شوند و در صورت تفاوت مشخصات با شماره (2)، (3) ذخیره می‌شوند).",
    },
    "help_chk_vfd": {
        "en": "Adds a Full-Load Soft-Starter/VFD column capping motor starting surge (useful when surge drives inverter size).",
        "fa": "ستون سناریوی تمام‌بار با سافت‌استارتر/VFD را اضافه می‌کند تا جریان هجومی موتور محدود شود (مفید هنگام تعیین‌کنندگی هجومی موتور).",
    },
    "help_chk_ups": {
        "en": "Builds 3 to 4 independent Inverter + Battery (No PV) scenarios below the Solar scenarios.",
        "fa": "۳ تا ۴ سناریوی مستقل UPS (اینورتر + باتری بدون پنل خورشیدی) زیر جدول سناریوهای خورشیدی می‌سازد.",
    },

    # Tab 1 Manual Form Fields
    "f_appliance": {"en": "Appliance", "fa": "نام وسیله / مصرف‌کننده"},
    "f_appliance_ph": {"en": "e.g. Elevator 10kW or Split AC", "fa": "مثلاً آسانسور ۱۰ کیلووات یا کولر گازی"},
    "f_category": {"en": "Category", "fa": "دسته‌بندی"},
    "f_phase": {"en": "Phase", "fa": "فاز"},
    "f_qty": {"en": "Qty", "fa": "تعداد"},
    "f_power_w": {"en": "Power (W)", "fa": "توان (W)"},
    "f_hours": {"en": "Hours/Day", "fa": "ساعت/روز"},
    "f_window": {"en": "Usage Window", "fa": "بازه مصرف"},
    "f_surge": {"en": "Surge", "fa": "ضریب هجومی"},
    "f_critical": {"en": "Critical", "fa": "اضطراری (ATS)"},

    # Tab 2 Captions, Deltas & Warnings
    "t2_overview_cap": {
        "en": "Governing Inverter Criterion: **{driver}** | Connected Load: **{conn:.2f} kW** | Diversified: **{eff:.2f} kW** | System Peak w/ Surge: **{peak:.2f} kW** | Inverter Surge Cap ({sf:g}x): **{scap:.1f} kW** | {mppt_note}",
        "fa": "معیار تعیین‌کننده اینورتر: **{driver}** | بار متصل: **{conn:.2f} kW** | بار هم‌زمان: **{eff:.2f} kW** | پیک با هجومی: **{peak:.2f} kW** | سقف هجومی اینورتر ({sf:g}x): **{scap:.1f} kW** | {mppt_note}",
    },
    "t2_ups_mode_tag": {"en": "UPS / No-PV Mode", "fa": "حالت UPS (بدون پنل)"},
    "t2_warn_fixed_inv": {
        "en": "Fixed inverter rating ({inv:g} kW) is below calculated minimum ({min_kva:.2f} kVA driven by {driver}). Consider increasing the inverter size or setting Fixed Rating to 0 (Auto).",
        "fa": "ظرفیت ثابت انتخاب‌شده برای اینورتر ({inv:g} kW) کمتر از حداقل محاسباتی ({min_kva:.2f} kVA بر اساس {driver}) است. ظرفیت اینورتر را افزایش دهید یا روی 0 (خودکار) بگذارید.",
    },
    "t2_warn_motor_surge": {
        "en": "Single motor starting peak ({mpeak:.1f} kW) exceeds {sf:g}x surge capability of a {inv:g} kW inverter ({scap:.1f} kW): consider a larger inverter or soft-starter/VFD.",
        "fa": "پیک استارت سنگین‌ترین موتور ({mpeak:.1f} kW) از سقف تحمل هجومی {sf:g} برابری اینورتر {inv:g} kW ({scap:.1f} kW) بیشتر است؛ اینورتر بزرگ‌تر یا سافت‌استارتر/VFD در نظر بگیرید.",
    },
    "t2_d_surge_peak": {"en": "Surge Peak: {val:.2f} kW", "fa": "پیک هجومی: {val:.2f} kW"},
    "t2_d_min_calc": {"en": "Min calc: {val:.2f} kVA", "fa": "حداقل محاسباتی: {val:.2f} kVA"},
    "t2_na_nopv": {"en": "N/A (No PV)", "fa": "ندارد (بدون پنل)"},
    "t2_0kwp_ups": {"en": "0 kWp (UPS)", "fa": "0 kWp (UPS)"},
    "t2_cap_auto_str": {
        "en": "Auto Strings: **{ts}** (across {mppts} MPPTs)",
        "fa": "استرینگ خودکار: **{ts}** (روی {mppts} ورودی MPPT)",
    },
    "t2_cap_auto_pps": {
        "en": "Panels / String: **{pps}** (Valid Range: {nmin} to {nmax})",
        "fa": "پنل در هر استرینگ: **{pps}** (بازه مجاز: {nmin} تا {nmax})",
    },
    "t2_err_auto_str": {
        "en": "Auto stringing could not fit all {req} panels cleanly within current MPPT limits ({mppts} MPPTs x {max_s} strings, {nmin}-{nmax} panels/string). Select a larger inverter preset or adjust stringing manually.",
        "fa": "چیدمان خودکار نتوانست هر {req} پنل را داخل محدودیت MPPT فعلی ({mppts} MPPT × {max_s} استرینگ، {nmin} تا {nmax} پنل در استرینگ) جا دهد. اینورتر بزرگ‌تر انتخاب کنید یا چیدمان را دستی تنظیم کنید.",
    },
    "t2_d_dcac": {"en": "DC/AC: {val:.2f}", "fa": "نسبت DC/AC: {val:.2f}"},
    "t2_d_factor": {"en": "Factor x{val:.2f}", "fa": "ضریب فضا ×{val:.2f}"},
    "t2_d_voc": {"en": "Voc@{tmin:g}C: {voc:.1f}V", "fa": "Voc در {tmin:g}°C: {voc:.1f}V"},
    "t2_pcs": {"en": "{nmin}-{nmax} pcs", "fa": "{nmin}-{nmax} عدد"},

    # Tab 3 Captions, Deltas & Warnings (Matches user screenshot!)
    "t3_d_cloud_incl": {"en": "Incl. Cloud Buffer: +{val:.2f} kWh", "fa": "شامل ذخیره ابری: +{val:.2f} kWh"},
    "t3_d_ups_outage": {"en": "UPS Outage: {h:g}h", "fa": "قطعی UPS: {h:g} ساعت"},
    "t3_d_discharge": {"en": "Discharge: {val:.1f} kW", "fa": "تخلیه پیوسته: {val:.1f} kW"},
    "t3_cap_breakdown": {
        "en": "Sizing Breakdown -> Energy: **{e:.2f} kWh** | Backup Peak C-Rate ({pk:.2f} kW @ {cr:g}C): **{pw:.2f} kWh** | Inverter Ratio ({rm:g}x of {inv:g} kW): **{ir:.2f} kWh**",
        "fa": "جزئیات سایزینگ باتری ← معیار انرژی: **{e:.2f} kWh** | معیار C-Rate پیک بکاپ ({pk:.2f} kW در {cr:g}C): **{pw:.2f} kWh** | نسبت اینورتر ({rm:g} برابر {inv:g} kW): **{ir:.2f} kWh**",
    },
    "t3_d_backed_day": {"en": "Backed Day: {val:.2f} kWh", "fa": "روز تحت پوشش: {val:.2f} kWh"},
    "t3_d_gen_vs_need": {"en": "Gen {gen:.1f} vs Need {need:.1f}", "fa": "تولید {gen:.1f} در برابر نیاز {need:.1f}"},
    "t3_d_charge_at": {"en": "@ ~{val:.1f} kW", "fa": "با توان ~{val:.1f} kW"},
    "t3_warn_pv_deficit": {
        "en": "PV daily generation ({gen:.1f} kWh/day) is below Daytime Load + Battery Recharge requirement ({need:.1f} kWh/day). In Off-Grid mode or extended outages, the battery may not recharge to 100% from solar alone; consider adding PV panels or using grid assist.",
        "fa": "تولید روزانه پنل‌های خورشیدی ({gen:.1f} kWh/روز) کمتر از مجموع مصرف روزانه + انرژی لازم برای شارژ مجدد باتری ({need:.1f} kWh/روز) است. در حالت آف‌گرید یا قطعی‌های طولانی، باتری صرفاً با خورشید به ۱۰۰٪ شارژ نمی‌رسد؛ افزودن پنل یا استفاده از کمک برق شهر (Grid Assist) توصیه می‌شود.",
    },
    "t3_cap_multiday": {
        "en": "Multi-day / >12h autonomy reserve ({h:g}h total) adds **+{val:.2f} kWh** beyond the single-night profile.",
        "fa": "ذخیره پشتیبانی بیش از ۱۲ ساعت / چندروزه (کل {h:g} ساعت) معادل **+{val:.2f} kWh** به پروفیل یک‌شبه اضافه کرده است.",
    },
    "t3_warn_batt_small": {
        "en": "Selected package ({gross:.1f} kWh gross / {usable:.1f} kWh usable AC) is smaller than full {h:g}h backup energy need ({need:.1f} kWh gross). Estimated autonomy at {pk:.1f} kW backup peak: ~{aut:.1f} hours.",
        "fa": "ظرفیت پکیج انتخابی ({gross:.1f} kWh کل / {usable:.1f} kWh قابل استفاده AC) کمتر از نیاز انرژی کامل {h:g} ساعت پشتیبانی ({need:.1f} kWh کل) است. دوام تخمینی در پیک بار اضطراری {pk:.1f} kW حدود {aut:.1f} ساعت خواهد بود.",
    },
    "t3_info_crate": {
        "en": "Note: At {cr:g}C continuous discharge, a {gross:.1f} kWh battery delivers up to {cont:.1f} kW continuously (sufficient for {pk:.1f} kW backup peak, but below the {inv:g} kW inverter max rating). Select a higher Inverter Ratio or higher C-rate battery if full inverter load on battery is required.",
        "fa": "نکته: با نرخ تخلیه پیوسته {cr:g}C، بانک باتری {gross:.1f} kWh حداکثر {cont:.1f} kW توان پیوسته می‌دهد (برای پیک بار اضطراری {pk:.1f} kW کافی است، اما کمتر از سقف {inv:g} kW اینورتر است). در صورت نیاز به کشیدن کل توان اینورتر از باتری، نسبت باتری یا C-Rate بالاتر انتخاب کنید.",
    },

    # Tab 4
    "t4_err_unassigned": {"en": "Unassigned / Pin conflict loads: {items}", "fa": "بارهای تخصیص‌نیافته / تداخل قفل فاز و کنتور: {items}"},

    # Tab 6 Messages & UPS Captions
    "t6_no_heavy_info": {
        "en": "No heavy or optional loads are currently selected for comparison. Pick one or more appliances above (e.g., Chiller, Elevator, Split ACs, or Jet Pump) to compare Optimized vs. Full-Load impact.",
        "fa": "در حال حاضر هیچ بار سنگین یا اختیاری برای مقایسه انتخاب نشده است. یک یا چند وسیله (مثل چیلر، آسانسور، کولر گازی یا پمپ) را در کادر بالا انتخاب کنید تا اثر حذف آن‌ها مقایسه شود.",
    },
    "t6_save_a_vs_b": {
        "en": "Keeping {loads} on Grid-Only (Scenario A) reduces inverter size by **{inv:g} kW** and battery capacity by **{batt:.1f} kWh** compared to Full DOL (Scenario B).",
        "fa": "نگه داشتن بارهای ({loads}) صرفاً روی برق شهر (سناریو A)، ظرفیت اینورتر را **{inv:g} kW** و بانک باتری را **{batt:.1f} kWh** نسبت به حالت تمام‌بار (سناریو B) کاهش می‌دهد.",
    },
    "t6_save_vfd": {
        "en": "Adding a Soft-Starter / VFD (Scenario C, Surge <= {cap:g}x) cuts the Full-Load inverter requirement by **{inv:g} kW** compared to Direct-On-Line starting (Scenario B).",
        "fa": "افزودن سافت‌استارتر / VFD (سناریو C با سقف هجومی ≤ {cap:g}x)، ظرفیت اینورتر تمام‌بار را **{inv:g} kW** نسبت به راه‌اندازی مستقیم (سناریو B) کاهش می‌دهد.",
    },
    "t6_vfd_same": {
        "en": "Soft-Starter / VFD (Scenario C) lowers motor starting surge, but Full-Load inverter rating stays unchanged because **{driver}** (not motor surge) is the governing sizing limit.",
        "fa": "سافت‌استارتر / VFD (سناریو C) جریان هجومی استارت موتور را کاهش می‌دهد، اما ظرفیت نهایی اینورتر تمام‌بار تغییر نمی‌کند چون معیار حاکم **{driver}** است نه هجومی موتور.",
    },
    "t6_ups_cap": {
        "en": "Grid-charged backup options with zero PV panels: Economy Essential ({sh:g}h), Comfort Essential ({lh:g}h), and Full-Load ({sh:g}h){vfd_part}",
        "fa": "گزینه‌های برق اضطراری شارژ از شبکه بدون پنل خورشیدی: اقتصادی ضروری ({sh:g} ساعت)، آسایش ضروری ({lh:g} ساعت) و تمام‌بار ({sh:g} ساعت){vfd_part}",
    },
    "t6_ups_vfd_part": {
        "en": " with optional Soft-Starter/VFD (<= {cap:g}x).",
        "fa": " به همراه سناریوی سافت‌استارتر/VFD (≤ {cap:g}x).",
    },
    "t6_d_base_a": {"en": "Auto Baseline (A)", "fa": "مرجع خودکار (A)"},
    "t6_d_man_vs_a": {"en": "Manual {delta} vs A", "fa": "دستی ({delta} نسبت به A)"},
    "t6_d_man_eq_a": {"en": "Manual (= A)", "fa": "دستی (برابر A)"},
    "t6_d_vs_a": {"en": "{delta} vs A", "fa": "{delta} نسبت به A"},
    "t6_d_eq_a": {"en": "Same Inv. as A", "fa": "هم‌ظرفیت با A"},
    "t6_d_base_ups": {"en": "Baseline UPS", "fa": "مرجع UPS-1"},
    "t6_d_vs_ups1": {"en": "{dinv} / {dbatt} vs UPS-1", "fa": "{dinv} | {dbatt} نسبت به UPS-1"},

    # Tab 7 Messages & Captions
    "t7_info_summary": {
        "en": "**Proposal Source:** {src}  |  **Inverter:** {inv:g} kW ({ph}, Surge Cap: {scap:.1f} kW)  |  **Battery:** {batt:.1f} kWh ({ah:.0f} Ah @ {bv:g}V, Usable AC: {usable:.1f} kWh, Autonomy: ~{aut:.1f}h)  |  **PV Array:** {pv_part}",
        "fa": "**منبع مشخصات پروپوزال:** {src}  |  **اینورتر:** {inv:g} kW ({ph}، سقف هجومی: {scap:.1f} kW)  |  **باتری:** {batt:.1f} kWh ({ah:.0f} Ah در {bv:g}V، قابل استفاده AC: {usable:.1f} kWh، دوام: ~{aut:.1f} ساعت)  |  **آرایه پنل:** {pv_part}",
    },
    "t7_pv_part": {
        "en": "{n} x {pw:g}W = {kwp:.2f} kWp ({ts}x{pps} str, DC/AC: {dcac:.2f}, Gen: ~{gmin:.0f}-{gmax:.0f} kWh/d, Pergola Roof: ~{perg:.0f} m2)",
        "fa": "{n} × {pw:g}W = {kwp:.2f} kWp ({ts}×{pps} استرینگ، DC/AC: {dcac:.2f}، تولید: ~{gmin:.0f} تا {gmax:.0f} kWh/روز، بام پرگولا: ~{perg:.0f} m²)",
    },
    "t7_src_manual": {"en": "Company Proposal (Manual) — Synced with Tab 6 & Full BoS Recalculated", "fa": "پیشنهاد شرکت (دستی) — همگام با تب ۶ با بازمحاسبه کامل BoS"},
    "t7_src_auto": {"en": "Auto-Locked to {base}", "fa": "قفل خودکار روی {base}"},
    "t7_mppt_chk": {"en": "Proposal MPPT Check: {msg}", "fa": "کنترل MPPT پروپوزال: {msg}"},
    "t7_cap_mppt": {"en": "Recalculated MPPT Stringing:", "fa": "استرینگ‌بندی MPPT بازمحاسبه‌شده:"},
    "t7_cap_cables": {"en": "Recalculated Cables (DC, Battery & AC Feeder):", "fa": "کابل‌های بازمحاسبه‌شده (DC، باتری و فیدر AC):"},
    "t7_cap_prot": {"en": "Recalculated Protection Devices (Breakers, RCDs & SPDs):", "fa": "تجهیزات حفاظتی بازمحاسبه‌شده (فیوزها، RCD و برق‌گیرها):"},
    "t7_stale_docx": {
        "en": "Inputs changed since last generation. Click 'Generate / Refresh Technical Proposal' to update the file.",
        "fa": "ورودی‌ها پس از آخرین تولید تغییر کرده‌اند. برای به‌روزرسانی فایل دوباره روی دکمه تولید پروپوزال کلیک کنید.",
    },

    # Tab 8 Captions & Warnings
    "t8_cap_sc_sheet": {
        "en": "Included as a dedicated 'Scenario Comparison' worksheet in the exported Excel audit report.",
        "fa": "به‌عنوان شیت مجزای «مقایسه سناریوها» در گزارش اکسل خروجی قرار می‌گیرد.",
    },
    "t8_cap_ups_sheet": {
        "en": "Included as a dedicated 'UPS Scenarios (No PV)' worksheet in the exported Excel audit report.",
        "fa": "به‌عنوان شیت مجزای «سناریوهای UPS» در گزارش اکسل خروجی قرار می‌گیرد.",
    },
    "t8_warn_nompl": {
        "en": "PNG chart rendering requires 'matplotlib' and 'pillow' in requirements.txt. Native Excel charts will still be exported.",
        "fa": "رندر نمودارهای PNG نیازمند نصب matplotlib و pillow در requirements.txt است. نمودارهای بومی اکسل همچنان خروجی گرفته می‌شوند.",
    },
    "t8_stale_charts": {
        "en": "Inputs changed since charts were generated. Click 'Generate / Refresh Visual Engineering Charts' to update.",
        "fa": "ورودی‌ها پس از آخرین تولید نمودار تغییر کرده‌اند. برای به‌روزرسانی روی دکمه تولید نمودارها کلیک کنید.",
    },
    "t8_stale_xl": {
        "en": "Inputs changed since last export. Click 'Generate / Refresh Engineering Audit Report' to update the file.",
        "fa": "ورودی‌ها پس از آخرین خروجی اکسل تغییر کرده‌اند. برای به‌روزرسانی دوباره روی تولید گزارش اکسل کلیک کنید.",
    },

    # Cloud Sidebar Messages
    "cl_proj_ph": {"en": "e.g. Darbandi_NorthTehran_4Unit", "fa": "مثلاً Darbandi_NorthTehran_4Unit"},
    "cl_warn_exists": {
        "en": "Project '{name}' already exists in Cloud. Rename it to save separately, or confirm overwrite below.",
        "fa": "پروژه «{name}» از قبل در کلاد وجود دارد. برای ذخیره جداگانه نام را تغییر دهید یا تیک جایگزینی زیر را بزنید.",
    },
    "cl_warn_empty": {"en": "Enter a project name before saving.", "fa": "پیش از ذخیره، یک نام برای پروژه وارد کنید."},
    "cl_ok_saved": {"en": "Saved '{name}' to cloud.", "fa": "پروژه «{name}» با موفقیت در کلاد ذخیره شد."},
    "cl_err_save": {"en": "Save failed: {exc}", "fa": "خطا در ذخیره‌سازی: {exc}"},
    "cl_cap_upd": {"en": "Updated (UTC): {ts}", "fa": "آخرین ویرایش (UTC): {ts}"},
    "cl_err_notfound": {"en": "Project record not found or payload is invalid.", "fa": "رکورد پروژه یافت نشد یا ساختار فایل نامعتبر است."},
    "cl_err_load": {"en": "Load failed: {exc}", "fa": "خطا در بارگذاری پروژه: {exc}"},
    "cl_ok_del": {"en": "Deleted '{name}'.", "fa": "پروژه «{name}» حذف شد."},
    "cl_err_del": {"en": "Delete failed: {exc}", "fa": "خطا در حذف پروژه: {exc}"},
    "cl_cap_empty": {"en": "No saved projects in cloud database yet.", "fa": "هنوز پروژه‌ای در دیتابیس کلاد ذخیره نشده است."},
    "cl_info_nocfg": {
        "en": "Cloud DB not configured yet. Add SUPABASE_URL and SUPABASE_KEY in Streamlit Cloud Settings -> Secrets.",
        "fa": "دیتابیس کلاد هنوز تنظیم نشده است. مقادیر SUPABASE_URL و SUPABASE_KEY را در بخش Secrets تنظیمات Streamlit Cloud وارد کنید.",
    },
    "cl_err_json": {"en": "Invalid JSON file: {exc}", "fa": "فایل JSON نامعتبر است: {exc}"},
}


# ==============================================================================
# 4. OPTION / ENUM DISPLAY FORMATTERS (INTERNAL VALUES STAY ENGLISH!)
# ==============================================================================
OPTION_LABELS_FA: dict[str, str] = {
    # Navigation Tabs
    "1. Loads & Meters": "۱. بارها و کنتورها",
    "2. PV, MPPT & Roof": "۲. پنل، MPPT و بام",
    "3. Battery & Day/Night": "۳. باتری و تراز شبانه‌روز",
    "4. Meters & 3-Phase": "۴. کنتورها و سه‌فاز",
    "5. Cables & Protection": "۵. کابل و حفاظت (BoS)",
    "6. Scenario Comparison": "۶. مقایسه سناریوها",
    "7. Proposal (DOCX)": "۷. پروپوزال (Word)",
    "8. Technical Reports": "۸. گزارش فنی و اکسل",

    # System Modes
    "Hybrid (Backup Critical Loads)": "هیبرید (پشتیبانی بارهای اضطراری + خورشیدی)",
    "Off-Grid (All Loads)": "آف‌گرید مستقل (تمام بارها بدون برق شهر)",
    "Backup Only / UPS (No PV)": "فقط پشتیبان / UPS (بدون پنل خورشیدی)",
    "On-Grid (No Battery)": "متصل به شبکه / On-Grid (بدون باتری)",

    # Battery Sizing Modes
    "Auto Max (Energy + C-Rate + Inv. Ratio)": "حداکثر خودکار (انرژی + C-Rate + نسبت اینورتر)",
    "Direct Inverter Ratio Package (1x / 1.5x / 2x / 3x)": "پکیج مستقیم بر اساس نسبت اینورتر (1x / 1.5x / 2x / 3x)",

    # Inverter Ratio Profiles
    "1x Inverter (Emergency)": "۱ برابر اینورتر (اضطراری)",
    "1.5x Inverter (Cautious)": "۱.۵ برابر اینورتر (اقتصادی)",
    "2x Inverter (Standard)": "۲ برابر اینورتر (استاندارد)",
    "3x Inverter (Heavy User)": "۳ برابر اینورتر (مصرف سنگین)",
    "Energy & C-Rate Only (No Inv. Lock)": "فقط بر اساس انرژی و C-Rate (بدون قفل نسبت)",

    # Usage Windows
    "Day Only (PV)": "فقط روز (خورشیدی)",
    "Mixed (Day + Evening)": "ترکیبی (روز + عصر)",
    "Evening (18-24)": "عصر و سرشب (۱۸ تا ۲۴)",
    "Overnight (18-06)": "کل شب (۱۸ تا ۰۶)",
    "24h Base (Day + Night)": "پایه ۲۴ ساعته (شب و روز)",

    # Appliance Bank Sort Modes
    "Content Type (HVAC / Motors / Kitchen / Lighting / Base)": "بر اساس نوع بار (تهویه / موتورها / آشپزخانه / روشنایی)",
    "Alphabetical (A -> Z)": "بر اساس حروف الفبا (A -> Z)",
    "Power (W) - High to Low": "بر اساس توان (از بیشترین به کمترین وات)",
    "Category + Power (W)": "بر اساس دسته‌بندی + توان (وات)",

    # Appliance Bank Content Groups
    "All Content Groups": "همه گروه‌های محتوایی",
    "HVAC & Cooling": "تهویه و سرمایش",
    "Motors, Pumps & Elevator": "موتورها، پمپ‌ها و آسانسور",
    "Kitchen & Refrigeration": "آشپزخانه و یخچال",
    "Lighting & Media": "روشنایی و صوتی‌تصویری",
    "Base & General": "پایه و عمومی",

    # Categories
    "Building": "ساختمان",
    "Rooms": "واحدها / اتاق‌ها",
    "Outdoor": "محوطه و حیاط",
    "Pool": "استخر",
    "Parking": "پارکینگ",
    "HVAC": "تهویه (HVAC)",
    "BoilerRoom": "موتورخانه",
    "Common": "مشاعات",
    "Other": "سایر",
    "Auto": "خودکار",
    # Proposal Visual Themes
    "color_hatched": "رنگی + هاشور مناسب چاپ سیاه‌وسفید (پیشنهادی)",
    "color": "رنگی استاندارد (نمایش دیجیتال و چاپ رنگی)",
    "bw_hatched": "سیاه‌وسفید هاشوری (اقتصادی چاپ لیزری)",
}


def t(key: str, lang: str = "en", **kwargs) -> str:
    """Look up translated UI string with safe fallback to English."""
    entry = TEXTS.get(key)
    if not entry:
        return key
    raw = entry.get(lang, entry.get("en", key))
    if kwargs:
        try:
            return raw.format(**kwargs)
        except Exception:
            return raw
    return raw


def opt_label(value: str, lang: str = "en") -> str:
    """Format an internal English option value for display in the active language."""
    if lang != "fa":
        return str(value)
    return OPTION_LABELS_FA.get(str(value), str(value))


# ==============================================================================
# 5. ENGINE OUTPUT DATAFRAME & TEXT LOCALIZATION (ZERO IMPACT ON CALCULATIONS)
# ==============================================================================
_COL_MAP_FA: dict[str, str] = {
    # Common & Loads
    "Select": "انتخاب",
    "Appliance": "وسیله / مصرف‌کننده",
    "Category": "دسته",
    "Load Phase": "فاز",
    "Qty": "تعداد",
    "Power (W)": "توان (W)",
    "Hours/Day": "ساعت/روز",
    "Usage Window": "بازه مصرف",
    "Backup Max Hours": "سقف بکاپ (ساعت)",
    "Surge": "هجومی",
    "Critical": "اضطراری (ATS)",
    "Pin Meter": "قفل کنتور",
    "Pin Phase": "قفل فاز",
    # Meters & Phases
    "Meter": "کنتور",
    "Phase": "فاز",
    "Amps": "آمپر",
    "ATS": "کلید ATS",
    "Type": "نوع",
    "Assigned (kW)": "بار تخصیص‌یافته (kW)",
    "Peak Phase (A)": "پیک جریان فاز (A)",
    "Total Util (%)": "درصد اشغال کل (٪)",
    "Imbalance": "نامتعادلی",
    "Min Inverter (Unbal./Surge)": "حداقل اینورتر (نامتعادلی/هجومی)",
    "Status": "وضعیت",
    "Load (kW)": "بار پیوسته (kW)",
    "Peak w/ Surge (kW)": "پیک با هجومی (kW)",
    "Current (A)": "جریان (A)",
    "Breaker Limit (A)": "فیوز کنتور (A)",
    "Inv Phase Cap (kW)": "سقف فاز اینورتر (kW)",
    "Breaker Util (%)": "درصد اشغال فیوز (٪)",
    "Assigned Loads": "بارهای متصل به این فاز",
    # MPPT
    "MPPT": "ورودی MPPT",
    "Strings": "استرینگ",
    "Panels / String": "پنل/استرینگ",
    "DC Power (kWp)": "توان DC (kWp)",
    "Cold Voc (V)": "Voc سرد (V)",
    "Hot Vmp (V)": "Vmp گرم (V)",
    "Imp (A)": "جریان Imp (A)",
    "Isc (A)": "جریان Isc (A)",
    # Cables & Protection
    "Circuit": "مدار",
    "Voltage": "ولتاژ",
    "Design Current (A)": "جریان طراحی (A)",
    "Length (m)": "طول (متر)",
    "Recommended Cable": "کابل پیشنهادی",
    "Cable Ampacity (A)": "ظرفیت جریان‌دهی کابل (A)",
    "Actual VD (%)": "افت ولتاژ واقعی (٪)",
    "VD Limit (%)": "حد مجاز افت ولتاژ (٪)",
    "Device": "تجهیز حفاظتی",
    "Location": "محل نصب",
    "Specification": "مشخصات فنی",
    "Notes": "توضیحات",
    # Scenarios & Simultaneous
    "Design Metric": "شاخص مهندسی",
    "Operating Condition (Simultaneous Load)": "شرایط بهره‌برداری (بار هم‌زمان در قطعی برق)",
    "Real Load (kW / kVA)": "توان واقعی لحظه‌ای (kW / kVA)",
    # Detailed Audit Trail
    "Section": "بخش",
    "Parameter": "پارامتر طراحی",
    "Engineering Formula": "فرمول مهندسی",
    "Substituted Calculation": "محاسبه عددی جایگذاری‌شده",
    "Result": "نتیجه نهایی",
    "Engineering Note / Check": "کنترل و توضیح مهندسی",
}

_METRIC_ROW_FA: dict[str, str] = {
    "Proposed Commercial Inverter (kW)": "اینورتر استاندارد پیشنهادی (kW)",
    "Installed PV Array": "آرایه پنل خورشیدی نصب‌شده",
    "Recommended Battery Capacity": "ظرفیت پیشنهادی بانک باتری",
    "Daily Energy Consumption (kWh/d)": "مصرف انرژی روزانه (kWh/d)",
    "PV Daily Generation & DC/AC": "تولید روزانه خورشیدی و نسبت DC/AC",
    "Required Roof Area (m2)": "مساحت بام موردنیاز (m²)",
    "Connected / Diversified Load (kW)": "توان متصل کل / توان هم‌زمان (kW)",
    "System Peak w/ Surge (kW)": "پیک توان سیستم با جریان هجومی (kW)",
    "Inverter Governing Criterion": "معیار تعیین‌کننده ظرفیت اینورتر",
    "Battery Governing Criterion": "معیار تعیین‌کننده ظرفیت باتری",
    "Battery Energy vs. 1.5x / 2x Inv.": "مقایسه انرژی باتری با ۱.۵ و ۲ برابر اینورتر",
    "Day / Evening(18-24) / Late(00-06)": "تفکیک روز / عصر(۱۸-۲۴) / بامداد(۰۰-۰۶)",
    "PV Day + Recharge Balance": "تراز تولید خورشیدی (مصرف روز + شارژ شب)",
    "MPPT String Layout Status": "وضعیت چیدمان استرینگ‌های MPPT",
    "System Architecture": "معماری سیستم",
    "Outage Duration Covered (h)": "مدت قطعی تحت پوشش (ساعت)",
    "Outage Energy Need (Raw AC)": "انرژی خام موردنیاز در قطعی (AC)",
    "Est. Grid Recharge Time": "زمان تخمینی شارژ مجدد از برق شهر",
}

_AUDIT_SECTION_FA: dict[str, str] = {
    "1. Site & Performance Ratio": "۱. اقلیم سایت و راندمان کل (PR)",
    "2. Load & Peak Analysis": "۲. تحلیل بار و پیک توان",
    "3. Backup Energy Split": "۳. تفکیک انرژی پشتیبانی (بکاپ)",
    "4. PV Array & MPPT": "۴. آرایه خورشیدی، MPPT و بام",
    "5. Inverter Sizing (6 Criteria)": "۵. سایزینگ اینورتر (۶ معیار مهندسی)",
    "6. Battery Bank Sizing": "۶. سایزینگ بانک باتری",
    "7. Cables & Protection (BoS)": "۷. کابل‌کشی و تجهیزات حفاظتی (BoS)",
    "8. Scenario Comparison": "۸. خلاصه مقایسه سناریوها",
}

_AUDIT_PARAM_FA: dict[str, str] = {
    "Project Profile & Architecture": "پروفیل پروژه و معماری سیستم",
    "System Performance Ratio (PR)": "ضریب عملکرد کل سیستم (PR)",
    "Extreme Cell Operating Temperatures": "دمای حدی کارکرد سلول خورشیدی",
    "Total Connected Active Power (P_conn)": "مجموع توان اکتیو متصل (P_conn)",
    "Diversified Continuous Power (P_eff)": "توان پیوسته هم‌زمان (P_eff)",
    "System Peak Power with Motor Surge": "پیک توان سیستم با استارت موتور",
    "Total Daily Energy Demand (E_daily)": "کل انرژی مصرفی روزانه (E_daily)",
    "Raw AC Battery Energy Need (E_batt,raw)": "انرژی AC خام موردنیاز باتری",
    "Theoretical Required PV Array (P_pv,req)": "توان تئوری آرایه خورشیدی موردنیاز",
    "Installed / Proposed PV Array & Yield": "آرایه نصب‌شده / پیشنهادی و تولید روزانه",
    "String Voltage Window (Cold Voc / Hot Vmp)": "پنجره ولتاژ استرینگ (Voc سرد / Vmp گرم)",
    "Required Roof Footprint (Flat Rows vs. Pergola)": "فضای بام موردنیاز (ردیف تخت در برابر پرگولا)",
    "Criterion 1 — Diversified Continuous Load": "معیار ۱ — بار پیوسته هم‌زمان",
    "Criterion 2 — Full Connected Peak Floor": "معیار ۲ — کف پیک ۱۰۰٪ بار متصل",
    "Criterion 3 — System Surge Peak": "معیار ۳ — پیک هجومی سیستم",
    "Criterion 4 — Heaviest Single Motor Starting": "معیار ۴ — استارت سنگین‌ترین موتور",
    "Criterion 5 — 3-Phase Unbalance / Per-Phase Surge": "معیار ۵ — نامتعادلی و هجومی تک‌فاز در سه‌فاز",
    "Criterion 6 — PV Array DC/AC Headroom": "معیار ۶ — ظرفیت نسبت DC/AC پنل‌ها",
    "Governing Minimum & Final Commercial Inverter": "حداقل حاکم و اینورتر استاندارد نهایی",
    "Criterion A — Night / Outage Energy Autonomy": "معیار A — انرژی شبانه / قطعی برق",
    "Criterion B — Continuous Discharge C-Rate Limit": "معیار B — محدودیت نرخ تخلیه پیوسته (C-Rate)",
    "Criterion C — Inverter-to-Battery Ratio Package": "معیار C — نسبت پکیج باتری به اینورتر",
    "Final Battery Bank, Ah & Estimated Autonomy": "بانک باتری نهایی، آمپرساعت و دوام تخمینی",
    "DC & AC Voltage Drop + Breaker Coordination Rules": "قواعد افت ولتاژ DC/AC و هماهنگی فیوز و کابل",
}

_SHEET_NAME_FA: dict[str, str] = {
    "Design Summary": "خلاصه طراحی و فرمول‌ها",
    "Visual Charts": "نمودارهای مهندسی",
    "Scenario Comparison": "مقایسه سناریوها",
    "Simultaneous Load Check": "چک توان هم‌زمان",
    "UPS Scenarios (No PV)": "سناریوهای UPS",
    "Loads & PinLock": "فهرست بارها",
    "MPPT Stringing": "استرینگ‌بندی MPPT",
    "Meters & Phases": "کنتورها و فازها",
    "Per-Phase (R-S-T)": "توزیع تک‌تک فازها",
    "Cables": "سایزینگ کابل‌ها",
    "Protection (BoS)": "تجهیزات حفاظتی",
}


def localize_sheet_name(name: str, lang: str = "en") -> str:
    if lang != "fa":
        return name[:31]
    return _SHEET_NAME_FA.get(name, name)[:31]


def localize_scenario_col(col_name: str, lang: str = "en") -> str:
    if lang != "fa":
        return col_name
    s = str(col_name)
    if s in _COL_MAP_FA:
        return _COL_MAP_FA[s]
    if s.startswith("Scenario A:"):
        return "سناریو A: بهینه (بار سنگین روی شبکه)"
    if s.startswith("Scenario B:"):
        return "سناریو B: تمام بار (راه‌اندازی مستقیم DOL)"
    if s.startswith("Scenario C:"):
        m = re.search(r"<= ([0-9.]+x)", s)
        cap = m.group(1) if m else "1.5x"
        return f"سناریو C: تمام بار (سافت‌استارتر/VFD ≤ {cap})"
    if s.startswith("Company Proposal"):
        return "پیشنهاد شرکت (مشخصات دستی)"
    if s.startswith("UPS-1:"):
        m = re.search(r"\(([^)]+)\)", s)
        h = m.group(1) if m else ""
        return f"UPS-1: اقتصادی ضروری ({h})"
    if s.startswith("UPS-2:"):
        m = re.search(r"\(([^)]+)\)", s)
        h = m.group(1) if m else ""
        return f"UPS-2: آسایش ضروری ({h})"
    if s.startswith("UPS-3:"):
        m = re.search(r"\(([^)]+)\)", s)
        h = m.group(1) if m else ""
        return f"UPS-3: تمام بار DOL ({h})"
    if s.startswith("UPS-4:"):
        m = re.search(r"\(([^)]+)\)", s)
        h = m.group(1) if m else ""
        return f"UPS-4: تمام بار سافت‌استارتر ({h})"
    return s


def localize_text_snippet(text: str, lang: str = "en") -> str:
    """Translate known status badges, sizing drivers, and BoS phrases cleanly into Persian."""
    if lang != "fa":
        return str(text)
    s = str(text)
    exact_map = {
        "OK": "مطلوب (OK)",
        "Unused": "آزاد (رزرو)",
        "Feasible": "قابل اجرا (OK)",
        "Check MPPT Limits": "نیازمند بررسی سقف MPPT",
        "Yes": "بله",
        "No": "خیر",
        "Auto": "خودکار",
        "None": "ندارد",
        "None (On-Grid)": "ندارد (متصل به شبکه)",
        "None (UPS / Grid Charged)": "ندارد (UPS / شارژ از شبکه)",
        "N/A (No PV)": "ندارد (بدون پنل)",
        "N/A (Grid Charged)": "شارژ از شبکه",
        "0 kWh/d (No PV)": "۰ کیلووات‌ساعت (بدون پنل)",
        "Inv Phase Overload": "اضافه‌بار فاز اینورتر",
        "Inv Total Overload": "اضافه‌بار کل اینورتر",
        "Breaker Overload": "اضافه‌بار فیوز کنتور",
        "High Imbalance": "نامتعادلی بالای فازها",
        "Diversified Continuous Load": "بار پیوسته هم‌زمان",
        "Full Connected Peak Floor": "کف پیک ۱۰۰٪ بار متصل",
        "3-Phase Unbalance / Per-Phase Surge": "نامتعادلی و هجومی تک‌فاز در سه‌فاز",
        "3P Unbalance / Phase Surge": "نامتعادلی و هجومی فاز در سه‌فاز",
        "Night/Outage Energy Autonomy": "انرژی شبانه / قطعی برق",
        "Night/Outage Energy": "انرژی شبانه / قطعی برق",
        "Manual Spec (Company Proposal)": "مشخصات دستی (پیشنهاد شرکت)",
        "Manual Spec (OK >= Min Calc)": "مشخصات دستی (مطلوب ≥ حداقل محاسباتی)",
        "On-Grid (No Battery)": "متصل به شبکه (بدون باتری)",
        "PV String DC (Per String)": "کابل DC استرینگ PV (هر استرینگ)",
        "Battery to Inverter DC": "کابل DC باتری به اینورتر",
        "Inverter AC Output / Feeder": "کابل AC خروجی / فیدر اینورتر",
        "DC String Fuse (gPV)": "فیوز DC استرینگ (gPV)",
        "Battery DC Breaker / NH Fuse": "کلید/فیوز DC باتری",
        "AC RCD (Inverter Feeder)": "محافظ جان AC (سمت فیدر اینورتر)",
        "AC RCD (Load / Backup)": "محافظ جان AC (سمت بار اضطراری)",
        "DC Combiner / String Input": "تابلوی کمباینر DC / ورودی استرینگ",
        "Each Active MPPT Input": "ورودی هر MPPT فعال",
        "Between Battery Bank & Inverter": "بین بانک باتری و اینورتر",
        "AC Distribution / Inverter Output": "تابلوی توزیع AC / خروجی اینورتر",
        "Grid / Inverter AC Side": "سمت شبکه / AC اینورتر",
        "Critical Loads / EPS Sub-Panel": "تابلوی بارهای اضطراری (EPS)",
        "Main AC Distribution Panel": "تابلوی اصلی توزیع AC",
        "Inverter Continuous / Per-Phase Cap (33%-50%)": "توان پیوسته اینورتر / سقف هر فاز (۳۳٪ تا ۵۰٪)",
        "1. Essential / Base Only (Diversified)": "۱. فقط بارهای ضروری / پایه (هم‌زمان)",
        "2. Base Loads at 100% Simultaneous": "۲. بارهای پایه در ۱۰۰٪ هم‌زمانی مطلق",
        "6. Full Simultaneous Peak (Base + All Active Heavy Loads)": "۶. حداکثر هم‌زمانی کامل (پایه + همه بارهای سنگین فعال)",
        "See 'Cables' & 'Protection (BoS)' sheets": "در شیت‌های «کابل‌ها» و «تجهیزات حفاظتی» ببینید",
    }
    if s in exact_map:
        return exact_map[s]

    # Dynamic pattern translations
    repls = [
        ("OK (", "پاسخگو ("),
        ("— High Margin)", "— حاشیه بالا)"),
        ("Managed (", "مدیریت‌شده ("),
        ("— Near Limit)", "— نزدیک سقف)"),
        ("Tight (", "لبِ مرز ("),
        ("— Surge Risk)", "— ریسک هجومی)"),
        ("OVERLOAD (", "اضافه‌بار ("),
        ("— Trips)", "— قطع می‌شود)"),
        ("3. Diversified Base + ", "۳. بار پایه هم‌زمان + "),
        ("4. Diversified Base + All ", "۴. بار پایه هم‌زمان + همه "),
        ("Heavy ACs Active", "کولر گازی سنگین روشن"),
        ("Heavy ACs Simultaneous", "کولرهای گازی هم‌زمان"),
        ("5. Base + Heavy ACs + Other Optional", "۵. بار پایه + کولرهای گازی + سایر بارهای اختیاری"),
        ("Fixed Roof Cap; Req:", "قفل دستی بام؛ نیاز تئوری:"),
        ("Manual | Min:", "دستی | حداقل:"),
        ("Min:", "حداقل:"),
        ("Motor Max:", "پیک موتور:"),
        ("PV DC/AC Headroom", "نسبت DC/AC پنل"),
        ("PV Array DC/AC Headroom", "نسبت DC/AC آرایه پنل"),
        ("Installed PV DC/AC", "نسبت DC/AC نصب‌شده"),
        ("System Surge Peak", "پیک هجومی سیستم"),
        ("Heavy Motor Starting", "استارت موتور سنگین"),
        ("Direct Package", "پکیج مستقیم"),
        ("C-Rate Floor", "کف C-Rate باتری"),
        ("Backup Load C-Rate", "نرخ تخلیه C-Rate بار بکاپ"),
        ("Inverter Ratio", "نسبت باتری به اینورتر"),
        ("Inv. Ratio", "نسبت اینورتر"),
        ("Fixed User/Preset Rating", "ظرفیت ثابت انتخابی کاربر"),
        ("Manual Spec (Below Min", "مشخصات دستی (کمتر از حداقل"),
        ("Hybrid (Backup Critical Loads)", "هیبرید (پشتیبانی اضطراری)"),
        ("Off-Grid (All Loads)", "آف‌گرید (کل بارها)"),
        ("Backup Only / UPS (No PV)", "فقط UPS (بدون پنل)"),
        ("On-Grid (No Battery)", "متصل به شبکه (بدون باتری)"),
        ("(Manual)", "(دستی)"),
        ("hours (Grid-Charged, No PV)", "ساعت (شارژ از شبکه، بدون پنل)"),
        ("Mandatory (>=3 parallel strings/MPPT)", "الزامی (≥۳ استرینگ موازی در MPPT)"),
        ("Optional (<=2 strings/MPPT), recommended for isolation", "اختیاری (≤۲ استرینگ)، توصیه‌شده برای قطع ایمن"),
        ("Higher sensitivity avoids nuisance trips (Type B if no internal 6mA RCMU)", "حساسیت بالا برای جلوگیری از تریپ کاذب"),
        ("30 mA required for personnel electric-shock protection", "۳۰ میلی‌آمپر الزامی جهت حفاظت جان افراد"),
        ("Install with short PE grounding lead (<= 0.5 m)", "با سیم ارت کوتاه (≤ ۰.۵ متر) نصب شود"),
        ("Coordinated with cable Iz =", "هماهنگ با ظرفیت کابل Iz ="),
        ("Sized for Cold Voc =", "سایزشده برای Voc سرد ="),
        ("Sized for", "سایزشده برای"),
        ("pcs (Roof + Inverter)", "عدد (بام + سمت اینورتر)"),
        ("pcs (Inverter side)", "عدد (سمت اینورتر)"),
        ("sets", "ست"),
        ("pcs", "عدد"),
        ("pc", "عدد"),
        ("DC SPD (Type 2)", "برق‌گیر DC SPD (تیپ ۲)"),
        ("DC SPD (Type 1+2)", "برق‌گیر DC SPD (تیپ ۱+۲)"),
        ("AC SPD (Type 2)", "برق‌گیر AC SPD (تیپ ۲)"),
        ("AC SPD (Type 1+2)", "برق‌گیر AC SPD (تیپ ۱+۲)"),
        ("AC MCB (Curve C)", "فیوز مینیاتوری AC (تیپ C)"),
        ("AC MCCB", "کلید اتوماتیک کامپکت AC MCCB"),
        ("Cu Solar (H1Z2Z2-K)", "مس سولار (H1Z2Z2-K)"),
        ("Cu Flexible", "مس افشان"),
        ("Voc > Vmax", "ولتاژ سرد > سقف اینورتر"),
        ("Isc > Limit", "جریان Isc > سقف MPPT"),
        ("Vmp Low (Summer)", "افت Vmp در تابستان"),
        ("Vmp High (Winter)", "افزایش Vmp در زمستان"),
        ("Imp Clipping", "محدودیت جریان Imp (کلیپینگ)"),
        ("Too Many Strings", "تعداد استرینگ بیش از حد"),
        ("Auto-matched to", "تطبیق خودکار با"),
        ("Auto-scaled MPPT limits for", "محدودیت‌های خودکار MPPT برای"),
        ("Fixed preset MPPT limits", "محدودیت‌های پیش‌فرض MPPT"),
        ("MPPT limits", "محدودیت MPPT"),
        ("DC cable run", "طول مسیر کابل DC"),
        ("exceeds 10 m: install a second DC SPD set close to the PV array.", "بیش از ۱۰ متر است: یک ست DC SPD دوم نزدیک پنل‌ها نصب شود."),
        ("Battery DC current", "جریان DC باتری"),
        ("is very high: consider a High-Voltage (200V/400V) battery architecture to reduce cable size and DC losses.", "بسیار بالاست: استفاده از باتری ولتاژ بالا (۲۰۰/۴۰۰ ولت) برای کاهش مقطع کابل و تلفات توصیه می‌شود."),
        ("kWh/day", "kWh/روز"),
        ("kWh/d", "kWh/روز"),
    ]
    for old, new in repls:
        if old in s:
            s = s.replace(old, new)
    return s


def localize_dataframe(df: pd.DataFrame, table_kind: str = "generic", lang: str = "en") -> pd.DataFrame:
    """
    Return a localized copy of an engine output DataFrame for display or Excel export.
    Never modifies the input DataFrame in place.
    """
    if df is None or df.empty or lang != "fa":
        return df

    out = df.copy()

    # Translate cell values by table kind
    if table_kind in ("scenario", "ups"):
        if "Design Metric" in out.columns:
            out["Design Metric"] = out["Design Metric"].map(lambda v: _METRIC_ROW_FA.get(str(v), str(v)))
        for c in out.columns:
            if c != "Design Metric":
                out[c] = out[c].map(lambda v: localize_text_snippet(v, "fa"))
    elif table_kind == "simultaneous":
        for c in out.columns:
            out[c] = out[c].map(lambda v: localize_text_snippet(v, "fa"))
    elif table_kind == "audit":
        if "Section" in out.columns:
            out["Section"] = out["Section"].map(lambda v: _AUDIT_SECTION_FA.get(str(v), str(v)))
        if "Parameter" in out.columns:
            out["Parameter"] = out["Parameter"].map(
                lambda v: _AUDIT_PARAM_FA.get(str(v), localize_text_snippet(v, "fa"))
            )
        if "Result" in out.columns:
            out["Result"] = out["Result"].map(lambda v: localize_text_snippet(v, "fa"))
        if "Engineering Note / Check" in out.columns:
            out["Engineering Note / Check"] = out["Engineering Note / Check"].map(lambda v: localize_text_snippet(v, "fa"))
    elif table_kind in ("mppt", "meter_summary", "phase", "cables", "protection"):
        for c in out.columns:
            if c in ("Status", "ATS", "Circuit", "Device", "Location", "Notes", "Recommended Cable", "Qty", "Inv Phase Cap (kW)"):
                out[c] = out[c].map(lambda v: localize_text_snippet(v, "fa"))
    elif table_kind == "loads":
        if "Usage Window" in out.columns:
            out["Usage Window"] = out["Usage Window"].map(lambda v: opt_label(str(v), "fa"))
        if "Category" in out.columns:
            out["Category"] = out["Category"].map(lambda v: opt_label(str(v), "fa"))

    # Rename columns cleanly
    out.columns = [localize_scenario_col(str(c), "fa") for c in out.columns]
    return out
