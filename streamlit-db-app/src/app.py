import html
import importlib
import inspect
import os
import re
import sys
import requests
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Optional, Tuple, Dict, List
import urllib.parse

SRC_DIR = Path(__file__).resolve().parent
src_path = str(SRC_DIR)
if src_path in sys.path:
    sys.path.remove(src_path)
sys.path.insert(0, src_path)

import pandas as pd
import streamlit as st
import base64

# ReportLab (PDF) + Arabic shaping
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    Image as RLImage,
    PageBreak,
)
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import arabic_reshaper
from bidi.algorithm import get_display

try:
    from PIL import Image as PILImage
except Exception:
    PILImage = None

import utils.money_format as _money_mod
if (
    not hasattr(_money_mod, "is_money_column")
    or not hasattr(_money_mod, "parse_numeric_scalar")
    or "رد تامينات اجتماعيه (شيكات)" not in getattr(_money_mod, "MONEY_COLUMNS", ())
    or "فجوة التحصيل عن الأعمال" not in getattr(_money_mod, "MONEY_COLUMNS", ())
):
    _money_mod = importlib.reload(_money_mod)
EXCEL_MONEY_FORMAT = _money_mod.EXCEL_MONEY_FORMAT
coerce_money_columns = _money_mod.coerce_money_columns
format_money_text = _money_mod.format_money_text
format_percentage_text = _money_mod.format_percentage_text
is_money_column = _money_mod.is_money_column
is_percentage_column = _money_mod.is_percentage_column
parse_numeric_scalar = _money_mod.parse_numeric_scalar

import db.connection as _conn_mod
if (
    not hasattr(_conn_mod, "fetch_company_factory_name")
    or not hasattr(_conn_mod, "fetch_social_insurance_report_data")
    or not hasattr(_conn_mod, "fetch_executive_summary_data")
    or not hasattr(_conn_mod, "coerce_money_columns")
    or not getattr(_conn_mod, "EXEC_SUMMARY_PERIOD_FETCH_V2", False)
):
    _conn_mod = importlib.reload(_conn_mod)
get_db_connection = _conn_mod.get_db_connection
fetch_data = _conn_mod.fetch_data
fetch_company_factory_name = _conn_mod.fetch_company_factory_name
fetch_financial_flow_view = _conn_mod.fetch_financial_flow_view
fetch_contract_summary_view = _conn_mod.fetch_contract_summary_view

import utils.data_helpers as _data_helpers_mod
if not hasattr(_data_helpers_mod, "coerce_money_columns"):
    _data_helpers_mod = importlib.reload(_data_helpers_mod)

import components.filters as _filters_mod
if (
    "search_query" not in inspect.signature(_filters_mod.create_company_dropdown).parameters
    or not hasattr(_filters_mod, "FINANCIAL_REPORT_KEYS")
    or "guarantee_letters" not in _filters_mod.FINANCIAL_REPORT_KEYS
    or "guarantee_checks" not in _filters_mod.FINANCIAL_REPORT_KEYS
    or "social_insurance" not in _filters_mod.FINANCIAL_REPORT_KEYS
    or "executive_summary" not in _filters_mod.FINANCIAL_REPORT_KEYS
):
    _filters_mod = importlib.reload(_filters_mod)

create_factory_dropdown = _filters_mod.create_factory_dropdown
create_company_dropdown = _filters_mod.create_company_dropdown
create_project_dropdown = _filters_mod.create_project_dropdown
create_type_dropdown = _filters_mod.create_type_dropdown
create_column_search = _filters_mod.create_column_search
create_primary_category_selector = _filters_mod.create_primary_category_selector
create_financial_report_selector = _filters_mod.create_financial_report_selector

import components.selectable_dataframe as _selectable_mod
if (
    (hasattr(_selectable_mod, "_build_css") and "#217346" in _selectable_mod._build_css())
    or not hasattr(_selectable_mod, "build_money_column_config")
):
    _selectable_mod = importlib.reload(_selectable_mod)
render_selectable_dataframe = _selectable_mod.render_selectable_dataframe

import reports.contract_values as _contract_values_mod
if (
    "show_date_filters" not in inspect.signature(_contract_values_mod.render_contract_values_report).parameters
    or not hasattr(_contract_values_mod, "EXCEL_MONEY_FORMAT")
):
    _contract_values_mod = importlib.reload(_contract_values_mod)
render_contract_values_report = _contract_values_mod.render_contract_values_report

import reports.invoices as _invoices_mod
if not hasattr(_invoices_mod, "EXCEL_MONEY_FORMAT"):
    _invoices_mod = importlib.reload(_invoices_mod)
render_invoices_report = _invoices_mod.render_invoices_report

import reports.checks as _checks_mod
if not hasattr(_checks_mod, "EXCEL_MONEY_FORMAT"):
    _checks_mod = importlib.reload(_checks_mod)
CHECK_DATE = _checks_mod.CHECK_DATE
PURPOSE_FILTER_OPTIONS = _checks_mod.PURPOSE_FILTER_OPTIONS
RECEIPT_DATE = _checks_mod.RECEIPT_DATE
render_checks_report = _checks_mod.render_checks_report
import reports.guarantees as _guarantees_mod
if (
    not hasattr(_guarantees_mod, "render_guarantee_letters_report")
    or not hasattr(_guarantees_mod, "render_guarantee_checks_report")
    or not hasattr(_guarantees_mod, "build_currency_type_summary")
    or not hasattr(_guarantees_mod, "is_init_final_purpose")
):
    _guarantees_mod = importlib.reload(_guarantees_mod)
GUARANTEE_DEFAULT_START_DATE = _guarantees_mod.DEFAULT_START_DATE
GUARANTEE_DEFAULT_END_DATE = _guarantees_mod.DEFAULT_END_DATE
render_guarantee_letters_report = _guarantees_mod.render_guarantee_letters_report
render_guarantee_checks_report = _guarantees_mod.render_guarantee_checks_report

import reports.social_insurance as _social_insurance_mod
if (
    not hasattr(_social_insurance_mod, "render_social_insurance_report")
    or "sort_mode" not in inspect.signature(_social_insurance_mod.build_certificates_detail_df).parameters
    or len(inspect.signature(_social_insurance_mod.build_social_insurance_excel_bytes).parameters) != 1
):
    _social_insurance_mod = importlib.reload(_social_insurance_mod)
render_social_insurance_report = _social_insurance_mod.render_social_insurance_report

import reports.executive_summary as _exec_summary_mod
if (
    not hasattr(_exec_summary_mod, "render_executive_summary_report")
    or not hasattr(_exec_summary_mod, "build_monthly_summary_df")
    or hasattr(_exec_summary_mod, "LINK_COLUMNS")
    or hasattr(_exec_summary_mod, "compute_project_insight_flags")
    or "فجوة التحصيل عن الأعمال" in getattr(_exec_summary_mod, "PROJECT_DETAIL_COLUMNS", [])
):
    _exec_summary_mod = importlib.reload(_exec_summary_mod)
render_executive_summary_report = _exec_summary_mod.render_executive_summary_report

# =========================================================
# Paths / Assets
# =========================================================
BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"

LOGO_CANDIDATES = [ASSETS_DIR / "logo.png"]
WIDE_LOGO_CANDIDATES = [
    ASSETS_DIR / "logo_wide.png",
    ASSETS_DIR / "logo_wide.jpg",
    ASSETS_DIR / "logo_wide.jpeg",
    ASSETS_DIR / "logo_wide.webp",
]

AR_FONT_CANDIDATES = [
    ASSETS_DIR / "Cairo-Regular.ttf",
    ASSETS_DIR / "Amiri-Regular.ttf",
    ASSETS_DIR / "NotoNaskhArabic-Regular.ttf",
    Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
]

_AR_RE = re.compile(r"[\u0600-\u06FF]")

_AMIRI_URL = "https://github.com/aliftype/amiri/raw/main/Amiri-Regular.ttf"
_NOTO_URL  = "https://github.com/googlefonts/noto-fonts/raw/main/hinted/ttf/NotoNaskhArabic/NotoNaskhArabic-Regular.ttf"


def _format_date_arabic(val) -> str:
    """
    Convert various date representations to a clean date string: YYYY/MM/DD.
    Handles: datetime objects, YYYYMMDD integers/strings, ISO strings, and common formats.
    """
    if val is None:
        return ""
    # Handle pandas/numpy NaT and NaN
    try:
        if pd.isna(val):
            return ""
    except Exception:
        pass
    sval = str(val).strip()
    if not sval or sval.lower() in ("nan", "none", "nat", ""):
        return ""
    # Remove decimal part if stored as float e.g. "20250305.0"
    if re.match(r"^\d{8}\.0$", sval):
        sval = sval.split(".")[0]
    # Handle compact YYYYMMDD format (e.g. "20250305")
    if re.match(r"^\d{8}$", sval):
        try:
            from datetime import datetime
            dt = datetime.strptime(sval, "%Y%m%d")
            return dt.strftime("%Y/%m/%d")
        except Exception:
            pass
    # Try pandas parsing
    try:
        dt = pd.to_datetime(sval, dayfirst=False, errors="coerce")
        if pd.isna(dt):
            dt = pd.to_datetime(sval, dayfirst=True, errors="coerce")
        if pd.notna(dt):
            return dt.strftime("%Y/%m/%d")
    except Exception:
        pass
    return sval


# =========================================================
# Small utils
# =========================================================
def _ensure_arabic_font() -> Optional[Path]:
    for p in AR_FONT_CANDIDATES:
        if Path(p).exists() and Path(p).stat().st_size > 10_000:
            return Path(p)
    ASSETS_DIR.mkdir(parents=True, exist_ok=True)
    for url, fname in [(_AMIRI_URL, "Amiri-Regular.ttf"), (_NOTO_URL, "NotoNaskhArabic-Regular.ttf")]:
        dest = ASSETS_DIR / fname
        try:
            r = requests.get(url, timeout=30)
            if r.status_code == 200 and len(r.content) > 10_000:
                dest.write_bytes(r.content)
                return dest
        except Exception:
            pass
    return None


def _first_existing(paths) -> Optional[Path]:
    for p in paths:
        pth = Path(p)
        if pth.exists() and pth.is_file() and pth.stat().st_size > 0:
            return pth
    return None

def _image_size(path: Path) -> Tuple[int, int]:
    if PILImage:
        try:
            with PILImage.open(path) as im:
                return im.size
        except Exception:
            pass
    return (600, 120)

def _site_logo_path() -> Optional[Path]:
    return _first_existing(LOGO_CANDIDATES)

def _wide_logo_path() -> Optional[Path]:
    return _first_existing(WIDE_LOGO_CANDIDATES)


@st.cache_resource
def register_arabic_font() -> Tuple[str, bool]:
    font_path = _ensure_arabic_font()
    if font_path:
        name = font_path.stem
        try:
            pdfmetrics.registerFont(TTFont(name, str(font_path)))
            return name, True
        except Exception:
            pass
    for fallback_path in [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/TTF/DejaVuSans.ttf",
    ]:
        if Path(fallback_path).exists():
            try:
                pdfmetrics.registerFont(TTFont("DejaVuSans", fallback_path))
                return "DejaVuSans", False
            except Exception:
                pass
    return "Helvetica", False


def looks_arabic(s: str) -> bool:
    return bool(_AR_RE.search(str(s or "")))

def shape_arabic(s: str) -> str:
    try:
        return get_display(arabic_reshaper.reshape(str(s)))
    except Exception:
        return str(s)

def _safe_filename(s: str) -> str:
    return (
        (s or "")
        .replace("/", "-").replace("\\", "-").replace(":", "-")
        .replace("*", "-").replace("?", "-").replace('"', "'")
        .replace("<", "(").replace(">", ")").replace("|", "-")
    )


# =========================================================
# Streamlit Config + CSS
# =========================================================
st.set_page_config(
    page_title="قاعدة البيانات والتقارير المالية | HGAD",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
<style>
:root{
  --bg:#0a0f1a; --panel:#0f172a; --panel-2:#0b1220; --muted:#9fb2d9;
  --text:#e5e7eb; --accent:#1E3A8A; --accent-2:#2563eb; --line:#23324d;
}

html, body{
  direction: rtl !important; text-align: right !important;
  font-family: "Cairo","Noto Kufi Arabic","Segoe UI",Tahoma,sans-serif !important;
  color:var(--text) !important; background:var(--bg) !important;
}

[data-testid="stAppViewContainer"],
[data-testid="stHeader"] {
  background: var(--bg) !important;
}

[data-testid="stAppViewContainer"] {
  overflow-x: clip !important;
}

[data-testid="stAppViewContainer"] .main .block-container {
  padding-top: 1rem !important;
  padding-bottom: 2rem !important;
  max-width: 100% !important;
}

[data-testid="stSidebar"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="stSidebarCollapseButton"],
[data-testid="stExpandSidebarButton"] {
  display: none !important;
}

.app-header {
  display: flex;
  align-items: center;
  justify-content: flex-start;
  gap: 14px;
  direction: rtl;
  padding: 4px 0 2px 0;
}
.app-header-title {
  color: #e7eefc;
  font-weight: 900;
  font-size: clamp(17px, 2.2vw, 24px);
  margin: 0;
  line-height: 1.25;
}
.app-header-sub {
  font-size: 15px;
  color: #93c5fd;
  font-weight: 600;
  margin-inline-start: 6px;
}

[data-testid="stVerticalBlockBorderWrapper"] {
  background: linear-gradient(180deg, rgba(15, 24, 44, 0.92), rgba(10, 17, 32, 0.96)) !important;
  border: 1px solid rgba(59, 130, 246, 0.24) !important;
  border-radius: 16px !important;
  padding: 14px 16px !important;
  box-shadow: 0 10px 28px rgba(2, 6, 23, 0.35) !important;
}

.panel-section-title {
  color: #93c5fd;
  font-size: 13px;
  font-weight: 800;
  margin: 2px 0 6px 0;
  text-align: right;
  direction: rtl;
}

.panel-divider {
  height: 1px;
  background: rgba(96, 165, 250, 0.16);
  margin: 10px 0;
}

.context-breadcrumb {
  display: flex;
  flex-wrap: wrap;
  gap: 8px 12px;
  align-items: center;
  direction: rtl;
  background: rgba(15, 26, 48, 0.78);
  border: 1px solid rgba(59, 130, 246, 0.28);
  border-radius: 12px;
  padding: 8px 14px;
  margin: 8px 0 12px 0;
}
.context-chip {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  font-size: 13px;
  color: #e2e8f0;
  background: rgba(30, 58, 138, 0.35);
  border: 1px solid rgba(96, 165, 250, 0.28);
  border-radius: 999px;
  padding: 3px 12px;
}
.context-chip-label {
  color: #93c5fd;
  font-weight: 700;
}
.context-chip-val {
  color: #ffffff;
  font-weight: 800;
  overflow-wrap: anywhere;
}

[data-testid="stSegmentedControl"] [data-baseweb="button-group"],
[data-testid="stSegmentedControl"] > div {
  flex-wrap: wrap !important;
  gap: 6px !important;
}

[data-testid="stSegmentedControl"] button,
[data-baseweb="button-group"] button {
  background-color: #0f1a2e !important;
  border: 1px solid rgba(148, 163, 184, 0.22) !important;
  color: #cbd5e1 !important;
  min-height: 42px !important;
  border-radius: 10px !important;
  font-weight: 700 !important;
  white-space: normal !important;
  line-height: 1.25 !important;
  transition: all 150ms ease !important;
}
[data-testid="stSegmentedControl"] button:hover,
[data-baseweb="button-group"] button:hover {
  background-color: rgba(37, 99, 235, 0.18) !important;
  border-color: rgba(96, 165, 250, 0.45) !important;
  color: #ffffff !important;
}
[data-testid="stSegmentedControl"] button[kind="segmented_controlActive"],
[data-testid="stSegmentedControl"] button[aria-pressed="true"],
[data-baseweb="button-group"] button[aria-pressed="true"] {
  background: linear-gradient(135deg, #1d4ed8, #2563eb) !important;
  color: #ffffff !important;
  border-color: #60a5fa !important;
  box-shadow: 0 4px 14px rgba(37, 99, 235, 0.35) !important;
}

.hr-accent{ height:2px; border:0; background:linear-gradient(90deg, transparent, var(--accent-2), transparent); margin: 6px 0 12px; }

.card{ background:var(--panel); border:1px solid var(--line); border-radius:16px; padding:14px; box-shadow:0 6px 24px rgba(3,10,30,.25); }
.card.soft{ background:var(--panel-2); }

.fin-head{
  display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;
  border: 1px dashed rgba(37,99,235,.45); border-radius:16px;
  padding: 14px 18px; margin:8px 0 14px; background:linear-gradient(180deg,#0b1220,#0e1424);
  overflow-wrap: anywhere;
}
.fin-head .line{ font-size: clamp(14.5px, 1.8vw, 19px); font-weight:800; color:var(--text); }
.badge{ background:var(--accent-2); color:#fff; padding:6px 14px; border-radius:999px; font-weight:700; font-size:13px; }

[data-testid="stTextInput"] input,
[data-testid="stDateInput"] input,
[data-testid="stSelectbox"] div[data-baseweb="select"] > div {
  background:#0f1a2e !important; color:var(--text) !important;
  border:1px solid #243656 !important; border-radius:10px !important;
  min-height:42px !important;
}
[data-testid="stDateInput"] input {
  text-align:center !important; height:42px !important; min-width:0 !important; width:100% !important;
}
[data-testid="stDateInput"] label{ color:var(--muted) !important; font-weight:700; font-size:13px !important; }

[data-testid="stButton"] > button[kind="primary"],
[data-testid="stDownloadButton"] > button {
  border-radius: 10px !important;
  font-weight: 700 !important;
  border: 1px solid rgba(96, 165, 250, 0.35) !important;
}
[data-testid="stButton"] > button[kind="primary"] {
  background: linear-gradient(135deg, #1E3A8A, #2563eb) !important;
  color: #ffffff !important;
}

.export-section-title {
  color: #cbd5e1;
  font-size: 14px;
  font-weight: 800;
  margin: 12px 0 6px 0;
  text-align: right;
  direction: rtl;
}

[data-testid="stDataFrame"] thead tr th{
  position: sticky; top: 0; z-index: 2;
  background: #132036; color: #e7eefc; font-weight:800; font-size:15px;
  border-bottom: 1px solid var(--line);
}
[data-testid="stDataFrame"] div[role="row"]{ font-size:14.5px; }
[data-testid="stDataFrame"] div[role="row"]:nth-child(even){ background: rgba(255,255,255,.03); }

.hsec{ color:#e7eefc; font-weight:900; margin:6px 0 10px; font-size: clamp(17px, 2vw, 21px); }

.fin-panel{ display:grid; grid-template-columns: 1fr 1fr; gap:20px; margin-top:10px; }
@media (max-width: 900px) {
  .fin-panel { grid-template-columns: 1fr; }
}
.fin-table{ width:100%; border-collapse:collapse; table-layout:fixed; border-radius:14px; overflow:hidden; }
.fin-table th, .fin-table td{ border:1px solid var(--line); padding:12px; font-size:14.5px; white-space:normal; word-wrap:break-word; overflow-wrap:anywhere; }
.fin-table tr:hover td{ background:#111a2d; transition: background .2s ease; }
.fin-table td.value{ background:#0f1a30; font-weight:800; text-align:center; width:34%; }
.fin-table td.label{ background:#0d1628; font-weight:700; text-align:right; width:66%; }

.hsec, .fin-head, h1, h3 {
  text-align: right !important;
  direction: rtl !important;
}

@media (max-width: 1024px) and (min-width: 641px) {
  [data-testid="stAppViewContainer"] .main .block-container {
    padding-inline: 1.1rem !important;
  }
  [data-testid="stVerticalBlockBorderWrapper"] [data-testid="stHorizontalBlock"] {
    flex-wrap: wrap !important;
    gap: 10px !important;
  }
  [data-testid="stVerticalBlockBorderWrapper"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
    flex: 1 1 46% !important;
    min-width: 210px !important;
  }
}

@media (max-width: 640px) {
  [data-testid="stAppViewContainer"] .main .block-container {
    padding: 0.6rem 0.65rem 1.8rem 0.65rem !important;
  }
  [data-testid="stVerticalBlockBorderWrapper"] {
    padding: 10px 10px !important;
    border-radius: 12px !important;
  }
  .app-header img {
    width: 36px !important;
    height: auto !important;
  }
  .app-header-sub {
    display: block;
    margin-inline-start: 0;
    font-size: 12.5px;
  }
  [data-testid="stTextInput"] input,
  [data-testid="stDateInput"] input,
  [data-testid="stSelectbox"] input {
    font-size: 16px !important;
  }
  [data-testid="stButton"] > button,
  [data-testid="stDownloadButton"] > button,
  [data-testid="stSelectbox"] div[data-baseweb="select"] > div,
  [data-testid="stTextInput"] input,
  [data-testid="stDateInput"] input,
  [data-testid="stSegmentedControl"] button,
  [data-baseweb="button-group"] button {
    min-height: 44px !important;
  }
  [data-testid="stSegmentedControl"] button,
  [data-baseweb="button-group"] button {
    flex: 1 1 46% !important;
    font-size: 13px !important;
    padding: 6px 8px !important;
  }
  .context-breadcrumb {
    padding: 6px 10px;
    gap: 6px;
  }
  .context-chip {
    font-size: 12px;
    padding: 2px 9px;
  }
  .fin-head {
    padding: 10px 12px;
  }
  .fin-table th, .fin-table td {
    padding: 8px 7px;
    font-size: 13px;
  }
  .desktop-spacer {
    display: none !important;
  }
}
</style>
""",
    unsafe_allow_html=True,
)

# =========================================================
# Header
# =========================================================
def _logo_html() -> str:
    p = _site_logo_path()
    if not p:
        return ""
    ext = p.suffix.lower().lstrip(".") or "png"
    mime = f"image/{'jpeg' if ext in ('jpg','jpeg') else ext}"
    b64 = base64.b64encode(p.read_bytes()).decode("ascii")
    return f'<img src="data:{mime};base64,{b64}" width="48" style="border-radius:8px;" />'

st.markdown(
    f'<div class="app-header">{_logo_html()}<h1 class="app-header-title">قاعدة البيانات والتقارير المالية<span class="app-header-sub">| HGAD Company</span></h1></div><hr class="hr-accent"/>',
    unsafe_allow_html=True,
)


# =========================================================
# PDF pre-processing helpers
# =========================================================
_DATE_KEYWORDS = ["تاريخ", "date", " التعاقد", "إصدار", "اصدار"]

def _is_date_col(col_name: str) -> bool:
    cn = str(col_name).lower()
    return any(k in cn for k in _DATE_KEYWORDS)

def _is_percentage_col(col_name: str) -> bool:
    return is_percentage_column(col_name)

def _preprocess_df_for_pdf(df: pd.DataFrame) -> pd.DataFrame:
    """
    Apply PDF-specific fixes to a dataframe before rendering:
      1. Date columns → YYYY/MM/DD string
      2. نسبة الاعمال المنفذة → append % if missing
    All other values (bank names, project names, etc.) are shown exactly as stored in the database.
    """
    out = df.copy()
    for col in out.columns:
        if _is_date_col(col):
            out[col] = out[col].map(_format_date_arabic)
        elif _is_percentage_col(col):
            def _add_pct(v):
                s = str(v) if pd.notna(v) else ""
                if not s or s.lower() in ("nan", "none"): return ""
                return s if s.strip().endswith("%") else f"{s}%"
            out[col] = out[col].map(_add_pct)
    return out


# =========================================================
# Excel helpers
# =========================================================
def _pick_excel_engine() -> Optional[str]:
    try:
        import xlsxwriter; return "xlsxwriter"
    except Exception:
        pass
    try:
        import openpyxl; return "openpyxl"
    except Exception:
        return None

def _estimate_col_widths_chars(df: pd.DataFrame) -> List[float]:
    widths = []
    for col in df.columns:
        is_money = is_money_column(col) and not is_percentage_column(col)
        val_lens = []
        for v in df[col].values:
            if is_money:
                num = parse_numeric_scalar(v)
                if num is not None:
                    val_lens.append(len(f"{num:,.2f}"))
                    continue
            val_lens.append(0 if (v is None or (isinstance(v, float) and pd.isna(v))) else len(str(v)))
        max_len = max([len(str(col))] + val_lens)
        widths.append(min(max_len + 4, 60))
    return widths

def _chars_to_pixels(chars: float) -> float:
    return chars * 7.2

def _compose_title(
    company: str,
    project: str,
    data_type: str,
    dfrom,
    dto,
    factory: Optional[str] = None,
) -> str:
    parts = []
    if factory:   parts.append(f"المصنع: {factory}")
    if company:   parts.append(f"الشركة: {company}")
    if project:   parts.append(f"المشروع: {project}")
    if data_type: parts.append(f"النوع: {data_type}")
    if dfrom or dto:
        d_from_str = _format_date_arabic(dfrom) if dfrom else "—"
        d_to_str   = _format_date_arabic(dto)   if dto   else "—"
        parts.append(f"الفترة: {d_from_str} ← {d_to_str}")
    return " | ".join(parts)

def _insert_wide_logo(ws, df: pd.DataFrame, start_row: int, start_col: int = 0) -> int:
    wlp = _wide_logo_path()
    if not wlp:
        return start_row
    widths_chars = _estimate_col_widths_chars(df)
    total_width_px = _chars_to_pixels(sum(widths_chars))
    try:
        img_w_px, img_h_px = _image_size(wlp)
        if img_w_px <= 0: img_w_px = 1000
        x_scale = max(0.1, total_width_px / float(img_w_px))
        y_scale = x_scale
        ws.insert_image(start_row, start_col, str(wlp),
                        {"x_scale": x_scale, "y_scale": y_scale, "object_position": 2})
        scaled_h_px = img_h_px * y_scale
        ws.set_row(start_row, int(scaled_h_px * 0.75))
        return start_row + 1
    except Exception:
        ws.set_row(start_row, 80)
        ws.insert_image(start_row, start_col, str(wlp), {"x_scale": 0.5, "y_scale": 0.5, "object_position": 2})
        return start_row + 1

def _write_excel_table(ws, workbook, df: pd.DataFrame, start_row: int, start_col: int) -> Tuple[int, int, int, int]:
    df = coerce_money_columns(df)
    hdr_fmt       = workbook.add_format({"align": "right", "bold": True})
    fmt_text      = workbook.add_format({"align": "right"})
    fmt_date      = workbook.add_format({"align": "right", "num_format": "yyyy-mm-dd"})
    fmt_num       = workbook.add_format({"align": "right", "num_format": EXCEL_MONEY_FORMAT})
    fmt_plain_int = workbook.add_format({"align": "right", "num_format": "0"})
    fmt_pct       = workbook.add_format({"align": "right", "num_format": "0.00"})
    fmt_link      = workbook.add_format({"font_color": "blue", "underline": 1, "align": "right"})

    # ✅ صفوف المجموع وعدد الصفوف — أحمر + عريض
    fmt_sum_label = workbook.add_format({
        "align": "right", "bold": True,
        "font_color": "#FFFFFF", "bg_color": "#C00000",
        "border": 1, "border_color": "#A00000"
    })
    fmt_sum_num = workbook.add_format({
        "align": "right", "bold": True,
        "font_color": "#FFFFFF", "bg_color": "#C00000",
        "num_format": EXCEL_MONEY_FORMAT,
        "border": 1, "border_color": "#A00000"
    })
    fmt_sum_empty = workbook.add_format({
        "align": "right",
        "bg_color": "#C00000",
        "border": 1, "border_color": "#A00000"
    })
    fmt_count_label = workbook.add_format({
        "align": "right", "bold": True,
        "font_color": "#FFFFFF", "bg_color": "#9B1C1C",
        "border": 1, "border_color": "#7F1D1D"
    })
    fmt_count_val = workbook.add_format({
        "align": "right", "bold": True,
        "font_color": "#FFFFFF", "bg_color": "#9B1C1C",
        "border": 1, "border_color": "#7F1D1D"
    })
    fmt_count_empty = workbook.add_format({
        "align": "right",
        "bg_color": "#9B1C1C",
        "border": 1, "border_color": "#7F1D1D"
    })

    r0, c0 = start_row, start_col
    no_comma_keywords = {
        _normalize_name(k)
        for k in ["id", "رقم", "سنة", "السنة", "عدد", "code", "كود"]
    }

    for j, col in enumerate(df.columns):
        ws.write(r0, c0 + j, col, hdr_fmt)

    for i in range(len(df)):
        for j, col in enumerate(df.columns):
            val = df.iloc[i, j]
            colname = str(col)
            is_missing = val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val)
            sval = "" if is_missing else str(val).strip()
            if sval.startswith(("http://", "https://")) or ("رابط" in colname and sval):
                ws.write_url(r0 + 1 + i, c0 + j, sval, fmt_link, string="فتح الرابط")
            elif is_missing or not sval:
                ws.write_blank(r0 + 1 + i, c0 + j, None, fmt_text)
            elif pd.api.types.is_datetime64_any_dtype(df[col]):
                ws.write_datetime(r0 + 1 + i, c0 + j, pd.to_datetime(val), fmt_date)
            elif is_percentage_column(colname):
                if isinstance(val, str) and sval.endswith("%"):
                    ws.write(r0 + 1 + i, c0 + j, sval, fmt_text)
                else:
                    num = parse_numeric_scalar(val)
                    if num is not None:
                        ws.write_number(r0 + 1 + i, c0 + j, float(num), fmt_pct)
                    else:
                        ws.write(r0 + 1 + i, c0 + j, sval, fmt_text)
            elif is_money_column(colname):
                num = parse_numeric_scalar(val)
                if num is not None:
                    ws.write_number(r0 + 1 + i, c0 + j, float(num), fmt_num)
                else:
                    ws.write(r0 + 1 + i, c0 + j, sval, fmt_text)
            elif pd.api.types.is_numeric_dtype(df[col]):
                col_norm_raw = _normalize_name(colname.lower())
                cell_fmt = fmt_plain_int if any(kw in col_norm_raw for kw in no_comma_keywords) else fmt_num
                ws.write_number(r0 + 1 + i, c0 + j, float(val), cell_fmt)
            else:
                ws.write(r0 + 1 + i, c0 + j, sval, fmt_text)

    exclude_keywords = {
        _normalize_name(k)
        for k in ['id', 'رقم', 'تاريخ', 'date', 'code', 'كود', 'بنك', 'bank', 'نوع', 'type',
                  'السنة_المالية_المحاسبية', 'السنة المالية المحاسبية', 'السنة_المالية المحاسبية',
                  'السنة المالية_المحاسبية']
    }
    sum_row_idx = r0 + 1 + len(df)

    # ✅ صف المجموع — أحمر
    if len(df.columns) > 0:
        ws.write(sum_row_idx, c0, "المجموع", fmt_sum_label)
    for j, col in enumerate(df.columns):
        if j == 0:
            continue
        col_norm = _normalize_name(str(col).lower())
        if not is_percentage_column(col) and not any(kw in col_norm for kw in exclude_keywords):
            try:
                if is_money_column(col):
                    numeric_col = df[col].map(parse_numeric_scalar)
                    numeric_col = pd.to_numeric(numeric_col, errors="coerce")
                else:
                    numeric_col = pd.to_numeric(df[col], errors='coerce')
                if not numeric_col.isna().all():
                    s = numeric_col.sum()
                    if not pd.isna(s) and abs(s) > 0.001:
                        ws.write_number(sum_row_idx, c0 + j, float(s), fmt_sum_num)
                    else:
                        ws.write(sum_row_idx, c0 + j, "", fmt_sum_empty)
                else:
                    ws.write(sum_row_idx, c0 + j, "", fmt_sum_empty)
            except Exception:
                ws.write(sum_row_idx, c0 + j, "", fmt_sum_empty)
        else:
            ws.write(sum_row_idx, c0 + j, "", fmt_sum_empty)

    # ✅ صف عدد الصفوف — أحمر داكن
    count_row_idx = sum_row_idx + 1
    if len(df.columns) > 0:
        ws.write(count_row_idx, c0, "عدد الصفوف", fmt_count_label)
    if len(df.columns) > 1:
        ws.write(count_row_idx, c0 + 1, len(df), fmt_count_val)
        for j in range(2, len(df.columns)):
            ws.write(count_row_idx, c0 + j, "", fmt_count_empty)

    r1 = count_row_idx
    c1 = c0 + len(df.columns) - 1
    ws.add_table(r0, c0, r1, c1, {
        "style": "Table Style Medium 9",
        "columns": [{"header": str(c)} for c in df.columns]
    })
    ws.freeze_panes(r0 + 1, c0)
    widths_chars = _estimate_col_widths_chars(df)
    for j, w in enumerate(widths_chars):
        ws.set_column(c0 + j, c0 + j, w)
    return r0, c0, r1, c1

def _auto_excel_sheet(writer, df: pd.DataFrame, sheet_name: str, title_line: str, put_logo: bool = True):
    engine = writer.engine
    safe_name = (sheet_name or "Sheet1")[:31]
    df_x = coerce_money_columns(df)
    if engine == "xlsxwriter":
        wb = writer.book
        ws = wb.add_worksheet(safe_name)
        ws.right_to_left()
        writer.sheets[safe_name] = ws
        cur_row = 0
        if put_logo:
            cur_row = _insert_wide_logo(ws, df_x, start_row=cur_row, start_col=0)
        ncols = max(1, len(df_x.columns))
        title_fmt = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "font_size": 16})
        ws.merge_range(cur_row, 0, cur_row, ncols-1, title_line, title_fmt)
        ws.set_row(cur_row, 28)
        cur_row += 1
        ws.set_row(cur_row, 16)
        cur_row += 1
        _write_excel_table(ws, wb, df_x, start_row=cur_row, start_col=0)
        ws.set_zoom(115)
        ws.set_margins(left=0.3, right=0.3, top=0.5, bottom=0.5)
    else:
        df_x.to_excel(writer, index=False, sheet_name=safe_name)
        ws = writer.sheets[safe_name]
        ws.sheet_view.rightToLeft = True
        for ci, col in enumerate(df_x.columns, start=1):
            if is_money_column(col) and not is_percentage_column(col):
                for ri in range(2, len(df_x) + 2):
                    cell = ws.cell(ri, ci)
                    num = parse_numeric_scalar(cell.value)
                    if num is not None:
                        cell.value = float(num)
                        cell.number_format = EXCEL_MONEY_FORMAT

def make_excel_bytes(df: pd.DataFrame, sheet_name: str, title_line: str, put_logo: bool = True) -> Optional[bytes]:
    engine = _pick_excel_engine()
    if engine is None: return None
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine=engine) as writer:
        _auto_excel_sheet(writer, df, sheet_name, title_line, put_logo=put_logo)
    buf.seek(0)
    return buf.getvalue()

def make_excel_combined_two_sheets(dfs: Dict[str, pd.DataFrame], titles: Dict[str, str], put_logo: bool = True) -> Optional[bytes]:
    engine = _pick_excel_engine()
    if engine is None: return None
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine=engine) as writer:
        for sheet, df in dfs.items():
            _auto_excel_sheet(writer, df, sheet, titles.get(sheet, sheet), put_logo=put_logo)
    buf.seek(0)
    return buf.getvalue()

def make_excel_single_sheet_stacked(dfs: Dict[str, pd.DataFrame], title_line: str, sheet_name="تقرير_موحد", put_logo: bool = True) -> Optional[bytes]:
    engine = _pick_excel_engine()
    if engine is None: return None
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine=engine) as writer:
        if writer.engine == "xlsxwriter":
            wb = writer.book
            ws = wb.add_worksheet(sheet_name[:31])
            ws.right_to_left()
            writer.sheets[sheet_name[:31]] = ws
            cur_row = 0
            if put_logo:
                widest_df = max(dfs.values(), key=lambda d: len(d.columns))
                cur_row = _insert_wide_logo(ws, widest_df, start_row=cur_row, start_col=0)
            max_cols = max((len(df.columns) for df in dfs.values()), default=1)
            big_title_fmt = wb.add_format({"bold": True, "align": "center", "valign": "vcenter", "font_size": 16})
            ws.merge_range(cur_row, 0, cur_row, max_cols-1, title_line, big_title_fmt)
            ws.set_row(cur_row, 28)
            cur_row += 2
            for section_title, df in dfs.items():
                title_fmt = wb.add_format({"bold": True, "align": "right", "font_size": 12})
                ws.merge_range(cur_row, 0, cur_row, len(df.columns)-1, section_title, title_fmt)
                cur_row += 2
                _write_excel_table(ws, wb, df, start_row=cur_row, start_col=0)
                cur_row += len(df) + 3
            ws.set_zoom(115)
        else:
            out = []
            for sec, df in dfs.items():
                title_row = pd.DataFrame([[sec] + [""] * (len(df.columns) - 1)], columns=df.columns)
                out += [title_row, df, pd.DataFrame([[""] * len(df.columns)], columns=df.columns)]
            pd.concat(out, ignore_index=True).to_excel(writer, index=False, sheet_name=sheet_name[:31])
    buf.seek(0)
    return buf.getvalue()

def make_csv_utf8(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")


# =========================================================
# Drive helpers
# =========================================================
def _drive_share_to_direct_download(share_url: str) -> Optional[str]:
    if not share_url: return None
    m = re.search(r'/d/([a-zA-Z0-9_-]{10,})', share_url)
    if m:
        return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    m2 = re.search(r'[?&]id=([a-zA-Z0-9_-]{10,})', share_url)
    if m2:
        return f"https://drive.google.com/uc?export=download&id={m2.group(1)}"
    return share_url

def _create_zip_from_links(df: pd.DataFrame, link_col: str) -> Tuple[Optional[bytes], List[Tuple[int, str]]]:
    if df is None or df.empty or link_col not in df.columns:
        return None, [(-1, "لا توجد روابط")]
    buf = BytesIO()
    errors = []
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for idx, row in df.iterrows():
            share_url = str(row.get(link_col, "") or "")
            direct = _drive_share_to_direct_download(share_url)
            if not direct:
                errors.append((idx, "رابط غير صالح"))
                continue
            try:
                resp = requests.get(direct, stream=True, timeout=30)
                resp.raise_for_status()
                fname = None
                cd = resp.headers.get("content-disposition", "") or ""
                m = re.search(r"filename\*=([^']*)''(.+)", cd)
                if m:
                    try: fname = urllib.parse.unquote(m.group(2))
                    except Exception: fname = m.group(2)
                if not fname:
                    m2 = re.search(r'filename="?([^";]+)"?', cd)
                    if m2:
                        raw2 = m2.group(1)
                        try: fname = raw2.encode("latin-1").decode("utf-8")
                        except Exception:
                            try: fname = urllib.parse.unquote(raw2)
                            except Exception: fname = raw2
                if not fname:
                    tail = direct.split("/")[-1].split("?")[0]
                    if tail:
                        try: fname = urllib.parse.unquote(tail)
                        except Exception: fname = tail
                    else:
                        fid = re.search(r'/d/([a-zA-Z0-9_-]{10,})', share_url)
                        fname = f"file_{idx}_{fid.group(1) if fid else idx}"
                if not isinstance(fname, str): fname = str(fname)
                zf.writestr(fname, resp.content)
            except Exception as e:
                errors.append((idx, str(e)))
    buf.seek(0)
    if buf.getbuffer().nbytes == 0: return None, errors
    return buf.getvalue(), errors


# =========================================================
# PDF helpers
# =========================================================
def _normalize_name(s: str) -> str:
    return re.sub(r'[\s\u0640\u200c\u200d\u200e\u200f]+', '', str(s or ''))

def _fmt_integer(x) -> str:
    """Format any numeric value as integer with comma thousands separator.
    e.g. 1074373.00 → 1,074,373   |   0 → ""   |   None/NaN → ""
    """
    if x is None: return ""
    try:
        if pd.isna(x): return ""
    except Exception:
        pass
    sx = str(x).replace(",", "").strip()
    if not sx or sx.lower() in ("nan", "none", ""): return ""
    try:
        f = float(sx)
        if f == 0: return ""
        return f"{int(round(f)):,}"
    except Exception:
        return sx

def _fmt_integer_no_comma(x) -> str:
    """Format numeric value as integer WITHOUT comma separator — for رقم الشيك."""
    if x is None: return ""
    try:
        if pd.isna(x): return ""
    except Exception:
        pass
    sx = str(x).replace(",", "").strip()
    if not sx or sx.lower() in ("nan", "none", ""): return ""
    try:
        f = float(sx)
        if f == 0: return ""
        return str(int(round(f)))
    except Exception:
        return sx

_NO_COMMA_COLS = {"رقمالشيك", "السنةالماليةالمحاسبية", "السنة_المالية_المحاسبية"}   # normalized names (spaces/tatweel stripped)

def _format_numbers_for_display(df: pd.DataFrame, no_comma_cols: Optional[List[str]] = None) -> pd.DataFrame:
    """Format numbers in a DataFrame for display; also applies PDF pre-processing.
    Rules:
      - Date columns          → YYYY/MM/DD
      - نسبة الاعمال المنفذة  → kept as-is with % appended
      - رقم الشيك             → integer WITHOUT commas (e.g. 63105438)
      - ALL other numeric     → integer with comma thousands (e.g. 1,074,373)
      - zero / null           → empty string
    """
    out = _preprocess_df_for_pdf(df.copy())

    # Build the set of no-comma column names (caller can extend via no_comma_cols)
    extra = {_normalize_name(c) for c in (no_comma_cols or [])}
    no_comma = _NO_COMMA_COLS | extra

    for c in out.columns:
        if _is_date_col(c) or _is_percentage_col(c):
            continue
        if c == "اسم الشهادة":
            continue
        if _normalize_name(c) in no_comma:
            out[c] = out[c].map(_fmt_integer_no_comma)
        else:
            out[c] = out[c].map(_fmt_integer)
    return out

def compose_pdf_title(
    company: str,
    project: str,
    data_type: str,
    dfrom,
    dto,
    factory: Optional[str] = None,
) -> str:
    return _compose_title(company, project, data_type, dfrom, dto, factory=factory)

def _shape(text: str) -> str:
    """Shape + bidi any string — always apply for best Arabic rendering.
    For mixed content (e.g. English bank name, numbers), passes through as-is
    but always applies Arabic reshaping when Arabic chars are present.
    """
    s = str(text) if text is not None else ""
    if not s or s.lower() in ("nan", "none"):
        return ""
    # If any Arabic chars present, reshape the whole string (handles mixed content too)
    if looks_arabic(s):
        return shape_arabic(s)
    # Pure English/numbers — return unchanged, will render fine with Latin-capable font
    return s

def _pdf_header_elements(title_line: str) -> Tuple[List, float]:
    font_name, arabic_ok = register_arabic_font()
    page = landscape(A4)
    left, right = 14, 14
    avail_w = page[0] - left - right

    title_style = ParagraphStyle(
        name="Title", fontName=font_name, fontSize=14, leading=17,
        alignment=1, textColor=colors.HexColor("#1b1b1b")
    )

    shaped_title = _shape(title_line)

    elements = []
    wlp = _wide_logo_path()
    if wlp and wlp.exists():
        try:
            if PILImage:
                w_px, h_px = _image_size(wlp)
                ratio = h_px / float(w_px) if w_px else 0.2
                img_h = max(22, avail_w * ratio * 0.55)
            else:
                img_h = 36
            logo_img = RLImage(str(wlp), hAlign="CENTER")
            logo_img.drawWidth = avail_w
            logo_img.drawHeight = img_h
            elements.append(logo_img)
            elements.append(Spacer(1, 8))
        except Exception:
            pass

    elements.append(Paragraph(shaped_title, title_style))
    elements.append(Spacer(1, 8))
    return elements, avail_w

def _pdf_table(
    df: pd.DataFrame,
    title: str = "",
    max_col_width: int = 120,
    font_size: float = 8.0,
    avail_width: Optional[float] = None,
) -> list:
    font_name, _ = register_arabic_font()

    hdr_style = ParagraphStyle(
        name="Hdr", fontName=font_name, fontSize=font_size + 0.6,
        textColor=colors.whitesmoke, alignment=1, leading=font_size + 1.8
    )
    cell_rtl = ParagraphStyle(
        name="CellR", fontName=font_name, fontSize=font_size,
        leading=font_size + 1.5, alignment=2, textColor=colors.black
    )
    # For pure English/numeric values: use Helvetica (always available, full Latin)
    # so bank names, codes, numbers stored as English render correctly in the PDF.
    cell_ltr = ParagraphStyle(
        name="CellL", fontName="Helvetica", fontSize=font_size,
        leading=font_size + 1.5, alignment=1, textColor=colors.black
    )
    link_style = ParagraphStyle(
        name="Link", fontName=font_name, fontSize=font_size,
        alignment=2, textColor=colors.HexColor("#1a56db"), underline=True
    )

    blocks = []
    if title:
        tstyle = ParagraphStyle(
            name="Sec", fontName=font_name, fontSize=font_size + 2,
            alignment=2, textColor=colors.HexColor("#1E3A8A")
        )
        blocks += [Paragraph(_shape(title), tstyle), Spacer(1, 4)]

    # Headers
    headers = [Paragraph(_shape(str(c)), hdr_style) for c in df.columns]
    rows = [headers]

    # Body rows
    for _, r in df.iterrows():
        cells = []
        for c in df.columns:
            raw = r[c]
            sval = "" if (raw is None or (isinstance(raw, float) and pd.isna(raw))) else str(raw)
            col_str = str(c)
            certificate_name = col_str == "اسم الشهادة"

            # % sign for نسبة الاعمال المنفذة (belt-and-suspenders)
            if _is_percentage_col(col_str) and sval and not sval.strip().endswith("%"):
                sval = f"{sval}%"

            if sval.startswith(("http://", "https://")) or ("رابط" in col_str and sval):
                html = f'<link href="{sval}">{_shape("فتح الرابط")}</link>'
                cells.append(Paragraph(html, link_style))
            elif certificate_name:
                # Keep the certificate name, spaces, commas, and trailing number unchanged.
                cells.append(Paragraph(sval, cell_rtl))
            elif looks_arabic(sval) or not sval.strip():
                # Arabic text or empty — use Arabic font, right-aligned
                cells.append(Paragraph(_shape(sval), cell_rtl))
            else:
                # Pure English / numbers / mixed Latin — use Helvetica so glyphs render
                cells.append(Paragraph(sval, cell_ltr))
        rows.append(cells)

    # Column widths
    col_widths = []
    for c in df.columns:
        max_len = max(len(str(c)), df[c].astype(str).map(len).max())
        col_widths.append(min(max_len * 6.4, max_col_width))
    if avail_width:
        total = sum(col_widths)
        if total > avail_width:
            factor = avail_width / total
            col_widths = [w * factor for w in col_widths]

    table = Table(rows, repeatRows=1, colWidths=col_widths)
    table.setStyle(TableStyle([
        ("FONTNAME",     (0, 0), (-1, -1), font_name),
        ("FONTSIZE",     (0, 0), (-1, -1), font_size),
        ("BACKGROUND",   (0, 0), (-1,  0), colors.HexColor("#1E3A8A")),
        ("TEXTCOLOR",    (0, 0), (-1,  0), colors.whitesmoke),
        ("VALIGN",       (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING",  (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING",   (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING",(0, 0), (-1, -1), 2),
        ("GRID",         (0, 0), (-1, -1), 0.35, colors.HexColor("#cbd5e1")),
        ("ROWBACKGROUNDS",(0,1), (-1, -1), [colors.white, colors.HexColor("#f7fafc")]),
    ]))
    blocks.append(table)
    return blocks

def _choose_pdf_font(df: pd.DataFrame) -> Tuple[int, float]:
    n = len(df.columns)
    if n >= 12: return 110, 7.0
    if n >= 9:  return 125, 7.5
    return 150, 8.0

def make_pdf_bytes(df: pd.DataFrame, title_line: str) -> bytes:
    page = landscape(A4)
    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=page,
                            rightMargin=14, leftMargin=14, topMargin=18, bottomMargin=14)
    elements, avail_w = _pdf_header_elements(title_line)
    max_col_width, base_font = _choose_pdf_font(df)
    elements += _pdf_table(df, max_col_width=max_col_width, font_size=base_font, avail_width=avail_w)
    doc.build(elements)
    buf.seek(0)
    return buf.getvalue()

def make_pdf_combined(summary_df: pd.DataFrame, flow_df: pd.DataFrame, title_line: str) -> bytes:
    page = landscape(A4)
    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=page,
                            rightMargin=14, leftMargin=14, topMargin=18, bottomMargin=14)
    header_elements, avail_w = _pdf_header_elements(title_line)
    elements = list(header_elements)
    max_w_s, f_s = _choose_pdf_font(summary_df)
    elements += _pdf_table(summary_df, title="ملخص المشروع", max_col_width=max_w_s,
                           font_size=f_s, avail_width=avail_w)
    elements.append(PageBreak())
    max_w_f, f_f = _choose_pdf_font(flow_df)
    elements += _pdf_table(flow_df, title="دفتر التدفق", max_col_width=max_w_f,
                           font_size=f_f, avail_width=avail_w)
    doc.build(elements)
    buf.seek(0)
    return buf.getvalue()


# =========================================================
# Summary render helpers
# =========================================================
def fin_panel_two_tables(left_items: List[Tuple[str, str]], right_items: List[Tuple[str, str]]):
    def _table_html(items):
        rows = "".join(
            f'<tr><td class="value">{v}</td><td class="label">{l}</td></tr>'
            for l, v in items
        )
        return f'<table class="fin-table">{rows}</table>'
    html = (
        f'<div class="fin-panel card">'
        f'<div class="soft">{_table_html(right_items)}</div>'
        f'<div class="soft">{_table_html(left_items)}</div>'
        f'</div>'
    )
    st.markdown(html, unsafe_allow_html=True)

def _apply_date_filter(df: pd.DataFrame, dfrom, dto) -> pd.DataFrame:
    if df is None or df.empty or (not dfrom and not dto): return df
    date_cols = [c for c in df.columns if any(k in str(c) for k in ["تاريخ", "إصدار", "date", " التعاقد"])]
    if not date_cols: return df
    out = df.copy()
    for col in date_cols:
        try:
            dseries = pd.to_datetime(out[col], errors="coerce").dt.date
            if dfrom: out = out[dseries >= dfrom]
            if dto:   out = out[dseries <= dto]
        except Exception:
            pass
    return out

def _fmt_value(v, col_name: str = "") -> str:
    if col_name and is_percentage_column(col_name):
        return format_percentage_text(v)
    if col_name and is_money_column(col_name):
        return format_money_text(v)
    try:
        if isinstance(v, str) and v.strip().endswith("%"):
            return v
        num = parse_numeric_scalar(v)
        if num is not None:
            return f"{num:,.2f}"
        return "" if (v is None or (isinstance(v, float) and pd.isna(v))) else str(v)
    except Exception:
        return "" if (v is None or (isinstance(v, float) and pd.isna(v))) else str(v)

def _row_to_pairs_from_data(row: pd.Series) -> List[Tuple[str, str]]:
    ignore_substrings = {"id", "ID", "companyid", "contractid"}
    pairs = []
    for col, val in row.items():
        if any(k in str(col).lower() for k in ignore_substrings): continue
        sval = _fmt_value(val, str(col))
        if sval == "" or sval.lower() == "nan": continue
        pairs.append((str(col), sval))
    return pairs

def _split_pairs_two_columns(pairs: List[Tuple[str, str]]) -> Tuple[List[Tuple[str, str]], List[Tuple[str, str]]]:
    n = len(pairs); mid = (n + 1) // 2
    return pairs[mid:], pairs[:mid]


def _format_summary_number(value) -> str:
    try:
        f = float(value)
        if pd.isna(f):
            return ""
        if abs(f - round(f)) < 0.0001:
            return f"{int(round(f)):,}"
        return f"{f:,.2f}"
    except Exception:
        return "" if value is None else str(value)


def _find_date_column(df: pd.DataFrame) -> Optional[str]:
    for col in df.columns:
        if any(k in str(col) for k in ["تاريخ", "إصدار", "date", " التعاقد"]):
            return col
    return None


def _render_checks_summary(df: pd.DataFrame) -> List[Tuple[str, str]]:
    if df is None or df.empty:
        return []

    purpose_col = "الغرض من إصدار الشيك"
    amount_col = "قيمة الشيك"
    if purpose_col not in df.columns or amount_col not in df.columns:
        return []

    out = df.copy()
    out[amount_col] = pd.to_numeric(out[amount_col], errors="coerce")
    purpose_values = ["سداد مستخلص", "دفعه مقدمه", "رد تامينات اجتماعيه"]

    rows: List[Tuple[str, str]] = []
    total_all = out[amount_col].sum(skipna=True)
    if not pd.isna(total_all) and total_all != 0:
        rows.append(("إجمالي قيمة الشيكات", _format_summary_number(total_all)))

    for purpose in purpose_values:
        purpose_sum = out.loc[out[purpose_col].astype(str).str.strip() == purpose, amount_col].sum(skipna=True)
        if not pd.isna(purpose_sum) and purpose_sum != 0:
            rows.append((f"إجمالي {purpose}", _format_summary_number(purpose_sum)))

    fiscal_year_col = "السنة_المالية_المحاسبية"
    df_2026 = pd.DataFrame()
    fiscal_used = False

    if fiscal_year_col in out.columns:
        try:
            fiscal_year = pd.to_numeric(out[fiscal_year_col], errors="coerce")
            df_2026 = out[fiscal_year == 2026]
            fiscal_used = True
        except Exception:
            df_2026 = pd.DataFrame()

    date_col = _find_date_column(out)
    if (df_2026.empty or not fiscal_used) and date_col is not None:
        try:
            dates = pd.to_datetime(out[date_col], errors="coerce")
            df_2026 = out[dates.dt.year == 2026]
        except Exception:
            df_2026 = pd.DataFrame()

    if not df_2026.empty:
        total_2026 = df_2026[amount_col].sum(skipna=True)
        if not pd.isna(total_2026) and total_2026 != 0:
            rows.append(("إجمالي قيمة الشيكات في 2026", _format_summary_number(total_2026)))
        for purpose in purpose_values:
            purpose_sum_2026 = df_2026.loc[df_2026[purpose_col].astype(str).str.strip() == purpose, amount_col].sum(skipna=True)
            if not pd.isna(purpose_sum_2026) and purpose_sum_2026 != 0:
                rows.append((f"إجمالي {purpose} في 2026", _format_summary_number(purpose_sum_2026)))

    return rows


def _render_supplier_costs_summary(df: pd.DataFrame) -> List[Tuple[str, str]]:
    """Summarize supplier costs by material name and add 2026 totals."""
    if df is None or df.empty:
        return []

    material_col = "المواد الخام"
    amount_col = "القيمة خلال الفترة"
    date_col = "من تاريخ"

    if material_col not in df.columns or amount_col not in df.columns:
        return []

    out = df.copy()
    out[amount_col] = pd.to_numeric(out[amount_col], errors="coerce")

    unique_materials = out[material_col].dropna().unique()
    if len(unique_materials) == 0:
        return []

    rows: List[Tuple[str, str]] = []

    df_2026 = pd.DataFrame()
    if date_col in out.columns:
        try:
            dates = pd.to_datetime(out[date_col], errors="coerce")
            df_2026 = out[dates.dt.year == 2026].copy()
        except Exception:
            df_2026 = pd.DataFrame()

    for material in unique_materials:
        material_str = str(material).strip()
        if not material_str or material_str.lower() in ("nan", "none"):
            continue

        material_sum = out.loc[out[material_col].astype(str).str.strip() == material_str, amount_col].sum(skipna=True)
        if not pd.isna(material_sum) and material_sum != 0:
            rows.append((material_str, _format_summary_number(material_sum)))

        if not df_2026.empty:
            material_sum_2026 = df_2026.loc[df_2026[material_col].astype(str).str.strip() == material_str, amount_col].sum(skipna=True)
            if not pd.isna(material_sum_2026) and material_sum_2026 != 0:
                rows.append((f"{material_str} 2026", _format_summary_number(material_sum_2026)))

    return rows


def _render_supplier_name_summary(df: pd.DataFrame) -> List[Tuple[str, str]]:
    """Summarize supplier costs by supplier name and add 2026 totals."""
    if df is None or df.empty:
        return []

    amount_col = "القيمة خلال الفترة"
    date_col = "من تاريخ"
    supplier_col = next((c for c in ["اسم المورد", "اسم مورد"] if c in df.columns), None)

    if not supplier_col or amount_col not in df.columns:
        return []

    out = df.copy()
    out[amount_col] = pd.to_numeric(out[amount_col], errors="coerce")

    unique_suppliers = out[supplier_col].dropna().astype(str).str.strip().unique()
    if len(unique_suppliers) == 0:
        return []

    rows: List[Tuple[str, str]] = []

    df_2026 = pd.DataFrame()
    if date_col in out.columns:
        try:
            dates = pd.to_datetime(out[date_col], errors="coerce")
            df_2026 = out[dates.dt.year == 2026].copy()
        except Exception:
            df_2026 = pd.DataFrame()

    for supplier in unique_suppliers:
        supplier_str = str(supplier).strip()
        if not supplier_str or supplier_str.lower() in ("nan", "none"):
            continue

        supplier_sum = out.loc[out[supplier_col].astype(str).str.strip() == supplier_str, amount_col].sum(skipna=True)
        if not pd.isna(supplier_sum) and supplier_sum != 0:
            rows.append((supplier_str, _format_summary_number(supplier_sum)))

        if not df_2026.empty:
            supplier_sum_2026 = df_2026.loc[df_2026[supplier_col].astype(str).str.strip() == supplier_str, amount_col].sum(skipna=True)
            if not pd.isna(supplier_sum_2026) and supplier_sum_2026 != 0:
                rows.append((f"{supplier_str} 2026", _format_summary_number(supplier_sum_2026)))

    return rows


def _render_dataframe_summary(df: pd.DataFrame, title: str = "الملخص الاحترافي", data_type: str = "") -> None:
    if df is None or df.empty:
        return

    summary_pairs: List[Tuple[str, str]] = []

    # Special handling for supplier costs
    if data_type == "supplier_costs":
        summary_pairs = _render_supplier_costs_summary(df)
        supplier_pairs = _render_supplier_name_summary(df)
    else:
        excluded_summary_cols = {"قيمة الشيك", "السنة_المالية_المحاسبية"}
        numeric_cols = [c for c in df.columns if pd.api.types.is_numeric_dtype(df[c]) and str(c) not in excluded_summary_cols]
        summary_pairs = [("عدد الصفوف", f"{len(df):,}")]

        for col in numeric_cols:
            total = pd.to_numeric(df[col], errors="coerce").sum(skipna=True)
            if pd.isna(total):
                continue
            summary_pairs.append((str(col), _format_summary_number(total)))

        summary_pairs += _render_checks_summary(df)
        supplier_pairs = []

    if not summary_pairs and not supplier_pairs:
        return

    if summary_pairs:
        left_items, right_items = _split_pairs_two_columns(summary_pairs)
        st.markdown(f'<h3 class="hsec">{title}</h3>', unsafe_allow_html=True)
        fin_panel_two_tables(left_items=left_items, right_items=right_items)

    if supplier_pairs:
        left_items, right_items = _split_pairs_two_columns(supplier_pairs)
        st.markdown('<h3 class="hsec">ملخص الموردين</h3>', unsafe_allow_html=True)
        fin_panel_two_tables(left_items=left_items, right_items=right_items)


# =========================================================
def _render_advanced_table_filters(columns: List[str], *, key_prefix: str = "tbl") -> Tuple[Optional[object], Optional[object], Optional[str], str]:
    """Render a compact 4-column horizontal filter bar inside a collapsible expander."""
    has_active = bool(
        st.session_state.get("g_from")
        or st.session_state.get("g_to")
        or str(st.session_state.get(f"{key_prefix}_search_term", "") or "").strip()
    )
    label = "🔎 تصفية متقدمة (التاريخ والبحث داخل الجدول)"
    if has_active:
        label += " — مفعّلة"

    with st.expander(label, expanded=False):
        c1, c2, c3, c4 = st.columns([1, 1, 1.1, 1.5], gap="small")
        with c1:
            g_date_from = st.date_input("من تاريخ", value=None, key="g_from", format="YYYY-MM-DD")
        with c2:
            g_date_to = st.date_input("إلى تاريخ", value=None, key="g_to", format="YYYY-MM-DD")
        with c3:
            col_options = [str(c) for c in columns] if columns else ["—"]
            search_col = st.selectbox(
                "عمود البحث",
                options=col_options,
                index=0,
                disabled=not bool(columns),
                key=f"{key_prefix}_search_col",
            )
        with c4:
            search_term = st.text_input(
                "كلمة البحث",
                value="",
                placeholder="اكتب كلمة للبحث داخل الجدول...",
                disabled=not bool(columns),
                key=f"{key_prefix}_search_term",
            )
    if not columns:
        search_col = None
    return g_date_from, g_date_to, search_col, search_term


def _render_zip_download_section(
    df: pd.DataFrame,
    link_col: str,
    btn_label: str,
    file_name: str,
    key: str,
) -> None:
    """Build ZIP archives on demand instead of fetching every Drive URL on initial table render."""
    cache_key = f"zip_cache_{key}_{len(df)}"
    if st.button(f"📦 تجهيز {btn_label}", key=f"prep_{key}", use_container_width=True):
        with st.spinner(f"جارٍ إنشاء أرشيف {link_col} ..."):
            zip_bytes, errors = _create_zip_from_links(df, link_col)
        st.session_state[cache_key] = (zip_bytes, errors)

    cached = st.session_state.get(cache_key)
    if cached is None:
        return

    zip_bytes, errors = cached
    if not zip_bytes:
        st.error(f"فشل إنشاء ملف ZIP لـ {link_col}.")
        if errors:
            st.warning(f"أخطاء: {len(errors)} حالات.")
    else:
        st.download_button(
            btn_label,
            zip_bytes,
            file_name=_safe_filename(file_name),
            mime="application/zip",
            key=f"dl_{key}",
            use_container_width=True,
        )
        if errors:
            st.warning(f"بعض الملفات لم تُحمّل ({len(errors)}).")


# =========================================================
# Main App
# =========================================================
def main() -> None:
    conn = get_db_connection()
    if conn is None:
        st.error("فشل الاتصال بقاعدة البيانات. يرجى مراجعة بيانات الاتصال والتأكد من تشغيل الخادم.")
        return

    app_mode = "قاعدة البيانات"
    factory_name = None
    company_name = None
    project_name = None
    type_label = None
    type_key = None
    report_key = "contract_values"
    report_view = "period"
    sidebar_date_from = None
    sidebar_date_to = None
    sidebar_check_date_field = CHECK_DATE
    sidebar_check_number_prefix = None
    sidebar_check_purpose = None

    with st.container(border=True):
        app_mode = create_primary_category_selector()
        st.markdown('<div class="panel-divider"></div>', unsafe_allow_html=True)

        if app_mode == "قاعدة البيانات":
            st.markdown('<div class="panel-section-title">١. تحديد نطاق المشروع</div>', unsafe_allow_html=True)
            r1c1, r1c2, r1c3, r1c4 = st.columns([0.9, 1.1, 1.5, 1.5], gap="small")
            with r1c1:
                factory_name = create_factory_dropdown()
            with r1c2:
                company_query = st.text_input(
                    "بحث سريع عن الشركة",
                    value="",
                    placeholder="اكتب جزءًا من اسم الشركة...",
                    key="company_search",
                )
            with r1c3:
                company_name = create_company_dropdown(conn, factory_name=factory_name, search_query=company_query)
            with r1c4:
                project_name = create_project_dropdown(conn, company_name)

            st.markdown('<div class="panel-divider"></div>', unsafe_allow_html=True)
            st.markdown('<div class="panel-section-title">٢. اختر نوع البيانات</div>', unsafe_allow_html=True)
            type_label, type_key = create_type_dropdown(conn, company_name, project_name)
        else:
            st.markdown('<div class="panel-section-title">١. اختر التقرير المالي</div>', unsafe_allow_html=True)
            report_key, report_view = create_financial_report_selector()
            show_financial_dates = (
                report_key == "contract_values"
                or (report_key == "invoices" and report_view == "period")
                or (report_key == "checks" and report_view == "period")
            )
            if report_key == "contract_values":
                st.markdown('<div class="panel-divider"></div>', unsafe_allow_html=True)
                fc1, fc2, fc3 = st.columns([1.2, 1.2, 0.9], gap="small")
                with fc1:
                    sidebar_date_from = st.date_input(
                        "من تاريخ",
                        value=None,
                        key="financial_from",
                        format="DD/MM/YYYY",
                    )
                with fc2:
                    sidebar_date_to = st.date_input(
                        "إلى تاريخ",
                        value=None,
                        key="financial_to",
                        format="DD/MM/YYYY",
                    )
                with fc3:
                    st.markdown('<div class="desktop-spacer" style="height:26px"></div>', unsafe_allow_html=True)
                    if st.button("🔍 عرض التقرير", key="financial_search_btn", type="primary", use_container_width=True):
                        st.session_state["contract_values_loaded"] = True
            elif report_key == "invoices" and show_financial_dates:
                st.markdown('<div class="panel-divider"></div>', unsafe_allow_html=True)
                fc1, fc2 = st.columns(2, gap="small")
                with fc1:
                    sidebar_date_from = st.date_input(
                        "من تاريخ",
                        value=None,
                        key="financial_from",
                        format="DD/MM/YYYY",
                    )
                with fc2:
                    sidebar_date_to = st.date_input(
                        "إلى تاريخ",
                        value=None,
                        key="financial_to",
                        format="DD/MM/YYYY",
                    )
            elif report_key == "checks":
                st.markdown('<div class="panel-divider"></div>', unsafe_allow_html=True)
                if report_view == "period":
                    fc1, fc2, fc3 = st.columns([1.2, 1, 1], gap="small")
                    with fc1:
                        sidebar_check_date_field = st.selectbox(
                            "حقل التاريخ",
                            options=[CHECK_DATE, RECEIPT_DATE],
                            format_func=lambda field: {
                                CHECK_DATE: "تاريخ الشيك",
                                RECEIPT_DATE: "تاريخ استلام شيك",
                            }[field],
                            key="checks_date_field",
                        )
                    with fc2:
                        sidebar_date_from = st.date_input(
                            "من تاريخ",
                            value=None,
                            key="checks_financial_from",
                            format="DD/MM/YYYY",
                        )
                    with fc3:
                        sidebar_date_to = st.date_input(
                            "إلى تاريخ",
                            value=None,
                            key="checks_financial_to",
                            format="DD/MM/YYYY",
                        )
                else:
                    fc1, fc2 = st.columns(2, gap="small")
                    with fc1:
                        sidebar_check_number_prefix = st.text_input(
                            "بواسطة رقم شيك",
                            placeholder="اكتب بداية رقم الشيك...",
                            key="checks_search_number_prefix",
                        )
                    with fc2:
                        sidebar_check_purpose = st.selectbox(
                            "بواسطة الغرض من اصدار الشيك",
                            options=[None, *PURPOSE_FILTER_OPTIONS],
                            format_func=lambda purpose: purpose if purpose is not None else "الكل",
                            key="checks_search_purpose",
                        )
            elif report_key == "guarantee_checks":
                st.markdown('<div class="panel-divider"></div>', unsafe_allow_html=True)
                fc1, fc2 = st.columns(2, gap="small")
                with fc1:
                    sidebar_date_from = st.date_input(
                        "من تاريخ",
                        value=GUARANTEE_DEFAULT_START_DATE,
                        key="guarantee_checks_from",
                        format="DD/MM/YYYY",
                    )
                with fc2:
                    sidebar_date_to = st.date_input(
                        "إلى تاريخ",
                        value=GUARANTEE_DEFAULT_END_DATE,
                        key="guarantee_checks_to",
                        format="DD/MM/YYYY",
                    )

    normalized_app_mode = " ".join(str(app_mode or "").split())
    if normalized_app_mode == "تقارير مالية":
        if report_key == "contract_values":
            if not st.session_state.get("contract_values_loaded", False):
                st.info("اختر الفترة الزمنية أعلاه (أو اتركها فارغة لعرض الكل) ثم اضغط على «عرض التقرير».")
                return
            render_contract_values_report(
                conn,
                date_from=sidebar_date_from,
                date_to=sidebar_date_to,
                show_date_filters=False,
            )
            return
        if report_key == "invoices":
            render_invoices_report(
                conn,
                view_key=report_view,
                date_from=sidebar_date_from,
                date_to=sidebar_date_to,
            )
            return
        if report_key == "checks":
            render_checks_report(
                conn,
                view_key=report_view,
                date_field=sidebar_check_date_field,
                date_from=sidebar_date_from,
                date_to=sidebar_date_to,
                check_number_prefix=sidebar_check_number_prefix,
                check_purpose=sidebar_check_purpose,
            )
            return
        if report_key == "guarantee_letters":
            render_guarantee_letters_report(conn)
            return
        if report_key == "guarantee_checks":
            render_guarantee_checks_report(
                conn,
                date_from=sidebar_date_from,
                date_to=sidebar_date_to,
            )
            return
        if report_key == "social_insurance":
            render_social_insurance_report(conn)
            return
        if report_key == "executive_summary":
            render_executive_summary_report(conn)
            return
        return

    if not company_name or not project_name:
        st.info("اختر المصنع والشركة والمشروع من شريط التصفية أعلاه لعرض النتائج.")
        return

    if not type_key:
        st.info("لا توجد أنواع بيانات متاحة للشركة والمشروع المحددين.")
        return

    resolved_factory_name = factory_name or fetch_company_factory_name(conn, company_name)

    chips = [
        ("المصنع:", resolved_factory_name or "الكل"),
        ("الشركة:", company_name),
        ("المشروع:", project_name),
        ("القسم:", type_label or type_key),
    ]
    chips_html = "".join(
        f'<span class="context-chip"><span class="context-chip-label">{html.escape(lbl)}</span>'
        f'<span class="context-chip-val">{html.escape(str(val))}</span></span>'
        for lbl, val in chips
    )
    st.markdown(f'<div class="context-breadcrumb">{chips_html}</div>', unsafe_allow_html=True)

    # =======================
    # Financial Report Mode
    # =======================
    if type_key == "financial_report":
        df_summary = fetch_contract_summary_view(conn, company_name, project_name)
        if df_summary.empty:
            st.warning("لم يتم العثور على ملخص العقد لهذا المشروع.")
            return
        row = df_summary.iloc[0]

        st.markdown(
            f"""
            <div class="fin-head">
                <div class="line">
                    <strong>المصنع:</strong> {html.escape(resolved_factory_name or '—')}
                    &nbsp;&nbsp;|&nbsp;&nbsp;
                    <strong>الشركة:</strong> {html.escape(company_name or '—')}
                    &nbsp;&nbsp;|&nbsp;&nbsp;
                    <strong>المشروع:</strong> {html.escape(project_name or '—')}
                    &nbsp;&nbsp;|&nbsp;&nbsp;
                    <strong>تاريخ التعاقد:</strong> {_format_date_arabic(row.get("تاريخ التعاقد", "—"))}
                </div>
                <span class="badge">تقرير مالي</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        summary_pairs = _row_to_pairs_from_data(row)
        if summary_pairs:
            left_items, right_items = _split_pairs_two_columns(summary_pairs)
            st.markdown('<h3 class="hsec">ملخص المشروع</h3>', unsafe_allow_html=True)
            fin_panel_two_tables(left_items=left_items, right_items=right_items)

        g_date_from = st.session_state.get("g_from")
        g_date_to = st.session_state.get("g_to")
        title_summary = compose_pdf_title(company_name, project_name, "ملخص", g_date_from, g_date_to, factory=resolved_factory_name)
        title_flow    = compose_pdf_title(company_name, project_name, "دفتر التدفق", g_date_from, g_date_to, factory=resolved_factory_name)
        title_all     = compose_pdf_title(company_name, project_name, "ملخص + دفتر التدفق", g_date_from, g_date_to, factory=resolved_factory_name)

        xlsx_sum = make_excel_bytes(df_summary, sheet_name="ملخص", title_line=title_summary, put_logo=False)
        pdf_sum = make_pdf_bytes(_format_numbers_for_display(df_summary), title_line=title_summary)
        sc1, sc2 = st.columns(2, gap="small")
        if xlsx_sum:
            with sc1:
                st.download_button(
                    "📥 تنزيل الملخص (Excel)",
                    xlsx_sum,
                    file_name=_safe_filename(f"ملخص_{company_name}_{project_name}.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        with sc2 if xlsx_sum else sc1:
            st.download_button(
                "📄 تنزيل الملخص (PDF)",
                pdf_sum,
                file_name=_safe_filename(f"ملخص_{company_name}_{project_name}.pdf"),
                mime="application/pdf",
                use_container_width=True,
            )

        st.markdown('<hr class="hr-accent"/>', unsafe_allow_html=True)

        st.markdown('<h3 class="hsec">دفتر التدفق (v_financial_flow)</h3>', unsafe_allow_html=True)
        df_flow_raw = fetch_financial_flow_view(conn, company_name, project_name, g_date_from, g_date_to)
        filter_cols = list(df_flow_raw.drop(columns=["companyid", "contractid", "delta"], errors="ignore").columns)
        g_date_from, g_date_to, col_search, term = _render_advanced_table_filters(filter_cols, key_prefix="flow")

        if df_flow_raw.empty:
            st.info("لا توجد حركات مطابقة ضمن النطاق المحدد.")
            return

        df_flow = df_flow_raw
        if col_search and term and col_search in df_flow.columns:
            df_flow = df_flow[df_flow[col_search].astype(str).str.contains(str(term), case=False, na=False)]
            if df_flow.empty:
                st.info("لا توجد نتائج بعد تطبيق البحث.")
                return

        df_flow_display = df_flow.drop(columns=["companyid", "contractid", "delta"], errors="ignore")

        flow_col_config = {}
        for col in df_flow_display.columns:
            if "رابط" in str(col):
                flow_col_config[col] = st.column_config.LinkColumn(
                    label=col,
                    display_text="🔗 فتح الرابط",
                )

        with st.container(border=True):
            render_selectable_dataframe(
                df_flow_display,
                key="financial_flow_table",
                column_config=flow_col_config,
                hide_index=True,
            )

        st.markdown('<div class="export-section-title">تصدير دفتر التدفق</div>', unsafe_allow_html=True)
        xlsx_flow = make_excel_bytes(df_flow_display, sheet_name="دفتر_التدفق", title_line=title_flow, put_logo=False)
        pdf_flow = make_pdf_bytes(
            _format_numbers_for_display(df_flow_display, no_comma_cols=["رقم الشيك"]),
            title_line=title_flow
        )
        ec1, ec2, ec3 = st.columns(3, gap="small")
        if xlsx_flow:
            with ec1:
                st.download_button(
                    "📥 Excel",
                    xlsx_flow,
                    file_name=_safe_filename(f"دفتر_التدفق_{company_name}_{project_name}.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        with ec2:
            st.download_button(
                "📄 CSV",
                make_csv_utf8(df_flow_display),
                file_name=_safe_filename(f"دفتر_التدفق_{company_name}_{project_name}.csv"),
                mime="text/csv",
                use_container_width=True,
            )
        with ec3:
            st.download_button(
                "📑 PDF",
                pdf_flow,
                file_name=_safe_filename(f"دفتر_التدفق_{company_name}_{project_name}.pdf"),
                mime="application/pdf",
                use_container_width=True,
            )

        link_cols = [c for c in df_flow_display.columns if "رابط" in str(c)]
        if link_cols:
            zip_cols = st.columns(len(link_cols), gap="small")
            for idx, lc in enumerate(link_cols):
                btn_label = (
                    "كل المستخلصات (ZIP)" if "مستخلص" in str(lc)
                    else "كل الشيكات (ZIP)" if "شيك" in str(lc)
                    else f"{lc} (ZIP)"
                )
                with zip_cols[idx]:
                    _render_zip_download_section(
                        df_flow_display,
                        lc,
                        btn_label,
                        f"{lc}_{company_name}_{project_name}.zip",
                        key=f"zip_flow_{lc}_{company_name}_{project_name}",
                    )

        st.markdown('<div class="export-section-title">تنزيل تقرير موحّد</div>', unsafe_allow_html=True)
        excel_two = make_excel_combined_two_sheets(
            {"ملخص": df_summary, "دفتر_التدفق": df_flow_display},
            titles={"ملخص": title_summary, "دفتر_التدفق": title_flow}, put_logo=False
        )
        excel_one = make_excel_single_sheet_stacked(
            {"ملخص": df_summary, "دفتر_التدفق": df_flow_display},
            title_line=title_all, sheet_name="تقرير_موحد", put_logo=False
        )
        pdf_all = make_pdf_combined(
            _format_numbers_for_display(df_summary),
            _format_numbers_for_display(df_flow_display, no_comma_cols=["رقم الشيك"]),
            title_line=title_all
        )
        uc1, uc2, uc3 = st.columns(3, gap="small")
        if excel_two:
            with uc1:
                st.download_button(
                    "📥 Excel موحّد (ورقتان)",
                    excel_two,
                    file_name=_safe_filename(f"تقرير_مالي_{company_name}_{project_name}_ورقتين.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        if excel_one:
            with uc2:
                st.download_button(
                    "📥 Excel موحّد (ورقة واحدة)",
                    excel_one,
                    file_name=_safe_filename(f"تقرير_مالي_{company_name}_{project_name}_ورقة_واحدة.xlsx"),
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
        with uc3:
            st.download_button(
                "📑 PDF موحّد (ملخص + دفتر)",
                pdf_all,
                file_name=_safe_filename(f"تقرير_مالي_{company_name}_{project_name}.pdf"),
                mime="application/pdf",
                use_container_width=True,
            )
        return

    # =======================
    # Other data types
    # =======================
    df_raw = fetch_data(conn, company_name, project_name, type_key)
    if df_raw.empty:
        st.warning("لا توجد بيانات مطابقة للاختيارات المحددة.")
        return

    g_date_from, g_date_to, search_column, search_term = _render_advanced_table_filters(
        list(df_raw.columns),
        key_prefix=f"generic_{type_key}",
    )

    df = _apply_date_filter(df_raw, g_date_from, g_date_to)
    if search_column and search_term and search_column in df.columns:
        df = df[df[search_column].astype(str).str.contains(str(search_term), case=False, na=False)]
    if df.empty:
        st.info("لا توجد نتائج بعد تطبيق معيار التصفية أو البحث.")
        return

    column_config = {
        col: st.column_config.LinkColumn(label=col, display_text="فتح الرابط")
        for col in df.columns if "رابط" in str(col)
    }

    st.markdown('<h3 class="hsec">البيانات</h3>', unsafe_allow_html=True)
    with st.container(border=True):
        render_selectable_dataframe(
            df,
            key=f"generic_data_table_{type_key}",
            column_config=column_config,
            hide_index=True,
        )
    if type_key not in {"contract", "guarantee"}:
        _render_dataframe_summary(df, title="ملخص للبيانات", data_type=type_key)

    title_generic = compose_pdf_title(company_name, project_name, type_label, g_date_from, g_date_to, factory=resolved_factory_name)

    st.markdown('<div class="export-section-title">تصدير البيانات</div>', unsafe_allow_html=True)
    xlsx_bytes = make_excel_bytes(df, sheet_name="البيانات", title_line=title_generic, put_logo=False)
    pdf_bytes = make_pdf_bytes(_format_numbers_for_display(df), title_line=title_generic)
    gc1, gc2, gc3 = st.columns(3, gap="small")
    if xlsx_bytes:
        with gc1:
            st.download_button(
                "📥 Excel (XLSX)",
                xlsx_bytes,
                file_name=_safe_filename(f"{type_key}_{company_name}_{project_name}.xlsx"),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
    with gc2:
        st.download_button(
            "📄 CSV (UTF-8)",
            make_csv_utf8(df),
            file_name=_safe_filename(f"{type_key}_{company_name}_{project_name}.csv"),
            mime="text/csv",
            use_container_width=True,
        )
    with gc3:
        st.download_button(
            "📑 PDF",
            pdf_bytes,
            file_name=_safe_filename(f"{type_key}_{company_name}_{project_name}.pdf"),
            mime="application/pdf",
            use_container_width=True,
        )

    link_cols = [c for c in df.columns if "رابط" in str(c)]
    if link_cols:
        lbl = "كل المستخلصات (ZIP)" if type_label and "مستخلص" in str(type_label) else "كل المرفقات (ZIP)"
        _render_zip_download_section(
            df,
            link_cols[0],
            lbl,
            f"{type_label or 'الملفات'}_{company_name}_{project_name}.zip",
            key=f"zip_generic_{type_key}_{company_name}_{project_name}",
        )


if __name__ == "__main__":
    main()