"""Shared numeric money formatting helpers for DataFrames, Streamlit UI, and Excel exports."""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
import math
import re
from typing import Any, Optional

import numpy as np
import pandas as pd
import streamlit as st

EXCEL_MONEY_FORMAT = "#,##0.00"

MIXED_TEXT_MONEY_COLUMNS: tuple[str, ...] = ("قيمه التعاقد شامله الضريبه",)

MONEY_COLUMNS: tuple[str, ...] = (
    # contract
    "قيمة التعاقد",
    "قيمه التعاقد شامله الضريبه",
    # checks
    "قيمة الشيك",
    # guarantee
    "قيمة خطاب الضمان الحالية",
    "قيمه ما تم تخفيضه في خطاب ضمان",
    # social_insurance_certificate
    "قيمة التأمين",
    # invoice & v_financial_flow
    "إجمالي المستخلص شامل الضريبة",
    "قيمة المستخلص قبل الخصومات",
    "ضريبة قيمة مضافة",
    "تأمين ابتدائي",
    "تأمين نهائي",
    "(ضريبة خصم % 1) خصم منبع",
    "(ضريبة خصم %1) خصم منبع",
    "دمغة هندسية",
    "خصم دفعة مقدمة",
    "خصم دفعة مقدمة 2",
    "خصومات موقع",
    "تامينات اجتماعية",
    "عمالة غير منتظمة",
    "استهلاك استشاري و مالي",
    "خصم تعاقدي",
    "دمغة اتحاد وتشيد",
    "ضرائب عامة",
    "اجمالي خصومات",
    "صافي المستحق بعد الخصومات",
    # supplier_monthly_cost
    "القيمة خلال الفترة",
    # v_financial_flow extras
    "المتبقي",
    "المستحق صرفه من تامينات اجتماعيه",
    # v_contract_summary (excluding percentage columns)
    "حجم الاعمال المنفذة",
    "الدفعه المقدمه",
    "التحصيلات",
    "المستحق صرفه",
    "المتبقي من دفعات المقدمه",
    "التحصيلات 2026",
    "حجم الاعمال المنفذة 2026",
    "حجم الاعمال المنفذة الفعليه 2026",
    "التحصيلات الفعليه 2026",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "مواد اوليه",
    "مواد اوليه 2026",
    "مقاولين باطن",
    "مقاولين باطن 2026",
    # Display / report aliases
    "قيمة العقود",
    "القيمة الحالية",
    "قيمة الخطاب",
    "قيمة التخفيضات",
    "قيمه شيك ضمان",
    "إجمالي القيمة",
    "إجمالي التخفيضات",
    "صافي المتبقي",
    "Cash Cover",
    "تسهيلات",
    "حجم الأعمال",
    "الإجمالي",
    "رد تامينات اجتماعيه (شيكات)",
    "فجوة التحصيل عن الأعمال",
    "فارق الأعمال 2026 (فعلي - محاسبي)",
    "فارق التحصيلات 2026 (فعلي - محاسبي)",
    "إجمالي التكاليف المباشرة",
    "قيمة 2026",
)

_BIDI_AND_TATWEEL_RE = re.compile(r"[\u0640\u200c-\u200f\u202a-\u202e\ufeff]+")
_ARABIC_NORM_TRANS = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ى": "ي", "ئ": "ي", "ة": "ه"})
_DIGIT_TRANS = str.maketrans(
    {
        "٠": "0",
        "١": "1",
        "٢": "2",
        "٣": "3",
        "٤": "4",
        "٥": "5",
        "٦": "6",
        "٧": "7",
        "٨": "8",
        "٩": "9",
        "۰": "0",
        "۱": "1",
        "۲": "2",
        "۳": "3",
        "۴": "4",
        "۵": "5",
        "۶": "6",
        "۷": "7",
        "۸": "8",
        "۹": "9",
        "٬": ",",
        "٫": ".",
        "−": "-",
        "–": "-",
        "\u00a0": " ",
        "\u202f": " ",
    }
)
_THOUSANDS_RE = re.compile(r"^[+-]?\d{1,3}(?:,\d{3})+(?:\.\d*)?$")
_PLAIN_NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$")


def _normalize_col_key(name: Any) -> str:
    if name is None:
        return ""
    cleaned = _BIDI_AND_TATWEEL_RE.sub("", str(name))
    cleaned = "".join(cleaned.split())
    return cleaned.translate(_ARABIC_NORM_TRANS).lower()


_NORMALIZED_MONEY_COLUMNS = frozenset(_normalize_col_key(c) for c in MONEY_COLUMNS)
_NORMALIZED_MIXED_TEXT_MONEY_COLUMNS = frozenset(_normalize_col_key(c) for c in MIXED_TEXT_MONEY_COLUMNS)


def is_money_column(col_name: Any) -> bool:
    """Return True if col_name is a money/amount column."""
    return _normalize_col_key(col_name) in _NORMALIZED_MONEY_COLUMNS


def is_mixed_text_money_column(col_name: Any) -> bool:
    """Return True if col_name may legally store either text flags or numeric amounts."""
    return _normalize_col_key(col_name) in _NORMALIZED_MIXED_TEXT_MONEY_COLUMNS


def is_percentage_column(col_name: Any) -> bool:
    """Return True for percentage columns, excluding money tax columns containing '%'."""
    if is_money_column(col_name):
        return False
    norm = _normalize_col_key(col_name)
    return "نسبه" in norm or "%" in norm


def _is_missing(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, (list, tuple, dict, set, np.ndarray)):
        return False
    try:
        res = pd.isna(value)
        if isinstance(res, (bool, np.bool_)):
            return bool(res)
    except Exception:
        pass
    return False


def parse_numeric_scalar(value: Any) -> Optional[float]:
    """Parse an int/float/Decimal or numeric string (with optional commas) into a finite float."""
    if _is_missing(value):
        return None
    if isinstance(value, (bool, np.bool_)):
        return None
    if isinstance(value, (date, datetime, pd.Timestamp, np.datetime64)):
        return None
    if isinstance(value, (int, float, np.number, Decimal)):
        try:
            num = float(value)
        except (TypeError, ValueError, OverflowError):
            return None
        return num if math.isfinite(num) else None
    if not isinstance(value, str):
        return None

    text = _BIDI_AND_TATWEEL_RE.sub("", value).translate(_DIGIT_TRANS).strip()
    if not text or text.lower() in ("nan", "none", "null", "-"):
        return None
    if text.lower().startswith(("http://", "https://")):
        return None

    if _THOUSANDS_RE.match(text):
        num = float(text.replace(",", ""))
        return num if math.isfinite(num) else None
    if _PLAIN_NUM_RE.match(text):
        num = float(text)
        return num if math.isfinite(num) else None
    return None


def coerce_money_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Safely convert money columns to float64 while preserving NULLs and mixed text labels."""
    if df is None or df.empty:
        return pd.DataFrame() if df is None else df.copy()

    out = df.copy()
    for col in out.columns:
        if not is_money_column(col) or is_percentage_column(col):
            continue

        series = out[col]
        values = series.tolist()
        non_null_indices: list[int] = []
        parsed_values: list[float] = []
        all_non_null_numeric = True
        converted: list[float] = []

        for idx, val in enumerate(values):
            if _is_missing(val) or (isinstance(val, str) and not val.strip()):
                converted.append(np.nan)
                continue
            non_null_indices.append(idx)
            num = parse_numeric_scalar(val)
            if num is None:
                all_non_null_numeric = False
                break
            parsed_values.append(num)
            converted.append(num)

        if non_null_indices and all_non_null_numeric:
            out[col] = pd.Series(converted, index=out.index, dtype="float64")
        elif is_mixed_text_money_column(col) and not non_null_indices:
            # Keep empty/NULL values clean when mixed column is all NULL
            out[col] = series.where(~series.isna(), None)

    return out


def prepare_money_display_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Prepare a DataFrame for Streamlit UI rendering with numeric money columns and safe mixed text."""
    if df is None:
        return pd.DataFrame()
    out = coerce_money_columns(df)
    if out.empty:
        return out

    for col in out.columns:
        if not is_mixed_text_money_column(col) or pd.api.types.is_numeric_dtype(out[col]):
            continue

        formatted_vals: list[Optional[str]] = []
        for val in out[col].tolist():
            if _is_missing(val) or (isinstance(val, str) and not val.strip()):
                formatted_vals.append(None)
                continue
            num = parse_numeric_scalar(val)
            if num is not None:
                formatted_vals.append(f"{num:,.2f}")
            else:
                formatted_vals.append(str(val).strip())
        out[col] = pd.Series(formatted_vals, index=out.index, dtype=object)

    return out


def build_money_column_config(
    df: pd.DataFrame,
    existing_config: Optional[dict[str, Any]] = None,
) -> dict[str, Any]:
    """Build st.column_config entries using NumberColumn(format='localized') for numeric money columns."""
    config: dict[str, Any] = dict(existing_config or {})
    if df is None or df.empty:
        return config

    for col in df.columns:
        if col in config:
            continue
        if is_money_column(col) and not is_percentage_column(col) and pd.api.types.is_numeric_dtype(df[col]):
            config[col] = st.column_config.NumberColumn(
                label=str(col),
                format="localized",
                step=0.01,
            )
    return config


def format_money_text(value: Any, *, decimals: int = 2) -> str:
    """Format a scalar money value with commas for text/HTML summary views, preserving NULL as ''."""
    num = parse_numeric_scalar(value)
    if num is None:
        if _is_missing(value):
            return ""
        text = str(value).strip()
        return "" if text.lower() in ("nan", "none", "null") else text
    return f"{num:,.{decimals}f}"


def format_percentage_text(value: Any) -> str:
    """Format a percentage scalar without thousands money formatting, keeping '%' suffix."""
    if _is_missing(value):
        return ""
    text = str(value).strip()
    if not text or text.lower() in ("nan", "none", "null"):
        return ""
    if text.endswith("%"):
        return text
    num = parse_numeric_scalar(text)
    if num is None:
        return f"{text}%"
    if abs(num - round(num)) < 1e-9:
        return f"{int(round(num))}%"
    return f"{num:g}%"
