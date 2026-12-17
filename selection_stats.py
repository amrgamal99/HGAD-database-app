"""Selection-to-aggregation engine for Excel-like Streamlit dataframe selections."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
import math
import re
from typing import Any, Iterable, Optional

import numpy as np
import pandas as pd

_BIDI_AND_ZERO_WIDTH_RE = re.compile(r"[\u200e\u200f\u202a-\u202e\ufeff]")
_DIGIT_TRANSLATION = str.maketrans(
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

_CURRENCY_TOKENS = (
    "L.E.",
    "ج.م",
    "ر.س",
    "د.إ",
    "USD",
    "EUR",
    "GBP",
    "EGP",
    "SAR",
    "AED",
    "KWD",
    "QAR",
    "LE",
    "$",
    "€",
    "£",
    "¥",
    "₹",
)
_CURRENCY_ALT = "|".join(re.escape(tok) for tok in _CURRENCY_TOKENS)
_LEADING_CURRENCY_RE = re.compile(rf"^(?:{_CURRENCY_ALT})\s*", re.IGNORECASE)
_TRAILING_CURRENCY_RE = re.compile(rf"\s*(?:{_CURRENCY_ALT})$", re.IGNORECASE)

_THOUSANDS_COMMA_RE = re.compile(r"^\d{1,3}(?:,\d{3})+$")
_THOUSANDS_COMMA_DEC_DOT_RE = re.compile(r"^\d{1,3}(?:,\d{3})+\.\d*$")
_THOUSANDS_DOT_DEC_COMMA_RE = re.compile(r"^\d{1,3}(?:\.\d{3})+,\d*$")
_DECIMAL_COMMA_RE = re.compile(r"^\d+,\d{1,2}$")
_PLAIN_NUMBER_RE = re.compile(r"^(?:\d+(?:\.\d*)?|\.\d+)$")


@dataclass(frozen=True)
class SelectionStats:
    """Aggregated summary metrics for the currently selected dataframe region."""

    total_cells: int = 0
    count: int = 0
    numeric_count: int = 0
    total_sum: float = 0.0
    average: Optional[float] = None
    minimum: Optional[float] = None
    maximum: Optional[float] = None
    selected_rows_count: int = 0
    selected_cols_count: int = 0

    @property
    def has_selection(self) -> bool:
        """Return True when at least one cell coordinate is selected."""
        return self.total_cells > 0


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


def is_non_empty(value: Any) -> bool:
    """Return True if a cell counts toward Excel-style non-empty Count (COUNTA)."""
    if _is_missing(value):
        return False
    if isinstance(value, str):
        cleaned = _BIDI_AND_ZERO_WIDTH_RE.sub("", value).replace("\u00a0", " ").strip()
        return len(cleaned) > 0
    if isinstance(value, (list, tuple, dict, set)):
        return len(value) > 0
    if isinstance(value, np.ndarray):
        return value.size > 0
    return True


def _strip_currencies(text: str) -> str:
    prev = None
    current = text.strip()
    while current != prev:
        prev = current
        current = _LEADING_CURRENCY_RE.sub("", current).strip()
        current = _TRAILING_CURRENCY_RE.sub("", current).strip()
    return current


def try_parse_number(value: Any) -> Optional[float]:
    """Parse numeric, currency, or percentage values into a finite float.

    Rejects booleans, dates/timestamps, NaN/Inf, IDs, and non-numeric text.
    """
    if value is None:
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

    text = _BIDI_AND_ZERO_WIDTH_RE.sub("", value).translate(_DIGIT_TRANSLATION).strip()
    if not text:
        return None

    is_negative = False
    # Handle currency placed outside accounting parentheses, e.g. "$(1,250.50)"
    text = _strip_currencies(text)
    if text.startswith("(") and text.endswith(")") and len(text) > 2:
        is_negative = True
        text = text[1:-1].strip()
        text = _strip_currencies(text)

    if not text:
        return None

    # Allow sign before or after currency symbol, e.g. "-$200.25" or "$-200.25"
    if text[0] in ("+", "-"):
        if text[0] == "-":
            is_negative = not is_negative
        text = _strip_currencies(text[1:])
    else:
        text = _strip_currencies(text)
        if text and text[0] in ("+", "-"):
            if text[0] == "-":
                is_negative = not is_negative
            text = _strip_currencies(text[1:])

    is_percent = False
    if text.endswith("%"):
        is_percent = True
        text = _strip_currencies(text[:-1])

    if not text:
        return None

    parsed: Optional[float] = None
    has_comma = "," in text
    has_dot = "." in text

    if has_comma and has_dot:
        if text.rfind(".") > text.rfind(","):
            if _THOUSANDS_COMMA_DEC_DOT_RE.match(text):
                parsed = float(text.replace(",", ""))
        else:
            if _THOUSANDS_DOT_DEC_COMMA_RE.match(text):
                parsed = float(text.replace(".", "").replace(",", "."))
    elif has_comma:
        if _THOUSANDS_COMMA_RE.match(text):
            parsed = float(text.replace(",", ""))
        elif _DECIMAL_COMMA_RE.match(text):
            parsed = float(text.replace(",", "."))
    elif _PLAIN_NUMBER_RE.match(text):
        parsed = float(text)

    if parsed is None:
        return None

    if is_negative:
        parsed = -parsed
    if is_percent:
        parsed /= 100.0

    return parsed if math.isfinite(parsed) else None


def _get_field(obj: Any, key: str, default: Any = None) -> Any:
    if obj is None:
        return default
    if isinstance(obj, dict):
        return obj.get(key, default)
    return getattr(obj, key, default)


def _normalize_selection_payload(selection: Any) -> Any:
    if selection is None:
        return None
    inner = _get_field(selection, "selection", None)
    if inner is not None:
        return inner
    return selection


def _build_column_lookup(columns: Iterable[Any]) -> tuple[dict[Any, list[int]], dict[str, list[int]]]:
    exact_map: dict[Any, list[int]] = {}
    str_map: dict[str, list[int]] = {}
    for idx, col in enumerate(columns):
        exact_map.setdefault(col, []).append(idx)
        str_map.setdefault(str(col), []).append(idx)
    return exact_map, str_map


def _resolve_column_indices(
    col_ref: Any,
    exact_map: dict[Any, list[int]],
    str_map: dict[str, list[int]],
    ncols: int,
) -> list[int]:
    if col_ref in exact_map:
        return exact_map[col_ref]
    col_str = str(col_ref)
    if col_str in str_map:
        return str_map[col_str]
    if isinstance(col_ref, int) and not isinstance(col_ref, bool) and 0 <= col_ref < ncols:
        return [col_ref]
    return []


def extract_selected_coordinates(df: pd.DataFrame, selection: Any) -> set[tuple[int, int]]:
    """Expand rows, columns, and cell tuples into a deduplicated set of (row, col) indices."""
    if df is None or df.empty:
        return set()

    payload = _normalize_selection_payload(selection)
    if payload is None:
        return set()

    nrows, ncols = df.shape
    if nrows == 0 or ncols == 0:
        return set()

    exact_map, str_map = _build_column_lookup(df.columns)
    coords: set[tuple[int, int]] = set()

    rows = _get_field(payload, "rows", ()) or ()
    for r in rows:
        if isinstance(r, (int, np.integer)) and not isinstance(r, bool):
            row_idx = int(r)
            if 0 <= row_idx < nrows:
                for c in range(ncols):
                    coords.add((row_idx, c))

    columns = _get_field(payload, "columns", ()) or ()
    for col_ref in columns:
        for col_idx in _resolve_column_indices(col_ref, exact_map, str_map, ncols):
            for r in range(nrows):
                coords.add((r, col_idx))

    cells = _get_field(payload, "cells", ()) or ()
    for cell in cells:
        if not isinstance(cell, (tuple, list)) or len(cell) < 2:
            continue
        r, col_ref = cell[0], cell[1]
        if isinstance(r, (int, np.integer)) and not isinstance(r, bool):
            row_idx = int(r)
            if 0 <= row_idx < nrows:
                for col_idx in _resolve_column_indices(col_ref, exact_map, str_map, ncols):
                    coords.add((row_idx, col_idx))

    return coords


def compute_selection_stats(df: pd.DataFrame, selection: Any) -> SelectionStats:
    """Compute Excel-style Count, Numeric Count, Sum, Average, Min, and Max for a selection."""
    coords = extract_selected_coordinates(df, selection)
    if not coords:
        return SelectionStats()

    non_empty_count = 0
    numeric_values: list[float] = []
    row_indices: set[int] = set()
    col_indices: set[int] = set()

    for r, c in coords:
        row_indices.add(r)
        col_indices.add(c)
        val = df.iat[r, c]
        if is_non_empty(val):
            non_empty_count += 1
        num = try_parse_number(val)
        if num is not None:
            numeric_values.append(num)

    numeric_count = len(numeric_values)
    if numeric_count > 0:
        total_sum = float(sum(numeric_values))
        average = total_sum / numeric_count
        minimum = min(numeric_values)
        maximum = max(numeric_values)
    else:
        total_sum = 0.0
        average = None
        minimum = None
        maximum = None

    return SelectionStats(
        total_cells=len(coords),
        count=non_empty_count,
        numeric_count=numeric_count,
        total_sum=total_sum,
        average=average,
        minimum=minimum,
        maximum=maximum,
        selected_rows_count=len(row_indices),
        selected_cols_count=len(col_indices),
    )


def format_metric_number(value: Optional[float], *, always_decimals: bool = False) -> str:
    """Format a metric number with thousands separators, or '—' when unavailable."""
    if value is None or not math.isfinite(value):
        return "—"
    if not always_decimals and abs(value - round(value)) < 1e-9:
        return f"{int(round(value)):,}"
    return f"{value:,.2f}"
