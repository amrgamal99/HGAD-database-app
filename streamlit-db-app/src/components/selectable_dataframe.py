"""Self-contained interactive dataframe component with Excel-like Count, Sum, and Average status bar."""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
import hashlib
import html
import math
import re
from typing import Any, Iterable, Optional

import numpy as np
import pandas as pd
import streamlit as st
from streamlit.errors import StreamlitAPIException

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


def _flatten_html(raw_html: str) -> str:
    """Collapse indented HTML/CSS lines so Streamlit never treats them as Markdown code blocks."""
    return "".join(line.strip() for line in raw_html.strip().splitlines())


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

    Rejects booleans, dates/timestamps, URLs, NaN/Inf, IDs, and non-numeric text.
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
    if text.lower().startswith(("http://", "https://")):
        return None

    is_negative = False
    text = _strip_currencies(text)
    if text.startswith("(") and text.endswith(")") and len(text) > 2:
        is_negative = True
        text = text[1:-1].strip()
        text = _strip_currencies(text)

    if not text:
        return None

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


def _build_css() -> str:
    return _flatten_html(
        """
        <style>
        [data-testid="stAppViewContainer"] .main .block-container {
            padding-bottom: 5.5rem !important;
        }
        .sel-inline-hint {
            margin: 8px 0 10px 0;
            padding: 10px 14px;
            border-radius: 12px;
            border: 1px dashed rgba(148, 163, 184, 0.35);
            background: #0b1220;
            color: #9fb2d9;
            font-size: 13px;
            font-weight: 600;
            text-align: right;
            direction: rtl;
        }
        .sel-inline-bar {
            margin: 8px 0 12px 0;
            padding: 12px 14px;
            border-radius: 14px;
            border: 1px solid rgba(33, 115, 70, 0.65);
            background: linear-gradient(135deg, #0b1628 0%, #0d2118 100%);
            box-shadow: 0 6px 20px rgba(3, 10, 30, 0.32);
            direction: rtl;
            text-align: right;
        }
        .sel-inline-header {
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 8px;
            margin-bottom: 10px;
            color: #d1fae5;
            font-size: 13px;
            font-weight: 700;
        }
        .sel-inline-badge {
            background: rgba(33, 115, 70, 0.35);
            border: 1px solid rgba(52, 211, 153, 0.35);
            color: #ecfdf5;
            border-radius: 999px;
            padding: 2px 10px;
            font-size: 12px;
            font-weight: 700;
        }
        .sel-inline-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(150px, 1fr));
            gap: 10px;
        }
        .sel-metric-card {
            background: rgba(15, 23, 42, 0.86);
            border: 1px solid #23324d;
            border-radius: 10px;
            padding: 9px 12px;
            text-align: right;
        }
        .sel-metric-card.is-sum {
            background: rgba(33, 115, 70, 0.25);
            border-color: rgba(52, 211, 153, 0.45);
        }
        .sel-metric-label {
            color: #9fb2d9;
            font-size: 12px;
            font-weight: 700;
            margin-bottom: 4px;
        }
        .sel-metric-value {
            color: #f8fafc;
            font-size: 18px;
            font-weight: 800;
            font-variant-numeric: tabular-nums;
            direction: ltr;
            unicode-bidi: isolate;
            text-align: left;
        }
        .sel-sticky-bar {
            position: fixed;
            bottom: 0;
            left: 0;
            right: 0;
            z-index: 999;
            background: linear-gradient(90deg, #164e30 0%, #217346 50%, #195d38 100%);
            color: #ffffff;
            border-top: 1px solid rgba(255, 255, 255, 0.22);
            box-shadow: 0 -4px 18px rgba(0, 0, 0, 0.28);
            padding: 8px 20px;
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 12px;
            font-size: 13px;
            direction: rtl;
        }
        .sel-sticky-left {
            display: flex;
            align-items: center;
            gap: 10px;
            font-weight: 700;
        }
        .sel-sticky-pill {
            background: rgba(255, 255, 255, 0.18);
            border: 1px solid rgba(255, 255, 255, 0.25);
            border-radius: 999px;
            padding: 2px 10px;
            font-size: 12px;
            font-weight: 700;
        }
        .sel-sticky-metrics {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 16px;
        }
        .sel-sticky-item {
            display: inline-flex;
            align-items: baseline;
            gap: 6px;
        }
        .sel-sticky-label {
            opacity: 0.9;
            font-weight: 600;
        }
        .sel-sticky-value {
            font-weight: 800;
            font-variant-numeric: tabular-nums;
            direction: ltr;
            unicode-bidi: isolate;
        }
        .sel-sticky-sum {
            background: rgba(255, 255, 255, 0.22);
            padding: 2px 10px;
            border-radius: 6px;
        }
        </style>
        """
    )


def build_inline_selection_bar_html(stats: SelectionStats) -> str:
    """Build the inline dark-theme RTL selection summary card displayed right below the table."""
    if not stats.has_selection:
        return _flatten_html(
            '<div class="sel-inline-hint">'
            "حدد خلايا (بالسحب) أو صفوفًا أو أعمدة من الجدول أعلاه لحساب العدد والمجموع والمتوسط تلقائيًا."
            "</div>"
        )

    sum_text = format_metric_number(stats.total_sum) if stats.numeric_count > 0 else "—"
    avg_text = format_metric_number(stats.average, always_decimals=True)

    cards: list[tuple[str, str, bool]] = [
        ("العدد (Count)", f"{stats.count:,}", False),
        ("العدد الرقمي (Numeric)", f"{stats.numeric_count:,}", False),
        ("المجموع (Sum)", sum_text, True),
        ("المتوسط (Average)", avg_text, False),
    ]
    if stats.numeric_count > 1:
        cards.append(("الأدنى (Min)", format_metric_number(stats.minimum), False))
        cards.append(("الأعلى (Max)", format_metric_number(stats.maximum), False))

    cards_html = "".join(
        f'<div class="sel-metric-card{" is-sum" if is_sum else ""}">'
        f'<div class="sel-metric-label">{html.escape(label)}</div>'
        f'<div class="sel-metric-value">{html.escape(val)}</div>'
        f"</div>"
        for label, val, is_sum in cards
    )

    dims_badge = f"{stats.selected_rows_count:,} صف × {stats.selected_cols_count:,} عمود ({stats.total_cells:,} خلية)"
    return _flatten_html(
        f"""
        <div class="sel-inline-bar" role="region" aria-label="ملخص التحديد">
            <div class="sel-inline-header">
                <span>ملخص الخلايا المحددة</span>
                <span class="sel-inline-badge">{html.escape(dims_badge)}</span>
            </div>
            <div class="sel-inline-grid">{cards_html}</div>
        </div>
        """
    )


def build_sticky_status_bar_html(stats: SelectionStats, total_rows: int, total_cols: int) -> str:
    """Build the sticky Excel-style bottom status bar HTML."""
    if not stats.has_selection:
        status_text = "جاهز — حدد خلايا أو صفوفًا أو أعمدة"
        pill_text = f"{total_rows:,} × {total_cols:,}"
        metrics_html = (
            '<span class="sel-sticky-item">'
            '<span class="sel-sticky-label">المجموع:</span>'
            '<span class="sel-sticky-value">—</span>'
            "</span>"
        )
    else:
        status_text = f"المحدد: {stats.selected_rows_count:,} صف × {stats.selected_cols_count:,} عمود"
        pill_text = f"{stats.total_cells:,} خلية"
        sum_text = format_metric_number(stats.total_sum) if stats.numeric_count > 0 else "—"
        avg_text = format_metric_number(stats.average, always_decimals=True)

        items: list[tuple[str, str, bool]] = [
            ("المتوسط:", avg_text, False),
            ("العدد:", f"{stats.count:,}", False),
            ("العدد الرقمي:", f"{stats.numeric_count:,}", False),
        ]
        if stats.numeric_count > 1:
            items.append(("الأدنى:", format_metric_number(stats.minimum), False))
            items.append(("الأعلى:", format_metric_number(stats.maximum), False))
        items.append(("المجموع:", sum_text, True))

        metrics_html = "".join(
            f'<span class="sel-sticky-item{" sel-sticky-sum" if is_sum else ""}">'
            f'<span class="sel-sticky-label">{html.escape(label)}</span>'
            f'<span class="sel-sticky-value">{html.escape(val)}</span>'
            f"</span>"
            for label, val, is_sum in items
        )

    return _flatten_html(
        f"""
        <div class="sel-sticky-bar" role="status" aria-live="polite">
            <div class="sel-sticky-left">
                <span>{html.escape(status_text)}</span>
                <span class="sel-sticky-pill" dir="ltr">{html.escape(pill_text)}</span>
            </div>
            <div class="sel-sticky-metrics">{metrics_html}</div>
        </div>
        """
    )


def _compute_dataset_digest(df: pd.DataFrame) -> str:
    cols_part = "|".join(str(c) for c in df.columns)
    head_part = repr(df.head(2).values.tolist()) if not df.empty else ""
    tail_part = repr(df.tail(2).values.tolist()) if len(df) > 2 else ""
    raw = f"{df.shape}::{cols_part}::{head_part}::{tail_part}"
    return hashlib.md5(raw.encode("utf-8", errors="ignore")).hexdigest()[:10]


@st.fragment
def _render_selectable_fragment(
    work_df: pd.DataFrame,
    *,
    key: str,
    data_digest: str,
    column_config: Optional[dict[str, Any]],
    hide_index: bool,
    height: Optional[int],
    use_container_width: bool,
) -> None:
    st.markdown(_build_css(), unsafe_allow_html=True)

    enable_col_select = st.checkbox(
        "تفعيل اختيار الأعمدة (أوقفها للترتيب من رأس العمود)",
        value=True,
        key=f"{key}_col_sel_toggle",
        help="في Streamlit، يؤدي تفعيل اختيار الأعمدة إلى تعطيل الترتيب بالنقر على رأس العمود.",
    )
    modes = ["multi-row", "multi-column", "multi-cell"] if enable_col_select else ["multi-row", "multi-cell"]
    mode_tag = "rc" if enable_col_select else "rs"
    grid_key = f"{key}_grid_{mode_tag}_{data_digest}"

    df_kwargs: dict[str, Any] = {
        "key": grid_key,
        "on_select": "rerun",
        "column_config": column_config,
        "hide_index": hide_index,
        "use_container_width": use_container_width,
    }
    if height is not None:
        df_kwargs["height"] = height

    try:
        event = st.dataframe(work_df, selection_mode=modes, **df_kwargs)
    except StreamlitAPIException:
        fallback_modes = ["multi-row", "multi-column"] if enable_col_select else "multi-row"
        event = st.dataframe(work_df, selection_mode=fallback_modes, **df_kwargs)

    selection = getattr(event, "selection", None)
    if selection is None and isinstance(event, dict):
        selection = event.get("selection")

    stats = compute_selection_stats(work_df, selection)
    st.session_state[f"{key}_last_stats"] = stats

    st.markdown(build_inline_selection_bar_html(stats), unsafe_allow_html=True)
    st.markdown(
        build_sticky_status_bar_html(stats, total_rows=len(work_df), total_cols=len(work_df.columns)),
        unsafe_allow_html=True,
    )


def render_selectable_dataframe(
    df: pd.DataFrame,
    *,
    key: str,
    column_config: Optional[dict[str, Any]] = None,
    hide_index: bool = True,
    height: Optional[int] = None,
    use_container_width: bool = True,
) -> SelectionStats:
    """Render an interactive dataframe with live Excel-like selection Count, Sum, and Average."""
    if df is None or df.empty:
        return SelectionStats()

    work_df = df.reset_index(drop=True)
    data_digest = _compute_dataset_digest(work_df)

    _render_selectable_fragment(
        work_df,
        key=key,
        data_digest=data_digest,
        column_config=column_config,
        hide_index=hide_index,
        height=height,
        use_container_width=use_container_width,
    )
    return st.session_state.get(f"{key}_last_stats", SelectionStats())
