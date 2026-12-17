"""Excel-like Streamlit Data Grid with live interactive Count, Sum & Average status bar."""

from __future__ import annotations

import hashlib
import html
from io import BytesIO
from typing import Optional

import numpy as np
import pandas as pd
import streamlit as st

from selection_stats import (
    SelectionStats,
    compute_selection_stats,
    format_metric_number,
)

st.set_page_config(
    page_title="Excel-Like Data Grid | Interactive Status Bar",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)


def _flatten_html(raw_html: str) -> str:
    """Collapse indented HTML/CSS lines so Streamlit never treats them as code blocks."""
    return "".join(line.strip() for line in raw_html.strip().splitlines())


def _get_sample_datasets() -> dict[str, pd.DataFrame]:
    """Return built-in sample datasets exercising mixed types, currencies, NaNs, and RTL."""
    en_df = pd.DataFrame(
        {
            "Project ID": ["PRJ-101", "PRJ-102", "PRJ-103", "PRJ-104", "PRJ-105", "PRJ-106", "PRJ-107", "PRJ-108"],
            "Department": ["Civil", "MEP", "Facade", "Civil", "MEP", "Interior", "Facade", "Logistics"],
            "Region": ["Cairo", "Alexandria", "New Capital", "Giza", "Cairo", "New Capital", "Delta", "Alexandria"],
            "Quantity": [120, 45, 80, np.nan, 60, 210, 35, 90],
            "Unit Price": [350.0, 1250.5, 980.0, 420.0, np.nan, 185.75, 2100.0, 140.0],
            "Budget": ["$45,200.50", "$58,000.00", "$79,500", "($3,100.00)", "$41,250.25", "EGP 39,000", "$75,000.00", "$12,600"],
            "Actual Cost": [42000.0, 56272.5, 78400.0, np.nan, 39800.0, 39007.5, 73500.0, 12600.0],
            "Completion": ["95%", "85%", "100%", "40%", "78.5%", "92%", np.nan, "100%"],
            "Target Date": ["2026-03-15", "2026-04-30", "2026-05-12", "2026-06-01", "2026-07-18", "2026-08-22", "2026-09-10", "2026-10-05"],
            "Approved": [True, True, True, False, True, True, False, True],
            "Notes": ["On schedule", "Pending invoice", "Completed", "Scope credit", np.nan, "Verified", "Awaiting inspection", "Closed"],
        }
    )

    ar_df = pd.DataFrame(
        {
            "كود البند": ["ITM-01", "ITM-02", "ITM-03", "ITM-04", "ITM-05", "ITM-06", "ITM-07"],
            "الشركة": ["أتريم", "داود النصر", "الاتحاد المصري", "جريد", "أتريم", "القمزي", "داود النصر"],
            "المشروع": ["مدينة نور V4", "بلوم فيلد", "نور هاندريل", "موقع القمزي", "ميفيدا جاردن", "إيست شاير", "حدائق نور"],
            "البند": ["أعمال ألوميتال", "كلادينج واجهات", "هاندريل زجاج", "لوفر ومظلات", "أبواب وشبابيك", "واجهات استركشر", "صيانة دورية"],
            "قيمة التعاقد": [7703458.0, 7406888.0, 15962242.95, 987450.0, 37114316.6, 528525.0, 4456656.0],
            "المنصرف": ["4,250,000 ج.م", "5,100,500 ج.م", "10,000,000 ج.م", "500,000 ج.م", "21,400,000.50 ج.م", "(120,000)", np.nan],
            "المتبقي": [3453458.0, 2306388.0, 5962242.95, 487450.0, 15714316.1, 648525.0, 4456656.0],
            "نسبة الإنجاز": ["55%", "69%", "63%", "51%", "58%", "25%", "0%"],
            "تاريخ التعاقد": ["2026-04-30", "2025-08-25", "2026-04-29", "2026-05-30", "2026-08-11", "2025-10-22", "2026-08-13"],
            "ملاحظات": ["دفعة جارية", "مستخلص رقم 3", "مطابق للمواصفات", np.nan, "مرحلة أولى", "تسوية رصيد", "لم يبدأ الصرف"],
        }
    )

    return {
        "Financial Projects (EN — Mixed Types & Currencies)": en_df,
        "المشاريع المالية (AR — RTL Sample)": ar_df,
    }


@st.cache_data(show_spinner=False)
def load_excel_sheets(file_bytes: bytes, filename: str) -> list[str]:
    """Inspect sheet names in an uploaded Excel workbook."""
    engine = "openpyxl" if filename.lower().endswith(".xlsx") else None
    with pd.ExcelFile(BytesIO(file_bytes), engine=engine) as xls:
        return list(xls.sheet_names)


@st.cache_data(show_spinner=False)
def load_dataframe(file_bytes: bytes, filename: str, sheet_name: Optional[str] = None) -> pd.DataFrame:
    """Load a CSV or Excel file safely with multi-encoding and delimiter fallback."""
    lower = filename.lower()
    if lower.endswith((".xlsx", ".xls")):
        engine = "openpyxl" if lower.endswith(".xlsx") else None
        return pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name or 0, engine=engine)

    last_error: Optional[Exception] = None
    for encoding in ("utf-8-sig", "utf-8", "cp1256", "latin-1"):
        try:
            df = pd.read_csv(BytesIO(file_bytes), encoding=encoding)
            if df.shape[1] == 1:
                # Retry with Python sniffer for semicolon/tab-delimited CSV exports
                sniffed = pd.read_csv(BytesIO(file_bytes), encoding=encoding, sep=None, engine="python")
                if sniffed.shape[1] > 1:
                    return sniffed
            return df
        except Exception as exc:
            last_error = exc
    raise ValueError(f"Unable to parse CSV file '{filename}': {last_error}")


def _to_excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Data")
    buffer.seek(0)
    return buffer.getvalue()


def _to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig")


def _inject_styles(is_rtl: bool) -> None:
    direction_css = (
        "[data-testid='stAppViewContainer'] .main .block-container { direction: rtl; text-align: right; }"
        if is_rtl
        else ""
    )
    css = _flatten_html(
        f"""
        <style>
        [data-testid="stAppViewContainer"] .main .block-container {{
            padding-top: 1.5rem;
            padding-bottom: 5.5rem;
        }}
        {direction_css}
        div[data-testid="stMetric"] {{
            background: rgba(15, 23, 42, 0.04);
            border: 1px solid rgba(148, 163, 184, 0.28);
            border-radius: 10px;
            padding: 10px 14px;
        }}
        div[data-testid="stMetricValue"] {{
            font-variant-numeric: tabular-nums;
            font-weight: 700;
        }}
        .excel-status-bar {{
            position: fixed;
            bottom: 0;
            left: 0;
            right: 0;
            z-index: 999;
            background: linear-gradient(90deg, #185c37 0%, #217346 50%, #1b633c 100%);
            color: #ffffff;
            border-top: 1px solid rgba(255, 255, 255, 0.22);
            box-shadow: 0 -4px 18px rgba(0, 0, 0, 0.22);
            padding: 8px 20px;
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            justify-content: space-between;
            gap: 12px;
            font-family: "Segoe UI", Tahoma, sans-serif;
            font-size: 13px;
            direction: {"rtl" if is_rtl else "ltr"};
        }}
        .excel-status-left {{
            display: flex;
            align-items: center;
            gap: 10px;
            font-weight: 600;
            opacity: 0.96;
        }}
        .excel-status-pill {{
            background: rgba(255, 255, 255, 0.16);
            border: 1px solid rgba(255, 255, 255, 0.24);
            border-radius: 999px;
            padding: 2px 10px;
            font-size: 12px;
            font-weight: 600;
        }}
        .excel-status-metrics {{
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 18px;
        }}
        .excel-stat-item {{
            display: inline-flex;
            align-items: baseline;
            gap: 6px;
        }}
        .excel-stat-label {{
            opacity: 0.86;
            font-weight: 500;
        }}
        .excel-stat-value {{
            font-weight: 700;
            font-variant-numeric: tabular-nums;
            direction: ltr;
            unicode-bidi: isolate;
        }}
        .excel-stat-sum {{
            background: rgba(255, 255, 255, 0.2);
            padding: 2px 10px;
            border-radius: 6px;
        }}
        </style>
        """
    )
    st.markdown(css, unsafe_allow_html=True)


def _render_status_bar(stats: SelectionStats, is_rtl: bool, total_rows: int, total_cols: int) -> None:
    """Render a sticky Excel-style bottom status bar with live selection statistics."""
    if not stats.has_selection:
        status_text = "جاهز — حدد خلايا أو صفوفًا أو أعمدة" if is_rtl else "Ready — Select cells, rows, or columns"
        grid_badge = f"{total_rows:,} × {total_cols:,}"
        items_html = (
            f'<span class="excel-stat-item">'
            f'<span class="excel-stat-label">{"المجموع:" if is_rtl else "Sum:"}</span>'
            f'<span class="excel-stat-value">—</span>'
            f"</span>"
        )
    else:
        status_text = (
            f"المحدد: {stats.selected_rows_count:,} صف × {stats.selected_cols_count:,} عمود"
            if is_rtl
            else f"Selected: {stats.selected_rows_count:,} row(s) × {stats.selected_cols_count:,} col(s)"
        )
        grid_badge = f"{stats.total_cells:,} {'خلية' if is_rtl else 'cells'}"

        sum_display = format_metric_number(stats.total_sum) if stats.numeric_count > 0 else "—"
        avg_display = format_metric_number(stats.average, always_decimals=True)

        parts: list[tuple[str, str, bool]] = [
            ("المتوسط:" if is_rtl else "Average:", avg_display, False),
            ("العدد:" if is_rtl else "Count:", f"{stats.count:,}", False),
            ("العدد الرقمي:" if is_rtl else "Numerical Count:", f"{stats.numeric_count:,}", False),
        ]
        if stats.numeric_count > 1:
            parts.append(("الأدنى:" if is_rtl else "Min:", format_metric_number(stats.minimum), False))
            parts.append(("الأعلى:" if is_rtl else "Max:", format_metric_number(stats.maximum), False))
        parts.append(("المجموع:" if is_rtl else "Sum:", sum_display, True))

        items_html = "".join(
            f'<span class="excel-stat-item{" excel-stat-sum" if is_sum else ""}">'
            f'<span class="excel-stat-label">{html.escape(label)}</span>'
            f'<span class="excel-stat-value">{html.escape(val)}</span>'
            f"</span>"
            for label, val, is_sum in parts
        )

    bar_html = _flatten_html(
        f"""
        <div class="excel-status-bar" role="status" aria-live="polite">
            <div class="excel-status-left">
                <span>{html.escape(status_text)}</span>
                <span class="excel-status-pill" dir="ltr">{html.escape(grid_badge)}</span>
            </div>
            <div class="excel-status-metrics">{items_html}</div>
        </div>
        """
    )
    st.markdown(bar_html, unsafe_allow_html=True)


def _apply_filters_and_sort(df: pd.DataFrame) -> tuple[pd.DataFrame, str]:
    """Render search, column filter, and sort controls; return filtered DataFrame + state signature."""
    c_mode, c_search = st.columns([1.3, 1.7], gap="medium")
    with c_mode:
        sel_mode_label = st.radio(
            "Selection Mode",
            options=["Cells, Rows & Columns", "Cells & Rows (Header Sort)"],
            horizontal=True,
            key="grid_selection_mode",
            help=(
                "Streamlit disables header-click sorting when column selection is enabled. "
                "Switch to 'Cells & Rows (Header Sort)' for click-to-sort headers, or use the Sort controls below."
            ),
        )
    with c_search:
        search_query = st.text_input(
            "Global Search",
            placeholder="Type to filter across all columns...",
            key="grid_global_search",
        )

    filter_col = "(All)"
    selected_values: list[str] = []
    text_filter = ""
    sort_col = "(Original Order)"
    sort_asc = True

    with st.expander("Filter & Sort Options", expanded=False):
        fc1, fc2, fc3 = st.columns([1.1, 1.4, 1.2], gap="medium")
        all_cols = [str(c) for c in df.columns]
        with fc1:
            filter_col = st.selectbox("Filter Column", options=["(All)"] + all_cols, key="grid_filter_col")
        with fc2:
            if filter_col != "(All)" and filter_col in [str(c) for c in df.columns]:
                col_series = df[filter_col]
                unique_vals = sorted({str(v) for v in col_series.dropna().unique()})
                if 0 < len(unique_vals) <= 50:
                    selected_values = st.multiselect(
                        f"Values in '{filter_col}'",
                        options=unique_vals,
                        key="grid_filter_values",
                    )
                else:
                    text_filter = st.text_input(
                        f"Contains in '{filter_col}'",
                        key="grid_filter_text",
                    )
            else:
                st.caption("Select a column on the left to filter specific values.")
        with fc3:
            sort_col = st.selectbox("Sort By", options=["(Original Order)"] + all_cols, key="grid_sort_col")
            if sort_col != "(Original Order)":
                sort_asc = st.checkbox("Ascending", value=True, key="grid_sort_asc")

    out = df.copy()
    if search_query and search_query.strip():
        needle = search_query.strip()
        mask = pd.Series(False, index=out.index)
        for col in out.columns:
            mask = mask | out[col].astype(str).str.contains(needle, case=False, na=False, regex=False)
        out = out.loc[mask]

    if filter_col != "(All)":
        target_col = next((c for c in out.columns if str(c) == filter_col), None)
        if target_col is not None:
            if selected_values:
                out = out.loc[out[target_col].astype(str).isin(selected_values)]
            elif text_filter and text_filter.strip():
                out = out.loc[
                    out[target_col].astype(str).str.contains(text_filter.strip(), case=False, na=False, regex=False)
                ]

    if sort_col != "(Original Order)":
        target_sort = next((c for c in out.columns if str(c) == sort_col), None)
        if target_sort is not None:
            try:
                out = out.sort_values(by=target_sort, ascending=sort_asc, na_position="last", kind="mergesort")
            except TypeError:
                # Fallback when a column mixes incompatible types (e.g., floats + strings)
                out = out.assign(_sort_key=out[target_sort].astype(str)).sort_values(
                    by="_sort_key", ascending=sort_asc, na_position="last", kind="mergesort"
                ).drop(columns=["_sort_key"])

    out = out.reset_index(drop=True)
    sig_raw = f"{sel_mode_label}|{search_query}|{filter_col}|{selected_values}|{text_filter}|{sort_col}|{sort_asc}|{len(out)}|{list(out.columns)}"
    sig_hash = hashlib.md5(sig_raw.encode("utf-8", errors="ignore")).hexdigest()[:10]
    return out, f"{sel_mode_label}::{sig_hash}"


def main() -> None:
    sample_datasets = _get_sample_datasets()

    with st.sidebar:
        st.header("Data & Display Settings")
        uploaded_file = st.file_uploader(
            "Upload Excel or CSV",
            type=["xlsx", "xls", "csv"],
            help="Upload an .xlsx, .xls, or .csv file, or explore one of the built-in sample datasets.",
        )

        dataset_label = ""
        sheet_name: Optional[str] = None
        if uploaded_file is not None:
            file_bytes = uploaded_file.getvalue()
            filename = uploaded_file.name
            if filename.lower().endswith((".xlsx", ".xls")):
                try:
                    sheets = load_excel_sheets(file_bytes, filename)
                    if len(sheets) > 1:
                        sheet_name = st.selectbox("Excel Sheet", options=sheets, key="excel_sheet_select")
                    elif sheets:
                        sheet_name = sheets[0]
                except Exception as exc:
                    st.error(f"Could not inspect Excel workbook: {exc}")
                    return
            try:
                raw_df = load_dataframe(file_bytes, filename, sheet_name=sheet_name)
                dataset_label = f"file:{filename}:{sheet_name or ''}:{len(file_bytes)}"
            except Exception as exc:
                st.error(f"Failed to load file: {exc}")
                return
        else:
            sample_choice = st.selectbox(
                "Sample Dataset (Fallback)",
                options=list(sample_datasets.keys()),
                key="sample_dataset_choice",
            )
            raw_df = sample_datasets[sample_choice].copy()
            dataset_label = f"sample:{sample_choice}"

        st.divider()
        default_rtl = not uploaded_file and "RTL" in dataset_label
        direction_choice = st.radio(
            "Layout Direction",
            options=["LTR (Standard)", "RTL (العربية)"],
            index=1 if default_rtl else 0,
            key="layout_direction_choice",
        )
        is_rtl = direction_choice.startswith("RTL")

        with st.expander("Engine Note: st.dataframe vs AG Grid", expanded=False):
            st.caption(
                "Uses Streamlit's native `st.dataframe` (`multi-cell`, `multi-row`, `multi-column`) "
                "for true rectangular drag cell-range selection with zero extra dependencies. "
                "In `streamlit-aggrid`, rectangular drag range selection requires an AG Grid Enterprise license."
            )

    _inject_styles(is_rtl)

    st.title("Excel-Like Interactive Dataframe & Status Bar")
    st.caption(
        "Drag across cells for rectangular ranges, click row checkboxes for full rows, "
        "or click column headers (`Ctrl`/`Cmd` for multi-column) to compute live Count, Numeric Count, Sum, and Average."
    )

    if raw_df is None or raw_df.empty:
        st.warning("The loaded dataset has no rows to display.")
        _render_status_bar(SelectionStats(), is_rtl=is_rtl, total_rows=0, total_cols=0)
        return

    display_df, filter_sig = _apply_filters_and_sort(raw_df)
    sel_mode_label, filter_hash = filter_sig.split("::", 1)
    active_modes = (
        ["multi-row", "multi-column", "multi-cell"]
        if sel_mode_label == "Cells, Rows & Columns"
        else ["multi-row", "multi-cell"]
    )
    dataset_hash = hashlib.md5(dataset_label.encode("utf-8", errors="ignore")).hexdigest()[:8]
    grid_key = f"excel_grid_{dataset_hash}_{filter_hash}"

    if display_df.empty:
        st.info("No rows match your current search or column filters.")
        _render_status_bar(SelectionStats(), is_rtl=is_rtl, total_rows=0, total_cols=len(display_df.columns))
        return

    event = st.dataframe(
        display_df,
        key=grid_key,
        on_select="rerun",
        selection_mode=active_modes,
        width="stretch",
        height=480,
        hide_index=False,
    )

    stats = compute_selection_stats(display_df, event.selection)

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        total_delta = f"{stats.total_cells:,} selected cells" if stats.has_selection else None
        st.metric(
            label="Count (Non-Empty)",
            value=f"{stats.count:,}" if stats.has_selection else "0",
            delta=total_delta,
            delta_color="off",
            help="Number of non-empty cells in the current selection (like Excel COUNTA).",
        )
    with m2:
        st.metric(
            label="Numeric Count",
            value=f"{stats.numeric_count:,}" if stats.has_selection else "0",
            help="Number of numeric, currency, or percentage values parsed from the selection.",
        )
    with m3:
        st.metric(
            label="Sum",
            value=format_metric_number(stats.total_sum) if stats.numeric_count > 0 else "—",
            help="Sum of all numeric values in the selected cells, rows, or columns.",
        )
    with m4:
        st.metric(
            label="Average",
            value=format_metric_number(stats.average, always_decimals=True),
            help="Arithmetic mean of selected numeric values.",
        )

    with st.sidebar:
        st.divider()
        st.subheader("Export Current View")
        st.download_button(
            label="Download CSV (UTF-8)",
            data=_to_csv_bytes(display_df),
            file_name="filtered_data.csv",
            mime="text/csv",
            use_container_width=True,
        )
        st.download_button(
            label="Download Excel (.xlsx)",
            data=_to_excel_bytes(display_df),
            file_name="filtered_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    _render_status_bar(
        stats,
        is_rtl=is_rtl,
        total_rows=len(display_df),
        total_cols=len(display_df.columns),
    )


if __name__ == "__main__":
    main()
