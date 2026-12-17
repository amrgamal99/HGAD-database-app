import inspect
import json
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
from typing import Callable, Optional, Sequence, Tuple
from db.connection import fetch_companies, fetch_projects_by_company, fetch_data


def _normalize_last_edit(value):
    if value is None:
        return None
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none", "nat"}:
        return None
    try:
        parsed = pd.to_datetime(text, errors="coerce")
        if pd.isna(parsed):
            return text
        return parsed.strftime("%d-%m")
    except Exception:
        return text


def _normalize_last_edit_full(value):
    """Same as _normalize_last_edit but keeps the full year (DD-MM-YYYY),
    used for the 'اخر تعديل' caption shown under a dropdown after a
    selection is made."""
    if value is None:
        return None
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none", "nat"}:
        return None
    try:
        parsed = pd.to_datetime(text, errors="coerce")
        if pd.isna(parsed):
            return text
        return parsed.strftime("%d-%m-%Y")
    except Exception:
        return text


def _segmented_single(
    label: str,
    options: Sequence[str],
    *,
    key: str,
    default: Optional[str] = None,
    format_func: Optional[Callable[[str], str]] = None,
    help: Optional[str] = None,
):
    """Render a 1-click horizontal segmented control with safe fallback and non-empty guard."""
    opts = list(options)
    if not opts:
        return None

    last_key = f"{key}__last"
    fallback_default = default if default in opts else opts[0]
    last_val = st.session_state.get(last_key)
    if last_val not in opts:
        last_val = fallback_default

    if hasattr(st, "segmented_control"):
        kwargs = {
            "options": opts,
            "selection_mode": "single",
            "default": last_val,
            "key": key,
            "help": help,
        }
        if "width" in inspect.signature(st.segmented_control).parameters:
            kwargs["width"] = "stretch"
        if format_func is not None:
            kwargs["format_func"] = format_func
        selected = st.segmented_control(label, **kwargs)
    else:
        idx = opts.index(last_val) if last_val in opts else 0
        kwargs = {
            "options": opts,
            "index": idx,
            "horizontal": True,
            "key": key,
            "help": help,
        }
        if format_func is not None:
            kwargs["format_func"] = format_func
        selected = st.radio(label, **kwargs)

    # Guard against clicking an already-active pill in segmented_control (which returns None)
    resolved = selected if selected in opts else last_val
    st.session_state[last_key] = resolved
    return resolved


def _inject_dropdown_styles(data_map: dict):
    """
    data_map: {option_name: 'DD-MM' or None}

    Instead of encoding the date into the option label ("name\\ndate")
    and trying to re-split that text in JS, we keep labels clean
    (just the name) and pass a name -> date lookup map to the browser.
    The JS then APPENDS a small badge next to each row/closed-input,
    rather than parsing/rewriting the row's own text.
    """
    clean_map = {k: v for k, v in data_map.items() if v}

    components.html(
        f"""
        <script>
        (function() {{
            const doc = window.parent.document;
            window.__ddMap = Object.assign(window.__ddMap || {{}}, {json.dumps(clean_map)});

            function ensureStyle() {{
                if (doc.getElementById('dd-style')) return;
                const style = doc.createElement('style');
                style.id = 'dd-style';
                style.textContent = `
                    ul[role="listbox"], div[data-baseweb="popover"] ul {{
                        padding: 6px !important;
                    }}
                    li[role="option"], div[role="option"] {{
                        position: relative !important;
                        overflow: visible !important;
                        text-overflow: clip !important;
                        white-space: normal !important;
                        text-align: right !important;
                        direction: rtl !important;
                        font-weight: 600 !important;
                        font-size: 0.96rem !important;
                        letter-spacing: 0.1px !important;
                        color: #eef0f4 !important;
                        min-height: 44px !important;
                        height: auto !important;
                        padding: 10px 14px 14px 14px !important;
                        margin: 2px 0 !important;
                        border-radius: 10px !important;
                        border: 1px solid transparent !important;
                        transition: background-color 160ms ease, border-color 160ms ease, transform 120ms ease !important;
                    }}
                    li[role="option"]:not(:last-child), div[role="option"]:not(:last-child) {{
                        border-bottom: 1px solid rgba(255,255,255,0.05) !important;
                    }}
                    li[role="option"]:hover, div[role="option"]:hover {{
                        background-color: rgba(37,99,235,0.16) !important;
                        border-color: rgba(96,165,250,0.28) !important;
                        transform: translateX(-1px) !important;
                    }}
                    li[role="option"][aria-selected="true"], div[role="option"][aria-selected="true"] {{
                        background-color: rgba(37, 99, 235, 0.22) !important;
                        border-color: rgba(96, 165, 250, 0.45) !important;
                    }}
                    [data-baseweb="select"] {{
                        position: relative !important;
                    }}
                    [data-baseweb="select"] > div {{
                        transition: box-shadow 160ms ease, border-color 160ms ease !important;
                    }}
                    .dd-opt-date {{
                        position: absolute;
                        left: 8px;
                        bottom: 6px;
                        display: inline-flex;
                        align-items: center;
                        gap: 3px;
                        font-weight: 800;
                        font-size: 9px;
                        letter-spacing: 0.2px;
                        color: #dbeafe;
                        background: linear-gradient(135deg, rgba(37,99,235,0.34), rgba(30,58,138,0.24));
                        border: 1px solid rgba(96, 165, 250, 0.40);
                        padding: 1.5px 6px;
                        border-radius: 999px;
                        box-shadow: 0 1px 2px rgba(0,0,0,0.22), inset 0 1px 0 rgba(255,255,255,0.05);
                        direction: ltr;
                        unicode-bidi: isolate;
                        z-index: 5;
                        pointer-events: none;
                        transition: transform 160ms ease, box-shadow 160ms ease;
                    }}
                    .dd-opt-date::before {{
                        content: '';
                        width: 4px;
                        height: 4px;
                        border-radius: 50%;
                        background: #60a5fa;
                        box-shadow: 0 0 4px rgba(96,165,250,0.9);
                        flex-shrink: 0;
                    }}
                    li[role="option"]:hover .dd-opt-date, div[role="option"]:hover .dd-opt-date {{
                        transform: scale(1.04);
                    }}
                    [data-baseweb="select"] > div > .dd-opt-date {{
                        bottom: 6px;
                        left: 8px;
                    }}
                `;
                doc.head.appendChild(style);
            }}

            function norm(t) {{ return (t || '').trim(); }}

            function addBadge(container, date) {{
                if (!container || container.querySelector(':scope > .dd-opt-date')) return;
                const badge = doc.createElement('span');
                badge.className = 'dd-opt-date';
                badge.setAttribute('dir', 'ltr');
                badge.textContent = date;
                container.appendChild(badge);
            }}

            function styleOptionRow(el) {{
                const date = window.__ddMap[norm(el.textContent)];
                if (date) addBadge(el, date);
            }}

            function styleClosedInput(inputEl) {{
                const date = window.__ddMap[norm(inputEl.value)];
                const wrapper = inputEl.closest('[data-baseweb="select"]');
                if (date && wrapper) addBadge(wrapper, date);
            }}

            function scan() {{
                ensureStyle();
                doc.querySelectorAll('li[role="option"], div[role="option"]').forEach(styleOptionRow);
                doc.querySelectorAll('[data-baseweb="select"] input').forEach(styleClosedInput);
            }}

            if (!window.__ddObserverInit) {{
                window.__ddObserverInit = true;
                const observer = new MutationObserver(scan);
                observer.observe(doc.body, {{ childList: true, subtree: true, characterData: true }});
            }}
            scan();
        }})();
        </script>
        """,
        height=0,
    )


def _inject_global_dropdown_polish():
    """Emit page-level CSS for clean readable dropdowns, aligned inputs, and last-edit badges."""
    st.markdown(
        """
        <style>
        div[data-testid="stWidgetLabel"] p {
            font-size: 13px !important;
            font-weight: 700 !important;
            color: #cbd5e1 !important;
            letter-spacing: 0.1px !important;
            margin-bottom: 4px !important;
        }
        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] > div {
            min-height: 42px !important;
            border-radius: 10px !important;
            background-color: #0f1a2e !important;
            border: 1px solid #243656 !important;
            transition: box-shadow 160ms ease, border-color 160ms ease !important;
        }
        div[data-baseweb="select"]:focus-within > div,
        div[data-baseweb="input"]:focus-within > div {
            box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.25) !important;
            border-color: #3b82f6 !important;
        }
        ul[role="listbox"],
        div[role="listbox"],
        div[data-baseweb="popover"] ul,
        div[data-baseweb="popover"] div[role="listbox"],
        div[data-baseweb="popover"] {
            max-height: 300px !important;
            min-height: 0 !important;
            overflow-y: auto !important;
            overflow-x: hidden !important;
            scrollbar-width: thin !important;
            scrollbar-color: rgba(96, 165, 250, 0.45) transparent !important;
        }
        ul[role="listbox"]::-webkit-scrollbar,
        div[role="listbox"]::-webkit-scrollbar,
        div[data-baseweb="popover"] ul::-webkit-scrollbar,
        div[data-baseweb="popover"] div[role="listbox"]::-webkit-scrollbar {
            width: 7px !important;
        }
        ul[role="listbox"]::-webkit-scrollbar-thumb,
        div[role="listbox"]::-webkit-scrollbar-thumb,
        div[data-baseweb="popover"] ul::-webkit-scrollbar-thumb,
        div[data-baseweb="popover"] div[role="listbox"]::-webkit-scrollbar-thumb {
            background: rgba(96, 165, 250, 0.45) !important;
            border-radius: 999px !important;
        }
        .dd-lastedit-wrap {
            display: flex;
            justify-content: flex-start;
            align-items: center;
            gap: 6px;
            margin-top: -4px;
            margin-bottom: 0;
            direction: rtl;
            animation: dd-fade-in 180ms ease;
        }
        .dd-lastedit-label {
            font-size: 11px;
            font-weight: 700;
            color: #9fb2d9;
        }
        .dd-lastedit-date {
            font-size: 11px;
            font-weight: 800;
            color: #dbeafe;
            background: linear-gradient(135deg, rgba(37,99,235,0.28), rgba(30,58,138,0.18));
            border: 1px solid rgba(96, 165, 250, 0.40);
            padding: 1px 8px;
            border-radius: 999px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.20);
            direction: ltr;
            unicode-bidi: isolate;
        }
        @keyframes dd-fade-in {
            from { opacity: 0; transform: translateY(-2px); }
            to { opacity: 1; transform: translateY(0); }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_last_edit_caption(date_full: Optional[str]):
    """Small bold 'اخر تعديل: DD-MM-YYYY' line placed right under a dropdown."""
    if not date_full:
        return
    st.markdown(
        f"""
        <div class="dd-lastedit-wrap">
            <span class="dd-lastedit-label">اخر تعديل:</span>
            <span class="dd-lastedit-date">{date_full}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def create_primary_category_selector() -> str:
    """Global mode selector rendered as 1-click horizontal pills at the top of the app."""
    mode = st.session_state.get("app_mode", "قاعدة البيانات")
    normalized_mode = " ".join(str(mode).split())
    options = ["قاعدة البيانات", "تقارير مالية"]
    selected = _segmented_single(
        "القسم الرئيسي",
        options,
        key="app_mode",
        default=normalized_mode if normalized_mode in options else "قاعدة البيانات",
        format_func=lambda m: "🗄️ قاعدة البيانات" if m == "قاعدة البيانات" else "📊 تقارير مالية",
    )
    return " ".join(str(selected or "قاعدة البيانات").split())


FINANCIAL_REPORT_KEYS = (
    "contract_values",
    "invoices",
    "checks",
    "guarantee_letters",
    "guarantee_checks",
    "social_insurance",
    "executive_summary",
)


def create_financial_report_selector() -> Tuple[str, str]:
    """Choose the financial report and, where applicable, its view using 1-click pills."""
    report_labels = {
        "contract_values": "📑 حصر قيمة العقود",
        "invoices": "🧾 المستخلصات",
        "checks": "💳 التحويلات والشيكات",
        "guarantee_letters": "🛡️ خطابات الضمان",
        "guarantee_checks": "🏦 شيكات الضمان",
        "social_insurance": "🏥 شهادة تامينات",
        "executive_summary": "📈 الملخص التنفيذي",
    }
    report_key = _segmented_single(
        "نوع التقرير المالي",
        list(report_labels.keys()),
        key="financial_report_type",
        default="contract_values",
        format_func=lambda k: report_labels[k],
    ) or "contract_values"

    view_key = "period"
    if report_key == "invoices":
        view_labels = {
            "period": "مستخلصات خلال فترة زمنية",
            "latest": "آخر مستخلص",
        }
        view_key = _segmented_single(
            "طريقة العرض",
            list(view_labels.keys()),
            key="invoice_report_view",
            default="period",
            format_func=lambda k: view_labels[k],
        ) or "period"
    elif report_key == "checks":
        view_labels = {
            "period": "الشيكات خلال فتره زمنيه",
            "search": "بحث عن شيك",
        }
        view_key = _segmented_single(
            "طريقة العرض",
            list(view_labels.keys()),
            key="checks_report_view",
            default="period",
            format_func=lambda k: view_labels[k],
        ) or "period"
    return report_key, view_key


def create_factory_dropdown() -> Optional[str]:
    display_to_factory = {
        "الكل": None,
        "التجمع": "التجمع",
        "بدر": "بدر",
    }
    display_choice = st.selectbox(
        "المصنع",
        options=list(display_to_factory.keys()),
        index=0,
        key="factory_select",
    )
    return display_to_factory.get(display_choice)


def create_company_dropdown(
    conn,
    factory_name: Optional[str] = None,
    search_query: Optional[str] = None,
):
    _inject_global_dropdown_polish()

    companies_df = fetch_companies(conn, factory_name=factory_name)
    if companies_df.empty or "اسم الشركة" not in companies_df.columns:
        return None

    companies_df = companies_df.copy()
    companies_df["آخر تعديل"] = companies_df.get("آخر تعديل", None)
    companies_df["آخر تعديل"] = companies_df["آخر تعديل"].replace({pd.NaT: None}).astype(object)

    rows = companies_df.loc[companies_df["اسم الشركة"].notna(), ["اسم الشركة", "آخر تعديل"]]
    rows = rows.drop_duplicates(subset=["اسم الشركة"], keep="last")
    rows = rows.sort_values("اسم الشركة", key=lambda s: s.str.lower())
    options = [(row["اسم الشركة"], row["آخر تعديل"]) for _, row in rows.iterrows()]

    if not options:
        return None

    if search_query is None:
        query = st.text_input(
            "🔍 بحث عن الشركة",
            value="",
            placeholder="اكتب جزءًا من اسم الشركة...",
            key="company_search",
        )
    else:
        query = search_query

    if query and str(query).strip():
        q = str(query).strip().lower()
        matches = [opt for opt in options if q in opt[0].lower()]
        filtered = sorted(
            matches,
            key=lambda opt: (0 if opt[0].lower().startswith(q) else 1, opt[0].lower()),
        )
    else:
        filtered = options

    if not filtered:
        st.caption("لا توجد شركة مطابقة للبحث")
        return None

    data_map = {name: _normalize_last_edit(date) for name, date in filtered}
    full_date_map = {name: _normalize_last_edit_full(date) for name, date in filtered}
    _inject_dropdown_styles(data_map)

    selected = st.selectbox(
        "الشركة",
        options=filtered,
        index=0 if filtered else None,
        format_func=lambda x: x[0],
        key="company_select",
    )
    _render_last_edit_caption(full_date_map.get(selected[0]))
    return selected[0]


def create_project_dropdown(conn, company_name: str):
    _inject_global_dropdown_polish()

    if not company_name:
        return None
    projects_df = fetch_projects_by_company(conn, company_name)
    projects_df = projects_df.copy()
    projects_df["آخر تعديل"] = projects_df.get("آخر تعديل", None)
    projects_df["آخر تعديل"] = projects_df["آخر تعديل"].replace({pd.NaT: None}).astype(object)

    rows = projects_df.loc[projects_df["اسم المشروع"].notna(), ["اسم المشروع", "آخر تعديل"]]
    rows = rows.drop_duplicates(subset=["اسم المشروع"], keep="first")
    rows = rows.sort_values("اسم المشروع", key=lambda s: s.str.lower())
    options = [(row["اسم المشروع"], row["آخر تعديل"]) for _, row in rows.iterrows()]

    if not options:
        return None

    data_map = {name: _normalize_last_edit(date) for name, date in options}
    full_date_map = {name: _normalize_last_edit_full(date) for name, date in options}
    _inject_dropdown_styles(data_map)

    selected = st.selectbox(
        "المشروع",
        options=options,
        index=0,
        format_func=lambda x: x[0],
        placeholder="— اختر —",
        key="project_select",
    )
    _render_last_edit_caption(full_date_map.get(selected[0]))
    return selected[0]


def create_type_dropdown(
    conn,
    company_name: Optional[str] = None,
    project_name: Optional[str] = None,
) -> Tuple[Optional[str], Optional[str]]:
    _inject_global_dropdown_polish()

    display_to_key = {
        "تقرير مالي": "financial_report",
        "العقد": "contract",
        "خطابات و شيكات ضمان": "guarantee",
        "المستخلصات": "invoice",
        "الشيكات و التحويلات": "checks",
        "مواد اوليه و مقاولين باطن": "supplier_costs",
        "شهادات تامينات": "social_insurance_certificate",
    }

    if company_name and project_name:
        options = [("تقرير مالي", "financial_report")]
        for display_name, key in display_to_key.items():
            if key == "financial_report":
                continue
            df = fetch_data(conn, company_name, project_name, key)
            if not df.empty:
                options.append((display_name, key))
    else:
        options = []

    if not options:
        return None, None

    key_to_label = {k: label for label, k in options}
    keys = [k for _, k in options]
    selected_key = _segmented_single(
        "نوع البيانات",
        keys,
        key="type_select",
        default=keys[0],
        format_func=lambda k: key_to_label.get(k, k),
    )
    resolved_key = selected_key if selected_key in key_to_label else keys[0]
    return key_to_label[resolved_key], resolved_key


def create_column_search(df: pd.DataFrame):
    if df.empty:
        return None, None
    c1, c2 = st.columns([1, 2], gap="small")
    with c1:
        col = st.selectbox("اختَر عمودًا للبحث", options=df.columns.tolist(), index=0)
    with c2:
        term = st.text_input("كلمة/عبارة للبحث", placeholder="اكتب كلمة للبحث داخل العمود...")
    return col, term


def create_date_range():
    c1, c2 = st.columns(2)
    with c1:
        d_from = st.date_input("من تاريخ", value=None, format="YYYY-MM-DD")
    with c2:
        d_to = st.date_input("إلى تاريخ", value=None, format="YYYY-MM-DD")
    d_from = pd.to_datetime(d_from).date() if d_from else None
    d_to = pd.to_datetime(d_to).date() if d_to else None
    return d_from, d_to
