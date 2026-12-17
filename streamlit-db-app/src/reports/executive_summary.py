"""Multi-level Executive Summary Report (الملخص التنفيذي: المشاريع، الشركات، المصانع)."""

from __future__ import annotations

import html
import inspect
from io import BytesIO
from typing import Any, Optional

import numpy as np
import pandas as pd
import streamlit as st
from supabase import Client

from components.selectable_dataframe import render_selectable_dataframe
from db.connection import fetch_executive_summary_data
from utils.money_format import (
    EXCEL_MONEY_FORMAT,
    is_money_column,
    is_percentage_column,
    parse_numeric_scalar,
)

EXECUTIVE_EXCEL_FILE_NAME = "الملخص_التنفيذي_المشاريع_الشركات_المصانع.xlsx"
UNASSIGNED_FACTORY_LABEL = "غير محدد / بدون مصنع"

SUMMARY_MONEY_COLUMNS: tuple[str, ...] = (
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "التحصيلات",
    "فجوة التحصيل عن الأعمال",
    "المستحق صرفه",
    "الدفعه المقدمه",
    "المتبقي من دفعات المقدمه",
    "حجم الاعمال المنفذة 2026",
    "حجم الاعمال المنفذة الفعليه 2026",
    "فارق الأعمال 2026 (فعلي - محاسبي)",
    "التحصيلات 2026",
    "التحصيلات الفعليه 2026",
    "فارق التحصيلات 2026 (فعلي - محاسبي)",
    "مواد اوليه",
    "مواد اوليه 2026",
    "مقاولين باطن",
    "مقاولين باطن 2026",
    "إجمالي التكاليف المباشرة",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "المستحق صرفه من تامينات اجتماعيه",
)

SUMMARY_PCT_COLUMNS: tuple[str, ...] = (
    "نسبة الاعمال المنفذة",
    "نسبة التنفيذ المرجحة %",
    "نسبة التحصيل %",
    "نسبة الاعمال المنفذة 2026",
    "نسبة الاعمال المنفذة الفعليه 2026",
    "نسبة التكاليف المباشرة %",
)

LINK_COLUMNS: tuple[str, ...] = (
    "رابط نسخة العقد",
    "رابط نسخة المستخلص",
    "رابط نسخة الشيك",
    "رابط نسخة الضمان",
    "رابط شهادة تامينات",
)

LINK_LABELS: dict[str, str] = {
    "رابط نسخة العقد": "فتح العقد",
    "رابط نسخة المستخلص": "فتح المستخلص",
    "رابط نسخة الشيك": "فتح الشيك",
    "رابط نسخة الضمان": "فتح الضمان",
    "رابط شهادة تامينات": "فتح الشهادة",
}

PROJECT_DETAIL_COLUMNS: list[str] = [
    "اسم المصنع",
    "اسم الشركة",
    "اسم المشروع",
    "تاريخ التعاقد",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "نسبة الاعمال المنفذة",
    "التحصيلات",
    "نسبة التحصيل %",
    "فجوة التحصيل عن الأعمال",
    "المستحق صرفه",
    "الدفعه المقدمه",
    "المتبقي من دفعات المقدمه",
    "حجم الاعمال المنفذة 2026",
    "نسبة الاعمال المنفذة 2026",
    "حجم الاعمال المنفذة الفعليه 2026",
    "نسبة الاعمال المنفذة الفعليه 2026",
    "فارق الأعمال 2026 (فعلي - محاسبي)",
    "التحصيلات 2026",
    "التحصيلات الفعليه 2026",
    "فارق التحصيلات 2026 (فعلي - محاسبي)",
    "مواد اوليه",
    "مواد اوليه 2026",
    "مقاولين باطن",
    "مقاولين باطن 2026",
    "إجمالي التكاليف المباشرة",
    "نسبة التكاليف المباشرة %",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "المستحق صرفه من تامينات اجتماعيه",
    *LINK_COLUMNS,
]

COMPANY_SUMMARY_COLUMNS: list[str] = [
    "اسم المصنع",
    "اسم الشركة",
    "عدد المشاريع",
    "أكبر مشروع",
    "آخر تعديل",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "نسبة التنفيذ المرجحة %",
    "التحصيلات",
    "نسبة التحصيل %",
    "فجوة التحصيل عن الأعمال",
    "المستحق صرفه",
    "الدفعه المقدمه",
    "المتبقي من دفعات المقدمه",
    "حجم الاعمال المنفذة 2026",
    "نسبة الاعمال المنفذة 2026",
    "حجم الاعمال المنفذة الفعليه 2026",
    "نسبة الاعمال المنفذة الفعليه 2026",
    "التحصيلات 2026",
    "التحصيلات الفعليه 2026",
    "مواد اوليه",
    "مواد اوليه 2026",
    "مقاولين باطن",
    "مقاولين باطن 2026",
    "إجمالي التكاليف المباشرة",
    "نسبة التكاليف المباشرة %",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "المستحق صرفه من تامينات اجتماعيه",
]

FACTORY_SUMMARY_COLUMNS: list[str] = [
    "اسم المصنع",
    "عدد الشركات",
    "عدد المشاريع",
    "أكبر بند موردين",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "نسبة التنفيذ المرجحة %",
    "التحصيلات",
    "نسبة التحصيل %",
    "فجوة التحصيل عن الأعمال",
    "المستحق صرفه",
    "الدفعه المقدمه",
    "المتبقي من دفعات المقدمه",
    "حجم الاعمال المنفذة 2026",
    "نسبة الاعمال المنفذة 2026",
    "حجم الاعمال المنفذة الفعليه 2026",
    "نسبة الاعمال المنفذة الفعليه 2026",
    "التحصيلات 2026",
    "التحصيلات الفعليه 2026",
    "مواد اوليه",
    "مواد اوليه 2026",
    "مقاولين باطن",
    "مقاولين باطن 2026",
    "إجمالي التكاليف المباشرة",
    "نسبة التكاليف المباشرة %",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "المستحق صرفه من تامينات اجتماعيه",
]

SUPPLIER_BREAKDOWN_COLUMNS: list[str] = [
    "اسم المصنع",
    "المواد الخام",
    "اسم المورد",
    "القيمة خلال الفترة",
    "قيمة 2026",
]


def _flatten_html(raw_html: str) -> str:
    return "".join(line.strip() for line in raw_html.strip().splitlines())


def _clean_text(val: Any, fallback: str = "") -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return fallback
    text = str(val).replace("\u200f", "").replace("\u200e", "").strip()
    if not text or text.lower() in ("nan", "none", "null"):
        return fallback
    return text


def _clean_factory(val: Any) -> str:
    return _clean_text(val, UNASSIGNED_FACTORY_LABEL)


def _clean_url(val: Any) -> Optional[str]:
    text = _clean_text(val, "")
    return text if text.lower().startswith(("http://", "https://")) else None


def _format_iso_date(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    parsed = pd.to_datetime(val, errors="coerce")
    return "" if pd.isna(parsed) else parsed.date().isoformat()


def _safe_float(val: Any) -> Optional[float]:
    return parse_numeric_scalar(val)


def _safe_sum(series: Optional[pd.Series]) -> Optional[float]:
    """Sum non-null numeric items; return None if the entire series is NULL/empty."""
    if series is None or series.empty:
        return None
    nums = pd.to_numeric(series.map(parse_numeric_scalar), errors="coerce")
    if not nums.notna().any():
        return None
    return float(nums.sum(min_count=1))


def _safe_diff(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None:
        return None
    return float(a - b)


def _safe_direct_cost(mat_val: Optional[float], sub_val: Optional[float]) -> Optional[float]:
    if mat_val is None and sub_val is None:
        return None
    return float((mat_val or 0.0) + (sub_val or 0.0))


def _safe_ratio_pct(numerator: Optional[float], denominator: Optional[float]) -> Optional[float]:
    if numerator is None or denominator is None or denominator <= 0:
        return None
    return float((numerator / denominator) * 100.0)


def _latest_link_map(
    df: Optional[pd.DataFrame],
    link_candidates: tuple[str, ...],
    date_col: Optional[str] = None,
) -> dict[Any, str]:
    """Return latest valid http/https link per contractid."""
    if df is None or df.empty or "contractid" not in df.columns:
        return {}

    link_col = next((c for c in link_candidates if c in df.columns), None)
    if not link_col:
        return {}

    work = df.copy()
    work["_clean_url"] = work[link_col].map(_clean_url)
    work = work[work["contractid"].notna() & work["_clean_url"].notna()].copy()
    if work.empty:
        return {}

    if date_col and date_col in work.columns:
        work["_dt"] = pd.to_datetime(work[date_col], errors="coerce")
        work = work.sort_values("_dt", ascending=True, na_position="first")

    out: dict[Any, str] = {}
    for _, row in work.iterrows():
        out[row["contractid"]] = str(row["_clean_url"])
    return out


def _build_context_lookups(
    companies_df: pd.DataFrame,
    contracts_df: pd.DataFrame,
) -> tuple[dict[Any, dict[str, Any]], dict[Any, dict[str, Any]], dict[str, dict[str, Any]]]:
    company_map: dict[Any, dict[str, Any]] = {}
    if companies_df is not None and not companies_df.empty and "companyid" in companies_df.columns:
        for _, row in companies_df.iterrows():
            cid = row.get("companyid")
            if pd.isna(cid):
                continue
            company_map[cid] = {
                "companyid": cid,
                "اسم الشركة": _clean_text(row.get("companyname"), "غير محدد"),
                "اسم المصنع": _clean_factory(row.get("factoryname")),
                "آخر تعديل": _format_iso_date(row.get("اخر تعديل") or row.get("آخر تعديل")),
            }

    contract_id_map: dict[Any, dict[str, Any]] = {}
    project_name_map: dict[str, dict[str, Any]] = {}
    if contracts_df is not None and not contracts_df.empty:
        for _, row in contracts_df.iterrows():
            ctid = row.get("contractid")
            cid = row.get("companyid")
            comp_info = company_map.get(cid, {})
            proj_name = _clean_text(row.get("اسم المشروع"), "")
            comp_name = _clean_text(row.get("companyname"), comp_info.get("اسم الشركة", "غير محدد"))
            fac_name = _clean_factory(row.get("factoryname") or comp_info.get("اسم المصنع"))
            entry = {
                "contractid": ctid,
                "companyid": cid,
                "اسم المصنع": fac_name,
                "اسم الشركة": comp_name,
                "اسم المشروع": proj_name or "غير محدد",
                "تاريخ التعاقد": _format_iso_date(row.get("تاريخ التعاقد")),
                "قيمة التعاقد": _safe_float(row.get("قيمة التعاقد")),
                "رابط نسخة العقد": _clean_url(row.get("رابط نسخة العقد")),
                "آخر تعديل": comp_info.get("آخر تعديل", ""),
            }
            if pd.notna(ctid):
                contract_id_map[ctid] = entry
            if proj_name and proj_name not in project_name_map:
                project_name_map[proj_name] = entry

    return company_map, contract_id_map, project_name_map


def _has_2026_activity(row: pd.Series) -> bool:
    cols_2026 = (
        "حجم الاعمال المنفذة 2026",
        "حجم الاعمال المنفذة الفعليه 2026",
        "التحصيلات 2026",
        "التحصيلات الفعليه 2026",
        "مواد اوليه 2026",
        "مقاولين باطن 2026",
        "مصروفات تامينات اجتماعية 2026",
    )
    for col in cols_2026:
        val = _safe_float(row.get(col))
        if val is not None and abs(val) > 0:
            return True
    return False


def build_projects_summary_df(
    raw_data: dict[str, pd.DataFrame],
    *,
    factory_name: Optional[str] = None,
    company_name: Optional[str] = None,
    project_name: Optional[str] = None,
    only_2026_active: bool = False,
) -> pd.DataFrame:
    """Build project-level executive summary from v_contract_summary + contract/company context & links."""
    summary_raw = raw_data.get("contract_summary", pd.DataFrame())
    if summary_raw is None or summary_raw.empty:
        return pd.DataFrame(columns=PROJECT_DETAIL_COLUMNS)

    companies_df = raw_data.get("companies", pd.DataFrame())
    contracts_df = raw_data.get("contracts", pd.DataFrame())
    company_map, contract_id_map, project_name_map = _build_context_lookups(companies_df, contracts_df)

    inv_links = _latest_link_map(
        raw_data.get("invoices"),
        ("رابط نسخة المستخلص", "رابط نسخة مستخلص", "رابط المستخلص", "رابط invoice"),
        date_col="تاريخ إصدار المستخلص",
    )
    chk_links = _latest_link_map(
        raw_data.get("checks"),
        ("رابط نسخة الشيك", "رابط الشيك"),
        date_col="تاريخ الشيك",
    )
    gr_links = _latest_link_map(
        raw_data.get("guarantees"),
        ("رابط نسخة الضمان",),
        date_col="تاريخ إصدار الضمان",
    )
    si_links = _latest_link_map(
        raw_data.get("certificates"),
        ("رابط شهادة تامينات",),
        date_col="تاريخ الإصدار",
    )

    rows: list[dict[str, Any]] = []
    for _, src in summary_raw.iterrows():
        ctid = src.get("contractid")
        cid = src.get("companyid")
        proj_key = _clean_text(src.get("اسم المشروع"), "")

        ctx = contract_id_map.get(ctid) if pd.notna(ctid) else None
        if ctx is None and proj_key and proj_key in project_name_map:
            ctx = project_name_map[proj_key]
        resolved_ctid = ctid if pd.notna(ctid) else (ctx.get("contractid") if ctx else None)
        resolved_cid = cid if pd.notna(cid) else (ctx.get("companyid") if ctx else None)
        comp_ctx = company_map.get(resolved_cid, {}) if pd.notna(resolved_cid) else {}

        fac = _clean_factory(
            src.get("اسم المصنع")
            or src.get("factoryname")
            or (ctx.get("اسم المصنع") if ctx else None)
            or comp_ctx.get("اسم المصنع")
        )
        comp = _clean_text(
            src.get("اسم الشركة")
            or src.get("companyname")
            or (ctx.get("اسم الشركة") if ctx else None)
            or comp_ctx.get("اسم الشركة"),
            "غير محدد",
        )
        proj = proj_key or (ctx.get("اسم المشروع") if ctx else "غير محدد")
        contract_date = _format_iso_date(src.get("تاريخ التعاقد")) or (ctx.get("تاريخ التعاقد", "") if ctx else "")
        last_edit = (ctx.get("آخر تعديل") if ctx else "") or comp_ctx.get("آخر تعديل", "")

        contract_val = _safe_float(src.get("قيمة التعاقد"))
        if contract_val is None and ctx is not None:
            contract_val = ctx.get("قيمة التعاقد")

        exec_val = _safe_float(src.get("حجم الاعمال المنفذة"))
        exec_pct = _safe_float(src.get("نسبة الاعمال المنفذة"))
        if exec_pct is None:
            exec_pct = _safe_ratio_pct(exec_val, contract_val)

        coll_val = _safe_float(src.get("التحصيلات"))
        coll_gap = _safe_diff(exec_val, coll_val)
        coll_pct = _safe_ratio_pct(coll_val, exec_val)

        due_val = _safe_float(src.get("المستحق صرفه"))
        adv_val = _safe_float(src.get("الدفعه المقدمه"))
        adv_rem = _safe_float(src.get("المتبقي من دفعات المقدمه"))

        work_26_acc = _safe_float(src.get("حجم الاعمال المنفذة 2026"))
        work_26_acc_pct = _safe_float(src.get("نسبة الاعمال المنفذة 2026"))
        if work_26_acc_pct is None:
            work_26_acc_pct = _safe_ratio_pct(work_26_acc, contract_val)

        work_26_act = _safe_float(src.get("حجم الاعمال المنفذة الفعليه 2026"))
        work_26_act_pct = _safe_float(src.get("نسبة الاعمال المنفذة الفعليه 2026"))
        if work_26_act_pct is None:
            work_26_act_pct = _safe_ratio_pct(work_26_act, contract_val)

        work_26_var = _safe_diff(work_26_act, work_26_acc)

        coll_26_acc = _safe_float(src.get("التحصيلات 2026"))
        coll_26_act = _safe_float(src.get("التحصيلات الفعليه 2026"))
        coll_26_var = _safe_diff(coll_26_act, coll_26_acc)

        mat_val = _safe_float(src.get("مواد اوليه"))
        mat_26 = _safe_float(src.get("مواد اوليه 2026"))
        sub_val = _safe_float(src.get("مقاولين باطن"))
        sub_26 = _safe_float(src.get("مقاولين باطن 2026"))
        direct_cost = _safe_direct_cost(mat_val, sub_val)
        direct_cost_pct = _safe_ratio_pct(direct_cost, exec_val)

        si_exp = _safe_float(src.get("مصروفات تامينات اجتماعية"))
        si_exp_26 = _safe_float(src.get("مصروفات تامينات اجتماعية 2026"))
        si_due = _safe_float(src.get("المستحق صرفه من تامينات اجتماعيه"))

        contract_link = _clean_url(src.get("رابط نسخة العقد")) or (ctx.get("رابط نسخة العقد") if ctx else None)
        inv_link = _clean_url(src.get("رابط نسخة المستخلص")) or (inv_links.get(resolved_ctid) if pd.notna(resolved_ctid) else None)
        chk_link = _clean_url(src.get("رابط نسخة الشيك")) or (chk_links.get(resolved_ctid) if pd.notna(resolved_ctid) else None)
        gr_link = _clean_url(src.get("رابط نسخة الضمان")) or (gr_links.get(resolved_ctid) if pd.notna(resolved_ctid) else None)
        si_link = _clean_url(src.get("رابط شهادة تامينات")) or (si_links.get(resolved_ctid) if pd.notna(resolved_ctid) else None)

        row_dict: dict[str, Any] = {
            "اسم المصنع": fac,
            "اسم الشركة": comp,
            "اسم المشروع": proj,
            "تاريخ التعاقد": contract_date,
            "_last_edit": last_edit,
            "قيمة التعاقد": contract_val,
            "حجم الاعمال المنفذة": exec_val,
            "نسبة الاعمال المنفذة": exec_pct,
            "التحصيلات": coll_val,
            "نسبة التحصيل %": coll_pct,
            "فجوة التحصيل عن الأعمال": coll_gap,
            "المستحق صرفه": due_val,
            "الدفعه المقدمه": adv_val,
            "المتبقي من دفعات المقدمه": adv_rem,
            "حجم الاعمال المنفذة 2026": work_26_acc,
            "نسبة الاعمال المنفذة 2026": work_26_acc_pct,
            "حجم الاعمال المنفذة الفعليه 2026": work_26_act,
            "نسبة الاعمال المنفذة الفعليه 2026": work_26_act_pct,
            "فارق الأعمال 2026 (فعلي - محاسبي)": work_26_var,
            "التحصيلات 2026": coll_26_acc,
            "التحصيلات الفعليه 2026": coll_26_act,
            "فارق التحصيلات 2026 (فعلي - محاسبي)": coll_26_var,
            "مواد اوليه": mat_val,
            "مواد اوليه 2026": mat_26,
            "مقاولين باطن": sub_val,
            "مقاولين باطن 2026": sub_26,
            "إجمالي التكاليف المباشرة": direct_cost,
            "نسبة التكاليف المباشرة %": direct_cost_pct,
            "مصروفات تامينات اجتماعية": si_exp,
            "مصروفات تامينات اجتماعية 2026": si_exp_26,
            "المستحق صرفه من تامينات اجتماعيه": si_due,
            "رابط نسخة العقد": contract_link,
            "رابط نسخة المستخلص": inv_link,
            "رابط نسخة الشيك": chk_link,
            "رابط نسخة الضمان": gr_link,
            "رابط شهادة تامينات": si_link,
        }
        rows.append(row_dict)

    out = pd.DataFrame(rows)
    if out.empty:
        return pd.DataFrame(columns=PROJECT_DETAIL_COLUMNS)

    if factory_name and factory_name != "الكل":
        out = out[out["اسم المصنع"] == factory_name]
    if company_name and company_name != "الكل":
        out = out[out["اسم الشركة"] == company_name]
    if project_name and project_name != "الكل":
        out = out[out["اسم المشروع"] == project_name]
    if only_2026_active and not out.empty:
        out = out[out.apply(_has_2026_activity, axis=1)]

    if out.empty:
        return pd.DataFrame(columns=PROJECT_DETAIL_COLUMNS)

    for col in (*SUMMARY_MONEY_COLUMNS, *SUMMARY_PCT_COLUMNS):
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")

    out = out.sort_values(
        ["اسم المصنع", "اسم الشركة", "قيمة التعاقد"],
        ascending=[True, True, False],
        na_position="last",
    ).reset_index(drop=True)
    return out


def _rollup_group_metrics(grp: pd.DataFrame) -> dict[str, Any]:
    """Aggregate money metrics with min_count=1 and compute weighted percentages (never summing %)."""
    rollup_money_cols = (
        "قيمة التعاقد",
        "حجم الاعمال المنفذة",
        "التحصيلات",
        "فجوة التحصيل عن الأعمال",
        "المستحق صرفه",
        "الدفعه المقدمه",
        "المتبقي من دفعات المقدمه",
        "حجم الاعمال المنفذة 2026",
        "حجم الاعمال المنفذة الفعليه 2026",
        "التحصيلات 2026",
        "التحصيلات الفعليه 2026",
        "مواد اوليه",
        "مواد اوليه 2026",
        "مقاولين باطن",
        "مقاولين باطن 2026",
        "إجمالي التكاليف المباشرة",
        "مصروفات تامينات اجتماعية",
        "مصروفات تامينات اجتماعية 2026",
        "المستحق صرفه من تامينات اجتماعيه",
    )
    res: dict[str, Any] = {
        col: _safe_sum(grp[col]) if col in grp.columns else None
        for col in rollup_money_cols
    }
    c_val = res["قيمة التعاقد"]
    ex_val = res["حجم الاعمال المنفذة"]
    coll_val = res["التحصيلات"]
    direct_val = res["إجمالي التكاليف المباشرة"]

    # Recompute exact net collection gap at aggregate level when both exist, else keep _safe_sum
    if ex_val is not None and coll_val is not None:
        res["فجوة التحصيل عن الأعمال"] = float(ex_val - coll_val)

    res["نسبة التنفيذ المرجحة %"] = _safe_ratio_pct(ex_val, c_val)
    res["نسبة الاعمال المنفذة 2026"] = _safe_ratio_pct(res["حجم الاعمال المنفذة 2026"], c_val)
    res["نسبة الاعمال المنفذة الفعليه 2026"] = _safe_ratio_pct(res["حجم الاعمال المنفذة الفعليه 2026"], c_val)
    res["نسبة التحصيل %"] = _safe_ratio_pct(coll_val, ex_val)
    res["نسبة التكاليف المباشرة %"] = _safe_ratio_pct(direct_val, ex_val)
    return res


def build_companies_summary_df(projects_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate project summary metrics by (factory, company) with weighted ratios."""
    if projects_df is None or projects_df.empty:
        return pd.DataFrame(columns=COMPANY_SUMMARY_COLUMNS)

    rows: list[dict[str, Any]] = []
    for (fac, comp), grp in projects_df.groupby(["اسم المصنع", "اسم الشركة"], dropna=False, sort=False):
        metrics = _rollup_group_metrics(grp)
        proj_cnt = int(grp["اسم المشروع"].nunique())

        valid_val = grp[grp["قيمة التعاقد"].notna()] if "قيمة التعاقد" in grp.columns else pd.DataFrame()
        if not valid_val.empty:
            top_idx = valid_val["قيمة التعاقد"].idxmax()
            largest_project = str(valid_val.loc[top_idx, "اسم المشروع"])
        else:
            largest_project = str(grp["اسم المشروع"].iloc[0])

        last_edits = [
            str(v).strip()
            for v in grp.get("_last_edit", pd.Series(dtype=object)).tolist()
            if v and str(v).strip()
        ]
        latest_edit = max(last_edits) if last_edits else ""

        row = {
            "اسم المصنع": fac,
            "اسم الشركة": comp,
            "عدد المشاريع": proj_cnt,
            "أكبر مشروع": largest_project,
            "آخر تعديل": latest_edit,
            **metrics,
        }
        rows.append(row)

    out = pd.DataFrame(rows, columns=COMPANY_SUMMARY_COLUMNS)
    for col in out.columns:
        if col in SUMMARY_MONEY_COLUMNS or col in SUMMARY_PCT_COLUMNS:
            out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")
    return out.sort_values("قيمة التعاقد", ascending=False, na_position="last").reset_index(drop=True)


def build_factory_supplier_breakdown_df(
    raw_data: dict[str, pd.DataFrame],
    *,
    factory_name: Optional[str] = None,
    company_name: Optional[str] = None,
    only_2026_active: bool = False,
) -> pd.DataFrame:
    """Aggregate supplier_monthly_cost + supplier by factory, raw material, and supplier name."""
    costs = raw_data.get("supplier_costs", pd.DataFrame())
    if costs is None or costs.empty:
        return pd.DataFrame(columns=SUPPLIER_BREAKDOWN_COLUMNS)

    companies_df = raw_data.get("companies", pd.DataFrame())
    suppliers_df = raw_data.get("suppliers", pd.DataFrame())
    company_map, _, _ = _build_context_lookups(companies_df, pd.DataFrame())

    sup_map: dict[Any, dict[str, str]] = {}
    if suppliers_df is not None and not suppliers_df.empty and "supplierid" in suppliers_df.columns:
        for _, srow in suppliers_df.iterrows():
            sid = srow.get("supplierid")
            if pd.isna(sid):
                continue
            sup_map[sid] = {
                "اسم المورد": _clean_text(srow.get("اسم المورد"), "غير محدد"),
                "المواد الخام": _clean_text(srow.get("المواد الخام"), "غير مصنف"),
            }

    work = costs.copy()
    facs: list[str] = []
    comps: list[str] = []
    mats: list[str] = []
    sups: list[str] = []
    vals: list[Optional[float]] = []
    vals_2026: list[Optional[float]] = []

    for _, row in work.iterrows():
        cid = row.get("companyid")
        sid = row.get("supplierid")
        c_ctx = company_map.get(cid, {}) if pd.notna(cid) else {}
        s_ctx = sup_map.get(sid, {}) if pd.notna(sid) else {}

        fac = _clean_factory(row.get("اسم المصنع") or row.get("factoryname") or c_ctx.get("اسم المصنع"))
        comp = _clean_text(row.get("اسم الشركة") or row.get("companyname") or c_ctx.get("اسم الشركة"), "غير محدد")
        mat = _clean_text(row.get("المواد الخام") or s_ctx.get("المواد الخام"), "غير مصنف")
        sup = _clean_text(row.get("اسم المورد") or s_ctx.get("اسم المورد"), "غير محدد")

        amt = _safe_float(row.get("القيمة خلال الفترة"))
        d_from = pd.to_datetime(row.get("من تاريخ"), errors="coerce")
        d_to = pd.to_datetime(row.get("الي تاريخ"), errors="coerce")
        in_2026 = (pd.notna(d_from) and d_from.year == 2026) or (pd.notna(d_to) and d_to.year == 2026)

        facs.append(fac)
        comps.append(comp)
        mats.append(mat)
        sups.append(sup)
        vals.append(amt)
        vals_2026.append(amt if in_2026 else np.nan)

    enriched = pd.DataFrame(
        {
            "اسم المصنع": facs,
            "اسم الشركة": comps,
            "المواد الخام": mats,
            "اسم المورد": sups,
            "القيمة خلال الفترة": pd.to_numeric(vals, errors="coerce"),
            "قيمة 2026": pd.to_numeric(vals_2026, errors="coerce"),
        }
    )

    if factory_name and factory_name != "الكل":
        enriched = enriched[enriched["اسم المصنع"] == factory_name]
    if company_name and company_name != "الكل":
        enriched = enriched[enriched["اسم الشركة"] == company_name]
    if only_2026_active and not enriched.empty:
        enriched = enriched[enriched["قيمة 2026"].notna() & (enriched["قيمة 2026"] != 0)]

    if enriched.empty:
        return pd.DataFrame(columns=SUPPLIER_BREAKDOWN_COLUMNS)

    grouped = (
        enriched.groupby(["اسم المصنع", "المواد الخام", "اسم المورد"], dropna=False, as_index=False)
        .agg({"القيمة خلال الفترة": lambda s: _safe_sum(s), "قيمة 2026": lambda s: _safe_sum(s)})
    )
    for col in ("القيمة خلال الفترة", "قيمة 2026"):
        grouped[col] = pd.to_numeric(grouped[col], errors="coerce").astype("float64")

    return (
        grouped[SUPPLIER_BREAKDOWN_COLUMNS]
        .sort_values(["اسم المصنع", "القيمة خلال الفترة"], ascending=[True, False], na_position="last")
        .reset_index(drop=True)
    )


def build_factories_summary_df(
    projects_df: pd.DataFrame,
    supplier_breakdown_df: Optional[pd.DataFrame] = None,
) -> pd.DataFrame:
    """Aggregate project summary metrics by factory (preserving NULL factory explicitly)."""
    if projects_df is None or projects_df.empty:
        return pd.DataFrame(columns=FACTORY_SUMMARY_COLUMNS)

    top_mat_by_factory: dict[str, str] = {}
    if supplier_breakdown_df is not None and not supplier_breakdown_df.empty:
        mat_grp = (
            supplier_breakdown_df.groupby(["اسم المصنع", "المواد الخام"], dropna=False, as_index=False)["القيمة خلال الفترة"]
            .sum(min_count=1)
        )
        mat_grp = mat_grp[mat_grp["القيمة خلال الفترة"].notna()].sort_values(
            "القيمة خلال الفترة", ascending=False
        )
        for _, mrow in mat_grp.iterrows():
            fac_key = str(mrow["اسم المصنع"])
            if fac_key not in top_mat_by_factory:
                top_mat_by_factory[fac_key] = f"{mrow['المواد الخام']} ({float(mrow['القيمة خلال الفترة']):,.0f})"

    rows: list[dict[str, Any]] = []
    for fac, grp in projects_df.groupby("اسم المصنع", dropna=False, sort=False):
        fac_label = _clean_factory(fac)
        metrics = _rollup_group_metrics(grp)
        rows.append(
            {
                "اسم المصنع": fac_label,
                "عدد الشركات": int(grp["اسم الشركة"].nunique()),
                "عدد المشاريع": int(grp["اسم المشروع"].nunique()),
                "أكبر بند موردين": top_mat_by_factory.get(fac_label, "—"),
                **metrics,
            }
        )

    out = pd.DataFrame(rows, columns=FACTORY_SUMMARY_COLUMNS)
    for col in out.columns:
        if col in SUMMARY_MONEY_COLUMNS or col in SUMMARY_PCT_COLUMNS:
            out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")
    return out.sort_values("قيمة التعاقد", ascending=False, na_position="last").reset_index(drop=True)


def compute_executive_kpis(
    projects_df: pd.DataFrame,
    companies_df: pd.DataFrame,
    factories_df: pd.DataFrame,
) -> dict[str, Any]:
    """Compute top executive metrics preserving NULL totals when absent."""
    if projects_df is None or projects_df.empty:
        return {
            "factories_count": 0,
            "companies_count": 0,
            "projects_count": 0,
            "contract_value": None,
            "executed_value": None,
            "execution_pct": None,
            "collections": None,
            "collection_pct": None,
            "amount_due": None,
            "remaining_advance": None,
        }

    contract_val = _safe_sum(projects_df["قيمة التعاقد"])
    executed_val = _safe_sum(projects_df["حجم الاعمال المنفذة"])
    collections_val = _safe_sum(projects_df["التحصيلات"])
    return {
        "factories_count": int(len(factories_df)) if factories_df is not None else 0,
        "companies_count": int(len(companies_df)) if companies_df is not None else 0,
        "projects_count": int(len(projects_df)),
        "contract_value": contract_val,
        "executed_value": executed_val,
        "execution_pct": _safe_ratio_pct(executed_val, contract_val),
        "collections": collections_val,
        "collection_pct": _safe_ratio_pct(collections_val, executed_val),
        "amount_due": _safe_sum(projects_df["المستحق صرفه"]),
        "remaining_advance": _safe_sum(projects_df["المتبقي من دفعات المقدمه"]),
    }


def compute_project_insight_flags(projects_df: pd.DataFrame) -> list[dict[str, str]]:
    """Derive executive highlight cards strictly from existing v_contract_summary fields."""
    if projects_df is None or projects_df.empty:
        return []

    flags: list[dict[str, str]] = []

    if "فجوة التحصيل عن الأعمال" in projects_df.columns:
        pos_gaps = projects_df[projects_df["فجوة التحصيل عن الأعمال"].notna() & (projects_df["فجوة التحصيل عن الأعمال"] > 0)]
        if not pos_gaps.empty:
            r = pos_gaps.loc[pos_gaps["فجوة التحصيل عن الأعمال"].idxmax()]
            flags.append(
                {
                    "title": "أكبر فجوة تحصيل عن الأعمال",
                    "project": f"{r['اسم الشركة']} — {r['اسم المشروع']}",
                    "value": f"{float(r['فجوة التحصيل عن الأعمال']):,.2f}",
                    "sub": f"التحصيلات {float(r['التحصيلات']):,.0f} من أعمال {float(r['حجم الاعمال المنفذة']):,.0f}",
                }
            )

    if "المتبقي من دفعات المقدمه" in projects_df.columns:
        advs = projects_df[projects_df["المتبقي من دفعات المقدمه"].notna() & (projects_df["المتبقي من دفعات المقدمه"] > 0)]
        if not advs.empty:
            r = advs.loc[advs["المتبقي من دفعات المقدمه"].idxmax()]
            flags.append(
                {
                    "title": "أعلى متبقي دفعة مقدمة",
                    "project": f"{r['اسم الشركة']} — {r['اسم المشروع']}",
                    "value": f"{float(r['المتبقي من دفعات المقدمه']):,.2f}",
                    "sub": f"مصنع: {r['اسم المصنع']}",
                }
            )

    if "فارق الأعمال 2026 (فعلي - محاسبي)" in projects_df.columns:
        vars_26 = projects_df[projects_df["فارق الأعمال 2026 (فعلي - محاسبي)"].notna()].copy()
        vars_26 = vars_26[vars_26["فارق الأعمال 2026 (فعلي - محاسبي)"].abs() > 0]
        if not vars_26.empty:
            idx = vars_26["فارق الأعمال 2026 (فعلي - محاسبي)"].abs().idxmax()
            r = vars_26.loc[idx]
            diff = float(r["فارق الأعمال 2026 (فعلي - محاسبي)"])
            flags.append(
                {
                    "title": "أبرز فارق 2026 (فعلي vs محاسبي)",
                    "project": f"{r['اسم الشركة']} — {r['اسم المشروع']}",
                    "value": f"{diff:+,.2f}",
                    "sub": f"فعلي {float(r['حجم الاعمال المنفذة الفعليه 2026']):,.0f} | محاسبي {float(r['حجم الاعمال المنفذة 2026']):,.0f}",
                }
            )

    if "نسبة التكاليف المباشرة %" in projects_df.columns:
        costs = projects_df[projects_df["نسبة التكاليف المباشرة %"].notna()]
        if not costs.empty:
            r = costs.loc[costs["نسبة التكاليف المباشرة %"].idxmax()]
            flags.append(
                {
                    "title": "أعلى نسبة تكاليف مباشرة / الأعمال",
                    "project": f"{r['اسم الشركة']} — {r['اسم المشروع']}",
                    "value": f"{float(r['نسبة التكاليف المباشرة %']):.1f}%",
                    "sub": f"مواد + مقاولين باطن: {float(r['إجمالي التكاليف المباشرة']):,.0f}",
                }
            )

    return flags


def _write_exec_excel_sheet(
    writer: pd.ExcelWriter,
    df: pd.DataFrame,
    sheet_name: str,
    banner_title: str,
) -> None:
    if df is None or df.empty:
        return
    from xlsxwriter.utility import xl_col_to_name

    export_df = df.drop(columns=["_last_edit"], errors="ignore").copy()
    wb = writer.book
    safe_sheet = sheet_name[:31]
    start_row = 3
    export_df.to_excel(writer, index=False, sheet_name=safe_sheet, startrow=start_row)
    ws = writer.sheets[safe_sheet]
    ws.right_to_left()
    ws.hide_gridlines(2)
    ws.set_zoom(105)

    nrows, ncols = export_df.shape
    last_col = xl_col_to_name(max(ncols - 1, 0))
    title_fmt = wb.add_format(
        {
            "bold": True,
            "font_size": 14,
            "align": "center",
            "valign": "vcenter",
            "bg_color": "#1F4E78",
            "font_color": "white",
            "border": 1,
        }
    )
    ws.merge_range(f"A1:{last_col}2", banner_title, title_fmt)
    ws.set_row(0, 24)
    ws.set_row(1, 24)

    money_fmt = wb.add_format({"num_format": EXCEL_MONEY_FORMAT, "align": "center"})
    pct_fmt = wb.add_format({"num_format": "0.00", "align": "center"})
    int_fmt = wb.add_format({"num_format": "#,##0", "align": "center"})
    text_fmt = wb.add_format({"align": "right"})
    link_fmt = wb.add_format({"font_color": "#0563C1", "underline": 1, "align": "center"})
    total_lbl_fmt = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1, "align": "right"})
    total_money_fmt = wb.add_format(
        {"bold": True, "bg_color": "#D9E1F2", "border": 1, "num_format": EXCEL_MONEY_FORMAT, "align": "center"}
    )
    total_int_fmt = wb.add_format(
        {"bold": True, "bg_color": "#D9E1F2", "border": 1, "num_format": "#,##0", "align": "center"}
    )

    ws.add_table(
        start_row,
        0,
        start_row + nrows,
        max(ncols - 1, 0),
        {
            "style": "Table Style Medium 2",
            "columns": [{"header": str(c)} for c in export_df.columns],
        },
    )

    count_cols = {"عدد المشاريع", "عدد الشركات"}
    total_row_idx = start_row + nrows + 1
    ws.write(total_row_idx, 0, "الإجمالي", total_lbl_fmt)

    for ci, col in enumerate(export_df.columns):
        col_str = str(col)
        is_pct = is_percentage_column(col_str)
        is_money = is_money_column(col_str) and not is_pct
        is_cnt = col_str in count_cols
        is_link = col_str in LINK_LABELS
        max_len = len(col_str)

        for ri, val in enumerate(export_df.iloc[:, ci], start=start_row + 1):
            is_missing = val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val)
            if is_link:
                url = _clean_url(val)
                if not url:
                    ws.write_blank(ri, ci, None, text_fmt)
                else:
                    lbl = LINK_LABELS[col_str]
                    ws.write_url(ri, ci, url, link_fmt, string=lbl)
                    max_len = max(max_len, len(lbl) + 2)
            elif is_missing or (isinstance(val, str) and not val.strip()):
                ws.write_blank(
                    ri,
                    ci,
                    None,
                    money_fmt if is_money else (pct_fmt if is_pct else text_fmt),
                )
            elif is_pct:
                num = parse_numeric_scalar(val)
                if num is not None:
                    ws.write_number(ri, ci, float(num), pct_fmt)
                    max_len = max(max_len, len(f"{num:.2f}"))
                else:
                    sval = str(val).strip()
                    ws.write(ri, ci, sval, text_fmt)
                    max_len = max(max_len, len(sval))
            elif is_money:
                num = parse_numeric_scalar(val)
                if num is not None:
                    ws.write_number(ri, ci, float(num), money_fmt)
                    max_len = max(max_len, len(f"{num:,.2f}"))
                else:
                    sval = str(val).strip()
                    ws.write(ri, ci, sval, text_fmt)
                    max_len = max(max_len, len(sval))
            elif is_cnt:
                num = parse_numeric_scalar(val)
                if num is not None:
                    ws.write_number(ri, ci, int(round(num)), int_fmt)
                    max_len = max(max_len, len(f"{int(round(num)):,}"))
            else:
                sval = str(val).strip()
                ws.write(ri, ci, sval, text_fmt)
                max_len = max(max_len, len(sval))

        if ci > 0:
            if is_money:
                col_sum = _safe_sum(export_df[col])
                if col_sum is not None:
                    ws.write_number(total_row_idx, ci, float(col_sum), total_money_fmt)
                else:
                    ws.write_blank(total_row_idx, ci, None, total_lbl_fmt)
            elif is_cnt:
                cnt_sum = pd.to_numeric(export_df[col], errors="coerce").fillna(0).sum()
                ws.write_number(total_row_idx, ci, int(round(cnt_sum)), total_int_fmt)
            else:
                ws.write(total_row_idx, ci, "", total_lbl_fmt)

        col_fmt = money_fmt if is_money else (pct_fmt if is_pct else None)
        ws.set_column(ci, ci, min(max(max_len + 4, 15), 42), col_fmt)

    ws.freeze_panes(start_row + 1, 0)


def build_executive_summary_excel_bytes(
    projects_df: pd.DataFrame,
    companies_df: pd.DataFrame,
    factories_df: pd.DataFrame,
    supplier_breakdown_df: Optional[pd.DataFrame] = None,
) -> bytes:
    """Build multi-sheet RTL Excel workbook for Projects, Companies, Factories, and Supplier breakdowns."""
    has_any = any(
        frame is not None and not frame.empty
        for frame in (projects_df, companies_df, factories_df, supplier_breakdown_df)
    )
    if not has_any:
        return b""

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        _write_exec_excel_sheet(
            writer,
            projects_df,
            "ملخص المشاريع",
            "الملخص التنفيذي — ملخص المشاريع (v_contract_summary)",
        )
        _write_exec_excel_sheet(
            writer,
            companies_df,
            "ملخص الشركات",
            "الملخص التنفيذي — ملخص الشركات المجمع",
        )
        _write_exec_excel_sheet(
            writer,
            factories_df,
            "ملخص المصانع",
            "الملخص التنفيذي — ملخص المصانع المجمع",
        )
        if supplier_breakdown_df is not None and not supplier_breakdown_df.empty:
            _write_exec_excel_sheet(
                writer,
                supplier_breakdown_df,
                "موردين المصانع",
                "تفاصيل تكاليف الموردين والمواد الخام حسب المصنع",
            )
    return buffer.getvalue()


def _inject_executive_css() -> None:
    st.markdown(
        _flatten_html(
            """
            <style>
            .ex-kpi-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
                gap: 12px;
                margin: 12px 0 18px 0;
                direction: rtl;
            }
            .ex-kpi-card {
                background: linear-gradient(145deg, #0d1b34 0%, #091120 100%);
                border: 1px solid rgba(56, 189, 248, 0.32);
                border-top: 3px solid #2563eb;
                border-radius: 14px;
                padding: 13px 15px;
                box-shadow: 0 6px 18px rgba(3, 10, 24, 0.32);
                text-align: right;
            }
            .ex-kpi-label {
                font-size: 12px;
                font-weight: 700;
                color: #93c5fd;
                margin-bottom: 6px;
            }
            .ex-kpi-value {
                font-size: 19px;
                font-weight: 800;
                color: #f8fafc;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                unicode-bidi: isolate;
                text-align: left;
                overflow-wrap: anywhere;
            }
            .ex-kpi-sub {
                font-size: 11.5px;
                color: #94a3b8;
                margin-top: 4px;
            }
            .ex-flag-grid, .ex-spot-grid, .ex-fac-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
                gap: 12px;
                margin: 10px 0 18px 0;
                direction: rtl;
            }
            .ex-flag-card, .ex-spot-card, .ex-fac-card {
                background: linear-gradient(145deg, #0c1830 0%, #080f1d 100%);
                border: 1px solid rgba(59, 130, 246, 0.32);
                border-radius: 14px;
                padding: 14px 16px;
                box-shadow: 0 6px 18px rgba(3, 10, 24, 0.32);
                text-align: right;
            }
            .ex-flag-card {
                border-right: 4px solid #38bdf8;
            }
            .ex-flag-title {
                font-size: 12px;
                font-weight: 800;
                color: #38bdf8;
                margin-bottom: 5px;
            }
            .ex-flag-project {
                font-size: 13.5px;
                font-weight: 700;
                color: #e2e8f0;
                margin-bottom: 6px;
            }
            .ex-flag-val {
                font-size: 18px;
                font-weight: 800;
                color: #f8fafc;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                text-align: left;
            }
            .ex-spot-top {
                display: flex;
                justify-content: space-between;
                align-items: center;
                gap: 8px;
                margin-bottom: 6px;
            }
            .ex-spot-name {
                font-size: 15.5px;
                font-weight: 800;
                color: #f1f5f9;
            }
            .ex-pill {
                background: rgba(37, 99, 235, 0.24);
                border: 1px solid rgba(96, 165, 250, 0.45);
                color: #bfdbfe;
                border-radius: 999px;
                padding: 2px 9px;
                font-size: 11px;
                font-weight: 700;
                white-space: nowrap;
            }
            .ex-spot-main {
                font-size: 19px;
                font-weight: 800;
                color: #38bdf8;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                text-align: left;
                margin: 4px 0 8px 0;
            }
            .ex-bar-track {
                height: 7px;
                border-radius: 999px;
                background: rgba(148, 163, 184, 0.16);
                overflow: hidden;
                margin: 6px 0 10px 0;
            }
            .ex-bar-fill {
                height: 100%;
                border-radius: 999px;
                background: linear-gradient(90deg, #2563eb 0%, #38bdf8 100%);
            }
            .ex-pair {
                display: grid;
                grid-template-columns: repeat(2, minmax(0, 1fr));
                gap: 8px;
                margin-bottom: 8px;
            }
            .ex-box {
                background: rgba(15, 23, 42, 0.72);
                border: 1px solid rgba(59, 130, 246, 0.2);
                border-radius: 10px;
                padding: 7px 9px;
                text-align: center;
            }
            .ex-box-lbl {
                font-size: 11px;
                color: #93c5fd;
                font-weight: 600;
            }
            .ex-box-val {
                font-size: 13px;
                font-weight: 800;
                color: #f8fafc;
                font-variant-numeric: tabular-nums;
                direction: ltr;
            }
            .ex-meta {
                display: flex;
                flex-wrap: wrap;
                justify-content: space-between;
                gap: 6px;
                font-size: 11.5px;
                color: #94a3b8;
                border-top: 1px solid rgba(59, 130, 246, 0.18);
                padding-top: 7px;
            }
            @media (max-width: 640px) {
                .ex-kpi-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
                    gap: 8px !important;
                }
                .ex-kpi-card {
                    padding: 10px 11px !important;
                }
                .ex-kpi-value {
                    font-size: 15px !important;
                }
                .ex-flag-grid, .ex-spot-grid, .ex-fac-grid {
                    grid-template-columns: 1fr !important;
                }
            }
            </style>
            """
        ),
        unsafe_allow_html=True,
    )


def _fmt_num(val: Any, suffix: str = "") -> str:
    num = parse_numeric_scalar(val)
    if num is None:
        return "—"
    return f"{num:,.2f}{suffix}"


def _fmt_pct(val: Any) -> str:
    num = parse_numeric_scalar(val)
    if num is None:
        return "—"
    return f"{num:.1f}%"


def _segmented_level(options: list[str], format_map: dict[str, str], key: str) -> str:
    last_key = f"{key}__last"
    last_val = st.session_state.get(last_key)
    if last_val not in options:
        last_val = options[0]
    if hasattr(st, "segmented_control"):
        kwargs: dict[str, Any] = {
            "options": options,
            "selection_mode": "single",
            "default": options[0],
            "format_func": lambda k: format_map[k],
            "key": key,
        }
        if "width" in inspect.signature(st.segmented_control).parameters:
            kwargs["width"] = "stretch"
        sel = st.segmented_control("مستوى العرض التنفيذي", **kwargs)
    else:
        sel = st.radio(
            "مستوى العرض التنفيذي",
            options=options,
            index=options.index(last_val),
            format_func=lambda k: format_map[k],
            horizontal=True,
            key=key,
        )
    resolved = sel if sel in options else last_val
    st.session_state[last_key] = resolved
    return resolved


def _render_kpi_cards(kpis: dict[str, Any]) -> None:
    items = [
        ("إجمالي قيمة العقود", _fmt_num(kpis["contract_value"]), f"{kpis['projects_count']:,} مشروع"),
        ("إجمالي الأعمال المنفذة", _fmt_num(kpis["executed_value"]), f"نسبة التنفيذ المرجحة: {_fmt_pct(kpis['execution_pct'])}"),
        ("إجمالي التحصيلات", _fmt_num(kpis["collections"]), f"نسبة التحصيل: {_fmt_pct(kpis['collection_pct'])}"),
        ("المستحق صرفه", _fmt_num(kpis["amount_due"]), "إجمالي مستحق المشاريع"),
        ("المتبقي من الدفعات المقدمة", _fmt_num(kpis["remaining_advance"]), "رصيد الدفعات المقدمة"),
        ("التغطية التنظيمية", f"{kpis['companies_count']:,} شركة", f"{kpis['factories_count']:,} مصنع"),
    ]
    cards = "".join(
        f'<div class="ex-kpi-card">'
        f'<div class="ex-kpi-label">{html.escape(lbl)}</div>'
        f'<div class="ex-kpi-value">{html.escape(val)}</div>'
        f'<div class="ex-kpi-sub">{html.escape(sub)}</div>'
        f"</div>"
        for lbl, val, sub in items
    )
    st.markdown(_flatten_html(f'<div class="ex-kpi-grid">{cards}</div>'), unsafe_allow_html=True)


def _render_project_insight_flags(flags: list[dict[str, str]]) -> None:
    if not flags:
        return
    st.markdown('<h3 class="hsec">💡 مؤشرات وتنبيهات المشاريع التنفيذية</h3>', unsafe_allow_html=True)
    cards = "".join(
        f'<div class="ex-flag-card">'
        f'<div class="ex-flag-title">{html.escape(f["title"])}</div>'
        f'<div class="ex-flag-project">{html.escape(f["project"])}</div>'
        f'<div class="ex-flag-val">{html.escape(f["value"])}</div>'
        f'<div class="ex-kpi-sub">{html.escape(f["sub"])}</div>'
        f"</div>"
        for f in flags
    )
    st.markdown(_flatten_html(f'<div class="ex-flag-grid">{cards}</div>'), unsafe_allow_html=True)


def _render_company_spotlights(companies_df: pd.DataFrame) -> None:
    if companies_df.empty:
        return
    st.markdown('<h3 class="hsec">🌟 بطاقات تركيز الشركات</h3>', unsafe_allow_html=True)

    def _build_cards(subset: pd.DataFrame) -> str:
        out: list[str] = []
        for _, r in subset.iterrows():
            exec_pct = min(max(parse_numeric_scalar(r.get("نسبة التنفيذ المرجحة %")) or 0.0, 0.0), 100.0)
            out.append(
                f'<div class="ex-spot-card">'
                f'<div class="ex-spot-top">'
                f'<span class="ex-spot-name">{html.escape(str(r["اسم الشركة"]))}</span>'
                f'<span class="ex-pill">{html.escape(str(r["اسم المصنع"]))} • {int(r["عدد المشاريع"]):,} مشروع</span>'
                f"</div>"
                f'<div class="ex-spot-main">{html.escape(_fmt_num(r.get("قيمة التعاقد")))}</div>'
                f'<div class="ex-bar-track"><div class="ex-bar-fill" style="width:{exec_pct:.1f}%"></div></div>'
                f'<div class="ex-pair">'
                f'<div class="ex-box"><div class="ex-box-lbl">الأعمال المنفذة ({html.escape(_fmt_pct(r.get("نسبة التنفيذ المرجحة %")))})</div>'
                f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("حجم الاعمال المنفذة")))}</div></div>'
                f'<div class="ex-box"><div class="ex-box-lbl">التحصيلات ({html.escape(_fmt_pct(r.get("نسبة التحصيل %")))})</div>'
                f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("التحصيلات")))}</div></div>'
                f"</div>"
                f'<div class="ex-meta">'
                f'<span>أكبر مشروع: {html.escape(str(r.get("أكبر مشروع") or "—"))}</span>'
                f'<span>أعمال 2026: {html.escape(_fmt_num(r.get("حجم الاعمال المنفذة 2026")))}</span>'
                f'<span>آخر تعديل: {html.escape(str(r.get("آخر تعديل") or "—"))}</span>'
                f"</div>"
                f"</div>"
            )
        return _flatten_html(f'<div class="ex-spot-grid">{"".join(out)}</div>')

    st.markdown(_build_cards(companies_df.head(6)), unsafe_allow_html=True)
    if len(companies_df) > 6:
        with st.expander(f"عرض باقي الشركات ({len(companies_df) - 6} شركة إضافية)", expanded=False):
            st.markdown(_build_cards(companies_df.iloc[6:]), unsafe_allow_html=True)


def _render_factory_snapshots(factories_df: pd.DataFrame) -> None:
    if factories_df.empty:
        return
    st.markdown('<h3 class="hsec">🏭 لقطة عمليات المصانع</h3>', unsafe_allow_html=True)
    cards: list[str] = []
    for _, r in factories_df.iterrows():
        exec_pct = min(max(parse_numeric_scalar(r.get("نسبة التنفيذ المرجحة %")) or 0.0, 0.0), 100.0)
        mat = parse_numeric_scalar(r.get("مواد اوليه")) or 0.0
        sub = parse_numeric_scalar(r.get("مقاولين باطن")) or 0.0
        cost_total = mat + sub
        mat_share = (mat / cost_total * 100.0) if cost_total > 0 else 50.0
        cards.append(
            f'<div class="ex-fac-card">'
            f'<div class="ex-spot-top">'
            f'<span class="ex-spot-name">🏭 {html.escape(str(r["اسم المصنع"]))}</span>'
            f'<span class="ex-pill">{int(r["عدد الشركات"]):,} شركة • {int(r["عدد المشاريع"]):,} مشروع</span>'
            f"</div>"
            f'<div class="ex-spot-main">{html.escape(_fmt_num(r.get("قيمة التعاقد")))}</div>'
            f'<div class="ex-bar-track"><div class="ex-bar-fill" style="width:{exec_pct:.1f}%"></div></div>'
            f'<div class="ex-pair">'
            f'<div class="ex-box"><div class="ex-box-lbl">الأعمال المنفذة ({html.escape(_fmt_pct(r.get("نسبة التنفيذ المرجحة %")))})</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("حجم الاعمال المنفذة")))}</div></div>'
            f'<div class="ex-box"><div class="ex-box-lbl">التحصيلات ({html.escape(_fmt_pct(r.get("نسبة التحصيل %")))})</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("التحصيلات")))}</div></div>'
            f'<div class="ex-box"><div class="ex-box-lbl">مواد أولية ({mat_share:.0f}%)</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("مواد اوليه")))}</div></div>'
            f'<div class="ex-box"><div class="ex-box-lbl">مقاولين باطن ({100.0 - mat_share:.0f}%)</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("مقاولين باطن")))}</div></div>'
            f"</div>"
            f'<div class="ex-meta">'
            f'<span>أعمال 2026: {html.escape(_fmt_num(r.get("حجم الاعمال المنفذة 2026")))}</span>'
            f'<span>فعلي 2026: {html.escape(_fmt_num(r.get("حجم الاعمال المنفذة الفعليه 2026")))}</span>'
            f'<span>أعلى موردين: {html.escape(str(r.get("أكبر بند موردين") or "—"))}</span>'
            f"</div>"
            f"</div>"
        )
    st.markdown(_flatten_html(f'<div class="ex-fac-grid">{"".join(cards)}</div>'), unsafe_allow_html=True)


def _column_config_for_summary(df: pd.DataFrame) -> dict[str, Any]:
    cfg: dict[str, Any] = {}
    for col in df.columns:
        if col in LINK_LABELS:
            cfg[col] = st.column_config.LinkColumn(label=col, display_text=f"🔗 {LINK_LABELS[col]}")
        elif is_percentage_column(col) and pd.api.types.is_numeric_dtype(df[col]):
            cfg[col] = st.column_config.NumberColumn(label=col, format="%.2f%%", step=0.01)
    return cfg


def render_executive_summary_report(conn: Optional[Client]) -> None:
    """Render the multi-level Executive Summary Report (Projects / Companies / Factories)."""
    _inject_executive_css()

    if conn is None:
        st.error("تعذر الاتصال بقاعدة البيانات.")
        return

    try:
        raw_data = fetch_executive_summary_data(conn)
    except Exception as exc:
        st.error(f"تعذر تحميل بيانات الملخص التنفيذي: {exc}")
        return

    base_projects = build_projects_summary_df(raw_data)
    if base_projects.empty:
        st.info("لا توجد بيانات متاحة في ملخص العقود.")
        return

    with st.container(border=True):
        c1, c2, c3, c4 = st.columns([0.9, 1.2, 1.2, 1.0], gap="small")
        with c1:
            factories = sorted(base_projects["اسم المصنع"].dropna().astype(str).unique().tolist())
            factory_choice = st.selectbox("المصنع", options=["الكل", *factories], key="ex_factory_filter")
        with c2:
            comp_pool = base_projects[base_projects["اسم المصنع"] == factory_choice] if factory_choice != "الكل" else base_projects
            companies = sorted(comp_pool["اسم الشركة"].dropna().astype(str).unique().tolist())
            company_choice = st.selectbox("الشركة", options=["الكل", *companies], key="ex_company_filter")
        with c3:
            proj_pool = comp_pool[comp_pool["اسم الشركة"] == company_choice] if company_choice != "الكل" else comp_pool
            projects = sorted(proj_pool["اسم المشروع"].dropna().astype(str).unique().tolist())
            project_choice = st.selectbox("المشروع", options=["الكل", *projects], key="ex_project_filter")
        with c4:
            focus_choice = st.selectbox(
                "تركيز العرض",
                options=["الكل", "نشاط 2026 فقط"],
                key="ex_focus_filter",
            )

    only_2026 = focus_choice == "نشاط 2026 فقط"
    projects_df = build_projects_summary_df(
        raw_data,
        factory_name=None if factory_choice == "الكل" else factory_choice,
        company_name=None if company_choice == "الكل" else company_choice,
        project_name=None if project_choice == "الكل" else project_choice,
        only_2026_active=only_2026,
    )
    supplier_breakdown_df = build_factory_supplier_breakdown_df(
        raw_data,
        factory_name=None if factory_choice == "الكل" else factory_choice,
        company_name=None if company_choice == "الكل" else company_choice,
        only_2026_active=only_2026,
    )
    companies_df = build_companies_summary_df(projects_df)
    factories_df = build_factories_summary_df(projects_df, supplier_breakdown_df=supplier_breakdown_df)
    kpis = compute_executive_kpis(projects_df, companies_df, factories_df)

    excel_bytes = build_executive_summary_excel_bytes(
        projects_df,
        companies_df,
        factories_df,
        supplier_breakdown_df=supplier_breakdown_df,
    )
    h1, h2 = st.columns([2.2, 1.1], gap="small")
    with h1:
        st.markdown("<h2 style='text-align:right; margin:0;'>📈 الملخص التنفيذي الشامل</h2>", unsafe_allow_html=True)
    with h2:
        if excel_bytes:
            st.download_button(
                label="📥 تنزيل Excel (الملخص التنفيذي)",
                data=excel_bytes,
                file_name=EXECUTIVE_EXCEL_FILE_NAME,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="executive_summary_excel_dl",
                use_container_width=True,
            )

    if projects_df.empty:
        st.info("لا توجد مشاريع مطابقة للتصفية المحددة.")
        return

    _render_kpi_cards(kpis)

    level = _segmented_level(
        ["projects", "companies", "factories"],
        {
            "projects": "🏗️ ملخص المشاريع",
            "companies": "🏢 ملخص الشركات",
            "factories": "🏭 ملخص المصانع",
        },
        key="ex_level_view",
    )

    if level == "projects":
        _render_project_insight_flags(compute_project_insight_flags(projects_df))
        st.markdown('<h3 class="hsec">📋 جدول ملخص المشاريع الكامل</h3>', unsafe_allow_html=True)
        disp_projects = projects_df.drop(columns=["_last_edit"], errors="ignore")
        # Keep only link columns that have at least one URL so the table stays clean
        drop_empty_links = [c for c in LINK_COLUMNS if c in disp_projects.columns and disp_projects[c].isna().all()]
        disp_projects = disp_projects.drop(columns=drop_empty_links, errors="ignore")
        render_selectable_dataframe(
            disp_projects,
            key="ex_projects_summary_tbl",
            column_config=_column_config_for_summary(disp_projects),
            hide_index=True,
        )
    elif level == "companies":
        _render_company_spotlights(companies_df)
        st.markdown('<h3 class="hsec">📊 جدول مقارنة الشركات</h3>', unsafe_allow_html=True)
        render_selectable_dataframe(
            companies_df,
            key="ex_companies_summary_tbl",
            column_config=_column_config_for_summary(companies_df),
            hide_index=True,
        )
    else:
        _render_factory_snapshots(factories_df)
        st.markdown('<h3 class="hsec">📊 جدول مقارنة المصانع</h3>', unsafe_allow_html=True)
        render_selectable_dataframe(
            factories_df,
            key="ex_factories_summary_tbl",
            column_config=_column_config_for_summary(factories_df),
            hide_index=True,
        )
        if not supplier_breakdown_df.empty:
            st.markdown('<h3 class="hsec">🧱 تفاصيل تكاليف الموردين والمواد الخام حسب المصنع</h3>', unsafe_allow_html=True)
            render_selectable_dataframe(
                supplier_breakdown_df,
                key="ex_factory_suppliers_tbl",
                hide_index=True,
            )
