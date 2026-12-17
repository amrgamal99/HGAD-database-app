"""Multi-level Executive Summary Report (الملخص التنفيذي: المشاريع، الشركات، المصانع)."""

from __future__ import annotations

from datetime import date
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

ARABIC_MONTHS: dict[int, str] = {
    1: "يناير",
    2: "فبراير",
    3: "مارس",
    4: "أبريل",
    5: "مايو",
    6: "يونيو",
    7: "يوليو",
    8: "أغسطس",
    9: "سبتمبر",
    10: "أكتوبر",
    11: "نوفمبر",
    12: "ديسمبر",
}

PERIOD_PROJECT_COLUMNS: list[str] = [
    "اسم المصنع",
    "اسم الشركة",
    "اسم المشروع",
    "تاريخ التعاقد",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "نسبة الاعمال المنفذة",
    "الدفعه المقدمه",
    "التحصيلات",
    "المستحق صرفه",
    "المستحق صرفه من تامينات اجتماعيه",
    "المتبقي من دفعات المقدمه",
    "مصروفات تامينات اجتماعية",
    "مواد اوليه",
    "مقاولين باطن",
]

PERIOD_COMPANY_COLUMNS: list[str] = [
    "اسم المصنع",
    "اسم الشركة",
    "عدد المشاريع",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "الدفعه المقدمه",
    "التحصيلات",
    "المستحق صرفه",
    "المستحق صرفه من تامينات اجتماعيه",
    "المتبقي من دفعات المقدمه",
    "مصروفات تامينات اجتماعية",
    "مواد اوليه",
    "مقاولين باطن",
]

PERIOD_FACTORY_COLUMNS: list[str] = [
    "اسم المصنع",
    "عدد الشركات",
    "عدد المشاريع",
    "أكبر بند موردين",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "الدفعه المقدمه",
    "التحصيلات",
    "المستحق صرفه",
    "المستحق صرفه من تامينات اجتماعيه",
    "المتبقي من دفعات المقدمه",
    "مصروفات تامينات اجتماعية",
    "مواد اوليه",
    "مقاولين باطن",
]

MONTHLY_SUMMARY_COLUMNS: list[str] = [
    "السنة",
    "الشهر",
    "حجم الاعمال المنفذة",
    "الدفعه المقدمه",
    "التحصيلات",
    "المستحق صرفه",
    "المستحق صرفه من تامينات اجتماعيه",
    "المتبقي من دفعات المقدمه",
    "مصروفات تامينات اجتماعية",
    "مواد اوليه",
    "مقاولين باطن",
]

PERIOD_SUPPLIER_BREAKDOWN_COLUMNS: list[str] = [
    "اسم المصنع",
    "المواد الخام",
    "اسم المورد",
    "القيمة خلال الفترة",
]

SUMMARY_MONEY_COLUMNS: tuple[str, ...] = (
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "التحصيلات",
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
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "المستحق صرفه من تامينات اجتماعيه",
)

SUMMARY_PCT_COLUMNS: tuple[str, ...] = (
    "نسبة الاعمال المنفذة",
    "نسبة الاعمال المنفذة 2026",
    "نسبة الاعمال المنفذة الفعليه 2026",
)

PROJECT_DETAIL_COLUMNS: list[str] = [
    "اسم المصنع",
    "اسم الشركة",
    "اسم المشروع",
    "تاريخ التعاقد",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "نسبة الاعمال المنفذة",
    "التحصيلات",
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
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "المستحق صرفه من تامينات اجتماعيه",
]

COMPANY_SUMMARY_COLUMNS: list[str] = [
    "اسم المصنع",
    "اسم الشركة",
    "عدد المشاريع",
    "قيمة التعاقد",
    "حجم الاعمال المنفذة",
    "التحصيلات",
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
    "التحصيلات",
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


_AR_TRANSLIT = str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ة": "ه", "ى": "ي", "ئ": "ي"})


def _normalize_ar(val: Any) -> str:
    return " ".join(_clean_text(val, "").translate(_AR_TRANSLIT).lower().split())


def _format_iso_date(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    parsed = pd.to_datetime(val, errors="coerce")
    return "" if pd.isna(parsed) else parsed.date().isoformat()


def _format_year_month(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    parsed = pd.to_datetime(val, errors="coerce")
    return "" if pd.isna(parsed) else f"{parsed.year:04d}-{parsed.month:02d}"


def _normalize_ym_range(
    start_ym: Optional[tuple[int, int]],
    end_ym: Optional[tuple[int, int]],
) -> tuple[Optional[tuple[int, int]], Optional[tuple[int, int]]]:
    if start_ym is None and end_ym is None:
        return None, None
    s = (int(start_ym[0]), int(start_ym[1])) if start_ym is not None else None
    e = (int(end_ym[0]), int(end_ym[1])) if end_ym is not None else None
    if s is not None and e is not None and s > e:
        return e, s
    return s, e


def format_period_label(
    start_ym: Optional[tuple[int, int]],
    end_ym: Optional[tuple[int, int]],
) -> str:
    """Human-readable Arabic month/year period label with NO day numbers."""
    s, e = _normalize_ym_range(start_ym, end_ym)
    if s is None and e is None:
        return "كل الفترات"
    if s is None:
        s = e
    if e is None:
        e = s
    assert s is not None and e is not None
    s_lbl = f"{ARABIC_MONTHS.get(s[1], str(s[1]))} {s[0]}"
    e_lbl = f"{ARABIC_MONTHS.get(e[1], str(e[1]))} {e[0]}"
    months_cnt = (e[0] - s[0]) * 12 + (e[1] - s[1]) + 1
    if s == e:
        return f"{s_lbl} (شهر واحد)"
    return f"{s_lbl} ← {e_lbl} ({months_cnt} شهور)"


def _filter_df_by_ym(
    df: Optional[pd.DataFrame],
    date_cols: tuple[str, ...],
    start_ym: Optional[tuple[int, int]],
    end_ym: Optional[tuple[int, int]],
) -> pd.DataFrame:
    """Filter DataFrame rows to [start_ym, end_ym] by year-month only (no day boundary issues)."""
    if df is None or df.empty:
        return pd.DataFrame()
    avail = [c for c in date_cols if c in df.columns]
    if not avail:
        return pd.DataFrame()

    eff = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
    for col in avail:
        parsed = pd.to_datetime(df[col], errors="coerce")
        eff = eff.combine_first(parsed)

    work = df.copy()
    work["_year"] = eff.dt.year
    work["_month"] = eff.dt.month
    work = work[work["_year"].notna() & work["_month"].notna()].copy()
    if work.empty:
        return work

    work["_year"] = work["_year"].astype(int)
    work["_month"] = work["_month"].astype(int)
    work["_ym_key"] = work["_year"] * 100 + work["_month"]

    s, e = _normalize_ym_range(start_ym, end_ym)
    if s is not None:
        work = work[work["_ym_key"] >= s[0] * 100 + s[1]]
    if e is not None:
        work = work[work["_ym_key"] <= e[0] * 100 + e[1]]
    return work


def get_available_years(raw_data: dict[str, pd.DataFrame]) -> list[int]:
    """Collect sorted distinct years (descending) from transactional tables and contracts."""
    years: set[int] = set()
    sources = (
        ("invoices", ("تاريخ إصدار المستخلص",)),
        ("checks", ("تاريخ استلام شيك", "تاريخ الشيك")),
        ("certificates", ("تاريخ الإصدار",)),
        ("supplier_costs", ("من تاريخ", "الي تاريخ")),
        ("contracts", ("تاريخ التعاقد",)),
    )
    for key, cols in sources:
        frame = raw_data.get(key)
        if frame is None or frame.empty:
            continue
        for col in cols:
            if col in frame.columns:
                yrs = pd.to_datetime(frame[col], errors="coerce").dt.year.dropna()
                years.update(int(y) for y in yrs.unique())
    if not years:
        years.add(date.today().year)
    return sorted(years, reverse=True)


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


def _safe_ratio_pct(numerator: Optional[float], denominator: Optional[float]) -> Optional[float]:
    if numerator is None or denominator is None or denominator <= 0:
        return None
    return float((numerator / denominator) * 100.0)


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


def _has_period_activity(row: dict[str, Any]) -> bool:
    cols = (
        "حجم الاعمال المنفذة",
        "الدفعه المقدمه",
        "التحصيلات",
        "المستحق صرفه",
        "المستحق صرفه من تامينات اجتماعيه",
        "المتبقي من دفعات المقدمه",
        "مصروفات تامينات اجتماعية",
        "مواد اوليه",
        "مقاولين باطن",
    )
    for col in cols:
        val = _safe_float(row.get(col))
        if val is not None and abs(val) > 0:
            return True
    return False


def _null_if_zero(val: Optional[float]) -> Optional[float]:
    if val is None:
        return None
    return None if abs(val) < 1e-9 else float(val)


def _compute_inv_exec_total(grp: pd.DataFrame) -> float:
    """Replicate SQL COALESCE(SUM(إجمالي المستخلص شامل الضريبة), SUM(قيمة المستخلص قبل الخصومات), 0)."""
    s_tot = _safe_sum(grp["إجمالي المستخلص شامل الضريبة"]) if "إجمالي المستخلص شامل الضريبة" in grp.columns else None
    if s_tot is not None:
        return float(s_tot)
    s_pre = _safe_sum(grp["قيمة المستخلص قبل الخصومات"]) if "قيمة المستخلص قبل الخصومات" in grp.columns else None
    if s_pre is not None:
        return float(s_pre)
    return 0.0


def _build_period_projects_df(
    raw_data: dict[str, pd.DataFrame],
    *,
    start_ym: Optional[tuple[int, int]],
    end_ym: Optional[tuple[int, int]],
    factory_name: Optional[str] = None,
    company_name: Optional[str] = None,
    project_name: Optional[str] = None,
    only_active_in_period: bool = True,
) -> pd.DataFrame:
    companies_df = raw_data.get("companies", pd.DataFrame())
    contracts_df = raw_data.get("contracts", pd.DataFrame())
    suppliers_df = raw_data.get("suppliers", pd.DataFrame())
    company_map, contract_id_map, _ = _build_context_lookups(companies_df, contracts_df)
    if not contract_id_map:
        return pd.DataFrame(columns=PERIOD_PROJECT_COLUMNS)

    sup_is_sub: dict[Any, bool] = {}
    if suppliers_df is not None and not suppliers_df.empty and "supplierid" in suppliers_df.columns:
        for _, srow in suppliers_df.iterrows():
            sid = srow.get("supplierid")
            if pd.notna(sid):
                sup_is_sub[sid] = _normalize_ar(srow.get("المواد الخام")) == "مقاول باطن"

    inv_f = _filter_df_by_ym(raw_data.get("invoices"), ("تاريخ إصدار المستخلص",), start_ym, end_ym)
    chk_f = _filter_df_by_ym(raw_data.get("checks"), ("تاريخ استلام شيك", "تاريخ الشيك"), start_ym, end_ym)
    cert_f = _filter_df_by_ym(raw_data.get("certificates"), ("تاريخ الإصدار",), start_ym, end_ym)
    sup_f = _filter_df_by_ym(raw_data.get("supplier_costs"), ("من تاريخ", "الي تاريخ"), start_ym, end_ym)

    inv_by_ct: dict[Any, dict[str, float]] = {}
    if not inv_f.empty and "contractid" in inv_f.columns:
        for ctid, grp in inv_f[inv_f["contractid"].notna()].groupby("contractid", dropna=True):
            adv_d1 = _safe_sum(grp["خصم دفعة مقدمة"]) if "خصم دفعة مقدمة" in grp.columns else None
            adv_d2 = _safe_sum(grp["خصم دفعة مقدمة 2"]) if "خصم دفعة مقدمة 2" in grp.columns else None
            net_due = _safe_sum(grp["صافي المستحق بعد الخصومات"]) if "صافي المستحق بعد الخصومات" in grp.columns else None
            si_ded = _safe_sum(grp["تامينات اجتماعية"]) if "تامينات اجتماعية" in grp.columns else None
            inv_by_ct[ctid] = {
                "exec": _compute_inv_exec_total(grp),
                "adv_ded": float((adv_d1 or 0.0) + (adv_d2 or 0.0)),
                "delta": float(net_due or 0.0),
                "delta_ins": float(si_ded or 0.0),
            }

    chk_by_ct: dict[Any, dict[str, Any]] = {}
    if not chk_f.empty and "contractid" in chk_f.columns:
        for ctid, grp in chk_f[chk_f["contractid"].notna()].groupby("contractid", dropna=True):
            purposes = grp["الغرض من إصدار الشيك"].map(_normalize_ar) if "الغرض من إصدار الشيك" in grp.columns else pd.Series("", index=grp.index)
            is_adv = purposes == "دفعه مقدمه"
            is_pay = purposes == "سداد مستخلص"
            is_ins = purposes == "رد تامينات اجتماعيه"
            vals = pd.to_numeric(grp["قيمة الشيك"].map(parse_numeric_scalar), errors="coerce") if "قيمة الشيك" in grp.columns else pd.Series(dtype="float64")
            adv_sum = float(vals[is_adv].sum()) if is_adv.any() else 0.0
            col_sum = float(vals.sum()) if vals.notna().any() else 0.0
            pay_sum = float(vals[is_pay].sum()) if is_pay.any() else 0.0
            ins_sum = float(vals[is_ins].sum()) if is_ins.any() else 0.0
            chk_by_ct[ctid] = {
                "adv": adv_sum,
                "coll": col_sum,
                "delta": -pay_sum,
                "delta_ins": -ins_sum,
                "has_non_adv": bool((~is_adv).any()),
            }

    cert_by_ct: dict[Any, float] = {}
    if not cert_f.empty and "contractid" in cert_f.columns and "قيمة التأمين" in cert_f.columns:
        for ctid, grp in cert_f[cert_f["contractid"].notna()].groupby("contractid", dropna=True):
            val = _safe_sum(grp["قيمة التأمين"])
            if val is not None:
                cert_by_ct[ctid] = float(val)

    mat_by_ct: dict[Any, float] = {}
    sub_by_ct: dict[Any, float] = {}
    if not sup_f.empty and "contractid" in sup_f.columns and "القيمة خلال الفترة" in sup_f.columns:
        for _, srow in sup_f[sup_f["contractid"].notna()].iterrows():
            ctid = srow.get("contractid")
            amt = _safe_float(srow.get("القيمة خلال الفترة"))
            if amt is None:
                continue
            sid = srow.get("supplierid")
            is_sub = _normalize_ar(srow.get("المواد الخام")) == "مقاول باطن" if "المواد الخام" in sup_f.columns and pd.notna(srow.get("المواد الخام")) else sup_is_sub.get(sid, False)
            if is_sub:
                sub_by_ct[ctid] = sub_by_ct.get(ctid, 0.0) + float(amt)
            else:
                mat_by_ct[ctid] = mat_by_ct.get(ctid, 0.0) + float(amt)

    rows: list[dict[str, Any]] = []
    for ctid, ctx in contract_id_map.items():
        cid = ctx.get("companyid")
        comp_ctx = company_map.get(cid, {}) if pd.notna(cid) else {}
        fac = ctx.get("اسم المصنع") or comp_ctx.get("اسم المصنع") or UNASSIGNED_FACTORY_LABEL
        comp = ctx.get("اسم الشركة") or comp_ctx.get("اسم الشركة") or "غير محدد"
        proj = ctx.get("اسم المشروع") or "غير محدد"
        contract_date_ym = _format_year_month(ctx.get("تاريخ التعاقد"))
        contract_val = ctx.get("قيمة التعاقد")

        inv_info = inv_by_ct.get(ctid)
        chk_info = chk_by_ct.get(ctid)

        exec_val = float(inv_info["exec"]) if inv_info else 0.0
        exec_pct = _safe_ratio_pct(exec_val, contract_val)
        adv_val = _null_if_zero(chk_info["adv"]) if chk_info else None
        coll_val = _null_if_zero(chk_info["coll"]) if chk_info else None

        has_balance_tx = bool(inv_info is not None or (chk_info is not None and chk_info["has_non_adv"]))
        due_val = float((inv_info["delta"] if inv_info else 0.0) + (chk_info["delta"] if chk_info else 0.0)) if has_balance_tx else None

        cid_int = None
        try:
            cid_int = int(cid) if pd.notna(cid) else None
        except Exception:
            cid_int = None
        if cid_int == 2 and has_balance_tx:
            si_due = _null_if_zero((inv_info["delta_ins"] if inv_info else 0.0) + (chk_info["delta_ins"] if chk_info else 0.0))
        else:
            si_due = None

        adv_rem = _null_if_zero((adv_val or 0.0) - (inv_info["adv_ded"] if inv_info else 0.0))
        si_exp = _null_if_zero(cert_by_ct.get(ctid))
        mat_val = _null_if_zero(mat_by_ct.get(ctid))
        sub_val = _null_if_zero(sub_by_ct.get(ctid))

        row_dict: dict[str, Any] = {
            "اسم المصنع": fac,
            "اسم الشركة": comp,
            "اسم المشروع": proj,
            "تاريخ التعاقد": contract_date_ym,
            "قيمة التعاقد": contract_val,
            "حجم الاعمال المنفذة": exec_val,
            "نسبة الاعمال المنفذة": exec_pct,
            "الدفعه المقدمه": adv_val,
            "التحصيلات": coll_val,
            "المستحق صرفه": due_val,
            "المستحق صرفه من تامينات اجتماعيه": si_due,
            "المتبقي من دفعات المقدمه": adv_rem,
            "مصروفات تامينات اجتماعية": si_exp,
            "مواد اوليه": mat_val,
            "مقاولين باطن": sub_val,
        }
        if only_active_in_period and not _has_period_activity(row_dict):
            continue
        rows.append(row_dict)

    out = pd.DataFrame(rows, columns=PERIOD_PROJECT_COLUMNS)
    if out.empty:
        return pd.DataFrame(columns=PERIOD_PROJECT_COLUMNS)

    if factory_name and factory_name != "الكل":
        out = out[out["اسم المصنع"] == factory_name]
    if company_name and company_name != "الكل":
        out = out[out["اسم الشركة"] == company_name]
    if project_name and project_name != "الكل":
        out = out[out["اسم المشروع"] == project_name]

    if out.empty:
        return pd.DataFrame(columns=PERIOD_PROJECT_COLUMNS)

    for col in (*SUMMARY_MONEY_COLUMNS, *SUMMARY_PCT_COLUMNS):
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")

    return out.sort_values(
        ["اسم المصنع", "اسم الشركة", "قيمة التعاقد"],
        ascending=[True, True, False],
        na_position="last",
    ).reset_index(drop=True)


def build_projects_summary_df(
    raw_data: dict[str, pd.DataFrame],
    *,
    factory_name: Optional[str] = None,
    company_name: Optional[str] = None,
    project_name: Optional[str] = None,
    only_2026_active: bool = False,
    start_ym: Optional[tuple[int, int]] = None,
    end_ym: Optional[tuple[int, int]] = None,
    only_active_in_period: bool = True,
) -> pd.DataFrame:
    """Build project-level executive summary from transactional tables (year-month period) or v_contract_summary."""
    s_ym, e_ym = _normalize_ym_range(start_ym, end_ym)
    if s_ym is not None or e_ym is not None:
        return _build_period_projects_df(
            raw_data,
            start_ym=s_ym,
            end_ym=e_ym,
            factory_name=factory_name,
            company_name=company_name,
            project_name=project_name,
            only_active_in_period=only_active_in_period,
        )

    summary_raw = raw_data.get("contract_summary", pd.DataFrame())
    if summary_raw is None or summary_raw.empty:
        return pd.DataFrame(columns=PROJECT_DETAIL_COLUMNS)

    companies_df = raw_data.get("companies", pd.DataFrame())
    contracts_df = raw_data.get("contracts", pd.DataFrame())
    company_map, contract_id_map, project_name_map = _build_context_lookups(companies_df, contracts_df)

    rows: list[dict[str, Any]] = []
    for _, src in summary_raw.iterrows():
        ctid = src.get("contractid")
        cid = src.get("companyid")
        proj_key = _clean_text(src.get("اسم المشروع"), "")

        ctx = contract_id_map.get(ctid) if pd.notna(ctid) else None
        if ctx is None and proj_key and proj_key in project_name_map:
            ctx = project_name_map[proj_key]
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

        contract_val = _safe_float(src.get("قيمة التعاقد"))
        if contract_val is None and ctx is not None:
            contract_val = ctx.get("قيمة التعاقد")

        exec_val = _safe_float(src.get("حجم الاعمال المنفذة"))
        exec_pct = _safe_float(src.get("نسبة الاعمال المنفذة"))
        if exec_pct is None:
            exec_pct = _safe_ratio_pct(exec_val, contract_val)

        coll_val = _safe_float(src.get("التحصيلات"))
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

        si_exp = _safe_float(src.get("مصروفات تامينات اجتماعية"))
        si_exp_26 = _safe_float(src.get("مصروفات تامينات اجتماعية 2026"))
        si_due = _safe_float(src.get("المستحق صرفه من تامينات اجتماعيه"))

        row_dict: dict[str, Any] = {
            "اسم المصنع": fac,
            "اسم الشركة": comp,
            "اسم المشروع": proj,
            "تاريخ التعاقد": contract_date,
            "قيمة التعاقد": contract_val,
            "حجم الاعمال المنفذة": exec_val,
            "نسبة الاعمال المنفذة": exec_pct,
            "التحصيلات": coll_val,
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
            "مصروفات تامينات اجتماعية": si_exp,
            "مصروفات تامينات اجتماعية 2026": si_exp_26,
            "المستحق صرفه من تامينات اجتماعيه": si_due,
        }
        rows.append(row_dict)

    out = pd.DataFrame(rows, columns=PROJECT_DETAIL_COLUMNS)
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
    """Aggregate money metrics with min_count=1 and compute weighted 2026 percentages if present."""
    has_2026 = "حجم الاعمال المنفذة 2026" in grp.columns
    rollup_money_cols = (
        "قيمة التعاقد",
        "حجم الاعمال المنفذة",
        "التحصيلات",
        "المستحق صرفه",
        "الدفعه المقدمه",
        "المتبقي من دفعات المقدمه",
        *(
            (
                "حجم الاعمال المنفذة 2026",
                "حجم الاعمال المنفذة الفعليه 2026",
                "التحصيلات 2026",
                "التحصيلات الفعليه 2026",
                "مواد اوليه 2026",
                "مقاولين باطن 2026",
                "مصروفات تامينات اجتماعية 2026",
            )
            if has_2026
            else ()
        ),
        "مواد اوليه",
        "مقاولين باطن",
        "مصروفات تامينات اجتماعية",
        "المستحق صرفه من تامينات اجتماعيه",
    )
    res: dict[str, Any] = {
        col: _safe_sum(grp[col]) if col in grp.columns else None
        for col in rollup_money_cols
    }
    if has_2026:
        c_val = res["قيمة التعاقد"]
        res["نسبة الاعمال المنفذة 2026"] = _safe_ratio_pct(res["حجم الاعمال المنفذة 2026"], c_val)
        res["نسبة الاعمال المنفذة الفعليه 2026"] = _safe_ratio_pct(res["حجم الاعمال المنفذة الفعليه 2026"], c_val)
    return res


def build_companies_summary_df(projects_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate project summary metrics by (factory, company) cleanly for both period and all-time modes."""
    target_cols = (
        COMPANY_SUMMARY_COLUMNS
        if projects_df is not None and "حجم الاعمال المنفذة 2026" in projects_df.columns
        else PERIOD_COMPANY_COLUMNS
    )
    if projects_df is None or projects_df.empty:
        return pd.DataFrame(columns=target_cols)

    rows: list[dict[str, Any]] = []
    for (fac, comp), grp in projects_df.groupby(["اسم المصنع", "اسم الشركة"], dropna=False, sort=False):
        metrics = _rollup_group_metrics(grp)
        proj_cnt = int(grp["اسم المشروع"].nunique())
        row = {
            "اسم المصنع": fac,
            "اسم الشركة": comp,
            "عدد المشاريع": proj_cnt,
            **metrics,
        }
        rows.append(row)

    out = pd.DataFrame(rows, columns=target_cols)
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
    start_ym: Optional[tuple[int, int]] = None,
    end_ym: Optional[tuple[int, int]] = None,
) -> pd.DataFrame:
    """Aggregate supplier_monthly_cost + supplier by factory, raw material, and supplier name."""
    s_ym, e_ym = _normalize_ym_range(start_ym, end_ym)
    period_mode = s_ym is not None or e_ym is not None
    target_cols = PERIOD_SUPPLIER_BREAKDOWN_COLUMNS if period_mode else SUPPLIER_BREAKDOWN_COLUMNS

    costs = raw_data.get("supplier_costs", pd.DataFrame())
    if costs is None or costs.empty:
        return pd.DataFrame(columns=target_cols)

    if period_mode:
        costs = _filter_df_by_ym(costs, ("من تاريخ", "الي تاريخ"), s_ym, e_ym)
        if costs.empty:
            return pd.DataFrame(columns=target_cols)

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
    if only_2026_active and not period_mode and not enriched.empty:
        enriched = enriched[enriched["قيمة 2026"].notna() & (enriched["قيمة 2026"] != 0)]

    if enriched.empty:
        return pd.DataFrame(columns=target_cols)

    agg_spec: dict[str, Any] = {"القيمة خلال الفترة": lambda s: _safe_sum(s)}
    if not period_mode:
        agg_spec["قيمة 2026"] = lambda s: _safe_sum(s)

    grouped = (
        enriched.groupby(["اسم المصنع", "المواد الخام", "اسم المورد"], dropna=False, as_index=False)
        .agg(agg_spec)
    )
    for col in ("القيمة خلال الفترة", "قيمة 2026"):
        if col in grouped.columns:
            grouped[col] = pd.to_numeric(grouped[col], errors="coerce").astype("float64")

    return (
        grouped[target_cols]
        .sort_values(["اسم المصنع", "القيمة خلال الفترة"], ascending=[True, False], na_position="last")
        .reset_index(drop=True)
    )


def build_factories_summary_df(
    projects_df: pd.DataFrame,
    supplier_breakdown_df: Optional[pd.DataFrame] = None,
) -> pd.DataFrame:
    """Aggregate project summary metrics by factory (preserving NULL factory explicitly)."""
    target_cols = (
        FACTORY_SUMMARY_COLUMNS
        if projects_df is not None and "حجم الاعمال المنفذة 2026" in projects_df.columns
        else PERIOD_FACTORY_COLUMNS
    )
    if projects_df is None or projects_df.empty:
        return pd.DataFrame(columns=target_cols)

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

    out = pd.DataFrame(rows, columns=target_cols)
    for col in out.columns:
        if col in SUMMARY_MONEY_COLUMNS or col in SUMMARY_PCT_COLUMNS:
            out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")
    return out.sort_values("قيمة التعاقد", ascending=False, na_position="last").reset_index(drop=True)


def build_monthly_summary_df(
    raw_data: dict[str, pd.DataFrame],
    *,
    factory_name: Optional[str] = None,
    company_name: Optional[str] = None,
    project_name: Optional[str] = None,
    start_ym: Optional[tuple[int, int]] = None,
    end_ym: Optional[tuple[int, int]] = None,
) -> pd.DataFrame:
    """Build chronological (السنة, الشهر) executive rollup with NO days from transactional tables."""
    s_ym, e_ym = _normalize_ym_range(start_ym, end_ym)
    companies_df = raw_data.get("companies", pd.DataFrame())
    contracts_df = raw_data.get("contracts", pd.DataFrame())
    suppliers_df = raw_data.get("suppliers", pd.DataFrame())
    company_map, contract_id_map, _ = _build_context_lookups(companies_df, contracts_df)

    sup_is_sub: dict[Any, bool] = {}
    if suppliers_df is not None and not suppliers_df.empty and "supplierid" in suppliers_df.columns:
        for _, srow in suppliers_df.iterrows():
            sid = srow.get("supplierid")
            if pd.notna(sid):
                sup_is_sub[sid] = _normalize_ar(srow.get("المواد الخام")) == "مقاول باطن"

    def _matches_context(df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return df
        facs: list[str] = []
        comps: list[str] = []
        projs: list[str] = []
        cids: list[Any] = []
        for _, r in df.iterrows():
            ctid = r.get("contractid")
            cid = r.get("companyid")
            ct_ctx = contract_id_map.get(ctid, {}) if pd.notna(ctid) else {}
            resolved_cid = cid if pd.notna(cid) else ct_ctx.get("companyid")
            cp_ctx = company_map.get(resolved_cid, {}) if pd.notna(resolved_cid) else {}
            facs.append(ct_ctx.get("اسم المصنع") or cp_ctx.get("اسم المصنع") or UNASSIGNED_FACTORY_LABEL)
            comps.append(ct_ctx.get("اسم الشركة") or cp_ctx.get("اسم الشركة") or "غير محدد")
            projs.append(ct_ctx.get("اسم المشروع") or "")
            cids.append(resolved_cid)
        out = df.copy()
        out["_fac"] = facs
        out["_comp"] = comps
        out["_proj"] = projs
        out["_cid"] = cids
        if factory_name and factory_name != "الكل":
            out = out[out["_fac"] == factory_name]
        if company_name and company_name != "الكل":
            out = out[out["_comp"] == company_name]
        if project_name and project_name != "الكل":
            out = out[out["_proj"] == project_name]
        return out

    inv_f = _matches_context(_filter_df_by_ym(raw_data.get("invoices"), ("تاريخ إصدار المستخلص",), s_ym, e_ym))
    chk_f = _matches_context(_filter_df_by_ym(raw_data.get("checks"), ("تاريخ استلام شيك", "تاريخ الشيك"), s_ym, e_ym))
    cert_f = _matches_context(_filter_df_by_ym(raw_data.get("certificates"), ("تاريخ الإصدار",), s_ym, e_ym))
    sup_f = _matches_context(_filter_df_by_ym(raw_data.get("supplier_costs"), ("من تاريخ", "الي تاريخ"), s_ym, e_ym))

    ym_keys: set[tuple[int, int]] = set()
    for frame in (inv_f, chk_f, cert_f, sup_f):
        if not frame.empty:
            for y, m in zip(frame["_year"].tolist(), frame["_month"].tolist()):
                ym_keys.add((int(y), int(m)))

    if not ym_keys:
        return pd.DataFrame(columns=MONTHLY_SUMMARY_COLUMNS)

    rows: list[dict[str, Any]] = []
    for y, m in sorted(ym_keys):
        inv_m = inv_f[(inv_f["_year"] == y) & (inv_f["_month"] == m)] if not inv_f.empty else pd.DataFrame()
        chk_m = chk_f[(chk_f["_year"] == y) & (chk_f["_month"] == m)] if not chk_f.empty else pd.DataFrame()
        cert_m = cert_f[(cert_f["_year"] == y) & (cert_f["_month"] == m)] if not cert_f.empty else pd.DataFrame()
        sup_m = sup_f[(sup_f["_year"] == y) & (sup_f["_month"] == m)] if not sup_f.empty else pd.DataFrame()

        # Replicate per-contract SQL COALESCE logic summed across month's invoices
        exec_val = 0.0
        adv_ded = 0.0
        inv_delta = 0.0
        inv_delta_ins_c2 = 0.0
        has_c2_tx = False
        if not inv_m.empty:
            if "contractid" in inv_m.columns and inv_m["contractid"].notna().any():
                for _, grp in inv_m.groupby("contractid", dropna=False):
                    exec_val += _compute_inv_exec_total(grp)
            else:
                exec_val += _compute_inv_exec_total(inv_m)
            d1 = _safe_sum(inv_m["خصم دفعة مقدمة"]) if "خصم دفعة مقدمة" in inv_m.columns else None
            d2 = _safe_sum(inv_m["خصم دفعة مقدمة 2"]) if "خصم دفعة مقدمة 2" in inv_m.columns else None
            adv_ded = float((d1 or 0.0) + (d2 or 0.0))
            inv_delta = float((_safe_sum(inv_m["صافي المستحق بعد الخصومات"]) if "صافي المستحق بعد الخصومات" in inv_m.columns else None) or 0.0)
            inv_c2 = inv_m[pd.to_numeric(inv_m["_cid"], errors="coerce") == 2]
            if not inv_c2.empty:
                has_c2_tx = True
                inv_delta_ins_c2 = float((_safe_sum(inv_c2["تامينات اجتماعية"]) if "تامينات اجتماعية" in inv_c2.columns else None) or 0.0)

        adv_val = 0.0
        coll_val = 0.0
        chk_delta = 0.0
        chk_delta_ins_c2 = 0.0
        has_non_adv_chk = False
        if not chk_m.empty:
            purposes = chk_m["الغرض من إصدار الشيك"].map(_normalize_ar) if "الغرض من إصدار الشيك" in chk_m.columns else pd.Series("", index=chk_m.index)
            is_adv = purposes == "دفعه مقدمه"
            is_pay = purposes == "سداد مستخلص"
            is_ins = purposes == "رد تامينات اجتماعيه"
            vals = pd.to_numeric(chk_m["قيمة الشيك"].map(parse_numeric_scalar), errors="coerce") if "قيمة الشيك" in chk_m.columns else pd.Series(dtype="float64")
            adv_val = float(vals[is_adv].sum()) if is_adv.any() else 0.0
            coll_val = float(vals.sum()) if vals.notna().any() else 0.0
            chk_delta = -float(vals[is_pay].sum()) if is_pay.any() else 0.0
            has_non_adv_chk = bool((~is_adv).any())
            c2_mask = (pd.to_numeric(chk_m["_cid"], errors="coerce") == 2) & is_ins
            if c2_mask.any():
                has_c2_tx = True
                chk_delta_ins_c2 = -float(vals[c2_mask].sum())

        has_bal = (not inv_m.empty) or has_non_adv_chk
        due_val = float(inv_delta + chk_delta) if has_bal else None
        si_due = _null_if_zero(inv_delta_ins_c2 + chk_delta_ins_c2) if has_c2_tx else None
        adv_rem = _null_if_zero(adv_val - adv_ded)

        si_exp = _null_if_zero(_safe_sum(cert_m["قيمة التأمين"]) if (not cert_m.empty and "قيمة التأمين" in cert_m.columns) else None)

        mat_sum = 0.0
        sub_sum = 0.0
        if not sup_m.empty and "القيمة خلال الفترة" in sup_m.columns:
            for _, srow in sup_m.iterrows():
                amt = _safe_float(srow.get("القيمة خلال الفترة"))
                if amt is None:
                    continue
                sid = srow.get("supplierid")
                is_sub = _normalize_ar(srow.get("المواد الخام")) == "مقاول باطن" if "المواد الخام" in sup_m.columns and pd.notna(srow.get("المواد الخام")) else sup_is_sub.get(sid, False)
                if is_sub:
                    sub_sum += float(amt)
                else:
                    mat_sum += float(amt)

        rows.append(
            {
                "السنة": int(y),
                "الشهر": f"{m:02d} - {ARABIC_MONTHS.get(m, str(m))}",
                "حجم الاعمال المنفذة": float(exec_val),
                "الدفعه المقدمه": _null_if_zero(adv_val),
                "التحصيلات": _null_if_zero(coll_val),
                "المستحق صرفه": due_val,
                "المستحق صرفه من تامينات اجتماعيه": si_due,
                "المتبقي من دفعات المقدمه": adv_rem,
                "مصروفات تامينات اجتماعية": si_exp,
                "مواد اوليه": _null_if_zero(mat_sum),
                "مقاولين باطن": _null_if_zero(sub_sum),
            }
        )

    out = pd.DataFrame(rows, columns=MONTHLY_SUMMARY_COLUMNS)
    out["السنة"] = pd.to_numeric(out["السنة"], errors="coerce").astype("Int64")
    for col in MONTHLY_SUMMARY_COLUMNS[2:]:
        out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")
    return out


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
            "collections": None,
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
        "collections": collections_val,
        "amount_due": _safe_sum(projects_df["المستحق صرفه"]),
        "remaining_advance": _safe_sum(projects_df["المتبقي من دفعات المقدمه"]),
    }


def _write_exec_excel_sheet(
    writer: pd.ExcelWriter,
    df: pd.DataFrame,
    sheet_name: str,
    banner_title: str,
) -> None:
    if df is None or df.empty:
        return
    from xlsxwriter.utility import xl_col_to_name

    export_df = df[[c for c in df.columns if "رابط" not in str(c) and c != "_last_edit"]].copy()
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
    year_fmt = wb.add_format({"num_format": "0", "align": "center"})
    text_fmt = wb.add_format({"align": "right"})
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
        is_year = col_str == "السنة"
        is_pct = is_percentage_column(col_str)
        is_money = is_money_column(col_str) and not is_pct and not is_year
        is_cnt = col_str in count_cols
        max_len = len(col_str)

        for ri, val in enumerate(export_df.iloc[:, ci], start=start_row + 1):
            is_missing = val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val)
            if is_missing or (isinstance(val, str) and not val.strip()):
                ws.write_blank(
                    ri,
                    ci,
                    None,
                    money_fmt if is_money else (pct_fmt if is_pct else (year_fmt if is_year else text_fmt)),
                )
            elif is_year:
                num = parse_numeric_scalar(val)
                if num is not None:
                    ws.write_number(ri, ci, int(round(num)), year_fmt)
                    max_len = max(max_len, 4)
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

        col_fmt = money_fmt if is_money else (pct_fmt if is_pct else (year_fmt if is_year else None))
        ws.set_column(ci, ci, min(max(max_len + 4, 15), 42), col_fmt)

    ws.freeze_panes(start_row + 1, 0)


def build_executive_summary_excel_bytes(
    projects_df: pd.DataFrame,
    companies_df: pd.DataFrame,
    factories_df: pd.DataFrame,
    supplier_breakdown_df: Optional[pd.DataFrame] = None,
    monthly_df: Optional[pd.DataFrame] = None,
    period_label: Optional[str] = None,
) -> bytes:
    """Build multi-sheet RTL Excel workbook for Projects, Companies, Factories, Monthly, and Supplier breakdowns."""
    has_any = any(
        frame is not None and not frame.empty
        for frame in (projects_df, companies_df, factories_df, monthly_df, supplier_breakdown_df)
    )
    if not has_any:
        return b""

    suffix = f" — {period_label}" if period_label else ""
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        _write_exec_excel_sheet(
            writer,
            projects_df,
            "ملخص المشاريع",
            f"الملخص التنفيذي — ملخص المشاريع{suffix}",
        )
        _write_exec_excel_sheet(
            writer,
            companies_df,
            "ملخص الشركات",
            f"الملخص التنفيذي — ملخص الشركات المجمع{suffix}",
        )
        _write_exec_excel_sheet(
            writer,
            factories_df,
            "ملخص المصانع",
            f"الملخص التنفيذي — ملخص المصانع المجمع{suffix}",
        )
        if monthly_df is not None and not monthly_df.empty:
            _write_exec_excel_sheet(
                writer,
                monthly_df,
                "الملخص الشهري",
                f"الملخص التنفيذي — التفصيل الشهري (شهور وسنين){suffix}",
            )
        if supplier_breakdown_df is not None and not supplier_breakdown_df.empty:
            _write_exec_excel_sheet(
                writer,
                supplier_breakdown_df,
                "موردين المصانع",
                f"تفاصيل تكاليف الموردين والمواد الخام حسب المصنع{suffix}",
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
            .ex-spot-grid, .ex-fac-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
                gap: 12px;
                margin: 10px 0 18px 0;
                direction: rtl;
            }
            .ex-spot-card, .ex-fac-card {
                background: linear-gradient(145deg, #0c1830 0%, #080f1d 100%);
                border: 1px solid rgba(59, 130, 246, 0.32);
                border-radius: 14px;
                padding: 14px 16px;
                box-shadow: 0 6px 18px rgba(3, 10, 24, 0.32);
                text-align: right;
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
            .ex-period-badge {
                display: inline-flex;
                align-items: center;
                gap: 8px;
                background: rgba(37, 99, 235, 0.16);
                border: 1px solid rgba(56, 189, 248, 0.4);
                color: #bae6fd;
                border-radius: 10px;
                padding: 6px 12px;
                font-size: 13px;
                font-weight: 700;
                margin: 4px 0 10px 0;
                direction: rtl;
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
                .ex-spot-grid, .ex-fac-grid {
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
        ("إجمالي الأعمال المنفذة", _fmt_num(kpis["executed_value"]), "إجمالي المنفذ بالمشاريع"),
        ("إجمالي التحصيلات", _fmt_num(kpis["collections"]), "إجمالي المحصل من المشاريع"),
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


def _render_company_spotlights(companies_df: pd.DataFrame) -> None:
    if companies_df.empty:
        return
    st.markdown('<h3 class="hsec">🌟 بطاقات تركيز الشركات</h3>', unsafe_allow_html=True)

    def _build_cards(subset: pd.DataFrame) -> str:
        out: list[str] = []
        has_2026 = "حجم الاعمال المنفذة 2026" in subset.columns
        for _, r in subset.iterrows():
            mid_meta = (
                f'<span>أعمال 2026: {html.escape(_fmt_num(r.get("حجم الاعمال المنفذة 2026")))}</span>'
                if has_2026
                else f'<span>مصروفات التأمينات: {html.escape(_fmt_num(r.get("مصروفات تامينات اجتماعية")))}</span>'
            )
            out.append(
                f'<div class="ex-spot-card">'
                f'<div class="ex-spot-top">'
                f'<span class="ex-spot-name">{html.escape(str(r["اسم الشركة"]))}</span>'
                f'<span class="ex-pill">{html.escape(str(r["اسم المصنع"]))} • {int(r["عدد المشاريع"]):,} مشروع</span>'
                f"</div>"
                f'<div class="ex-spot-main">{html.escape(_fmt_num(r.get("قيمة التعاقد")))}</div>'
                f'<div class="ex-pair">'
                f'<div class="ex-box"><div class="ex-box-lbl">الأعمال المنفذة</div>'
                f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("حجم الاعمال المنفذة")))}</div></div>'
                f'<div class="ex-box"><div class="ex-box-lbl">التحصيلات</div>'
                f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("التحصيلات")))}</div></div>'
                f"</div>"
                f'<div class="ex-meta">'
                f'<span>المستحق صرفه: {html.escape(_fmt_num(r.get("المستحق صرفه")))}</span>'
                f'{mid_meta}'
                f'<span>المتبقي من الدفعات: {html.escape(_fmt_num(r.get("المتبقي من دفعات المقدمه")))}</span>'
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
    has_2026 = "حجم الاعمال المنفذة 2026" in factories_df.columns
    for _, r in factories_df.iterrows():
        mat = parse_numeric_scalar(r.get("مواد اوليه")) or 0.0
        sub = parse_numeric_scalar(r.get("مقاولين باطن")) or 0.0
        cost_total = mat + sub
        mat_share = (mat / cost_total * 100.0) if cost_total > 0 else 50.0
        meta_pair = (
            f'<span>أعمال 2026: {html.escape(_fmt_num(r.get("حجم الاعمال المنفذة 2026")))}</span>'
            f'<span>فعلي 2026: {html.escape(_fmt_num(r.get("حجم الاعمال المنفذة الفعليه 2026")))}</span>'
            if has_2026
            else (
                f'<span>المستحق صرفه: {html.escape(_fmt_num(r.get("المستحق صرفه")))}</span>'
                f'<span>مصروفات التأمينات: {html.escape(_fmt_num(r.get("مصروفات تامينات اجتماعية")))}</span>'
            )
        )
        cards.append(
            f'<div class="ex-fac-card">'
            f'<div class="ex-spot-top">'
            f'<span class="ex-spot-name">🏭 {html.escape(str(r["اسم المصنع"]))}</span>'
            f'<span class="ex-pill">{int(r["عدد الشركات"]):,} شركة • {int(r["عدد المشاريع"]):,} مشروع</span>'
            f"</div>"
            f'<div class="ex-spot-main">{html.escape(_fmt_num(r.get("قيمة التعاقد")))}</div>'
            f'<div class="ex-pair">'
            f'<div class="ex-box"><div class="ex-box-lbl">الأعمال المنفذة</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("حجم الاعمال المنفذة")))}</div></div>'
            f'<div class="ex-box"><div class="ex-box-lbl">التحصيلات</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("التحصيلات")))}</div></div>'
            f'<div class="ex-box"><div class="ex-box-lbl">مواد أولية ({mat_share:.0f}%)</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("مواد اوليه")))}</div></div>'
            f'<div class="ex-box"><div class="ex-box-lbl">مقاولين باطن ({100.0 - mat_share:.0f}%)</div>'
            f'<div class="ex-box-val">{html.escape(_fmt_num(r.get("مقاولين باطن")))}</div></div>'
            f"</div>"
            f'<div class="ex-meta">'
            f'{meta_pair}'
            f'<span>أعلى موردين: {html.escape(str(r.get("أكبر بند موردين") or "—"))}</span>'
            f"</div>"
            f"</div>"
        )
    st.markdown(_flatten_html(f'<div class="ex-fac-grid">{"".join(cards)}</div>'), unsafe_allow_html=True)


def _column_config_for_summary(df: pd.DataFrame) -> dict[str, Any]:
    cfg: dict[str, Any] = {}
    for col in df.columns:
        if col == "السنة":
            cfg[col] = st.column_config.NumberColumn(label="السنة", format="%d")
        elif is_percentage_column(col) and pd.api.types.is_numeric_dtype(df[col]):
            cfg[col] = st.column_config.NumberColumn(label=col, format="%.2f%%", step=0.01)
    return cfg


def render_executive_summary_report(conn: Optional[Client]) -> None:
    """Render the multi-level Executive Summary Report (Projects / Companies / Factories / Monthly) over Year-Month periods."""
    _inject_executive_css()

    if conn is None:
        st.error("تعذر الاتصال بقاعدة البيانات.")
        return

    try:
        raw_data = fetch_executive_summary_data(conn)
    except Exception as exc:
        st.error(f"تعذر تحميل بيانات الملخص التنفيذي: {exc}")
        return

    avail_years = get_available_years(raw_data)
    default_year = avail_years[0]
    month_options = list(range(1, 13))
    month_fmt = lambda m: f"{int(m):02d} - {ARABIC_MONTHS[int(m)]}"

    start_ym: Optional[tuple[int, int]] = None
    end_ym: Optional[tuple[int, int]] = None
    only_2026 = False
    only_active_period = True
    swapped_notice = False

    with st.container(border=True):
        p_mode = st.selectbox(
            "نطاق الفترة الزمنية",
            options=["فترة زمنية (شهور وسنين)", "سنة كاملة", "كل الفترات"],
            key="ex_period_mode",
        )
        if p_mode == "فترة زمنية (شهور وسنين)":
            m1, m2, m3, m4 = st.columns(4, gap="small")
            with m1:
                from_year = st.selectbox("من سنة", options=avail_years, index=0, key="ex_from_year")
            with m2:
                from_month = st.selectbox(
                    "من شهر",
                    options=month_options,
                    index=0,
                    format_func=month_fmt,
                    key="ex_from_month",
                )
            with m3:
                to_year = st.selectbox("إلى سنة", options=avail_years, index=0, key="ex_to_year")
            with m4:
                to_month = st.selectbox(
                    "إلى شهر",
                    options=month_options,
                    index=11,
                    format_func=month_fmt,
                    key="ex_to_month",
                )
            raw_start = (int(from_year), int(from_month))
            raw_end = (int(to_year), int(to_month))
            if raw_start > raw_end:
                swapped_notice = True
            start_ym, end_ym = _normalize_ym_range(raw_start, raw_end)
            only_active_period = st.checkbox(
                "إظهار المشاريع ذات النشاط خلال الفترة فقط",
                value=True,
                key="ex_only_active_period",
            )
            if swapped_notice:
                st.caption("ℹ️ تم تبديل بداية ونهاية الفترة تلقائياً لتكون من الأقدم إلى الأحدث.")
        elif p_mode == "سنة كاملة":
            y_col, chk_col = st.columns([1.2, 2.0], gap="small")
            with y_col:
                sel_year = st.selectbox("السنة", options=avail_years, index=0, key="ex_single_year")
            with chk_col:
                only_active_period = st.checkbox(
                    "إظهار المشاريع ذات النشاط خلال السنة فقط",
                    value=True,
                    key="ex_only_active_year",
                )
            start_ym = (int(sel_year), 1)
            end_ym = (int(sel_year), 12)
        else:
            focus_choice = st.selectbox(
                "تركيز العرض",
                options=["الكل", "نشاط 2026 فقط"],
                key="ex_focus_filter",
            )
            only_2026 = focus_choice == "نشاط 2026 فقط"

        # Cascading context options always derived from contracts + companies so dropdowns stay populated
        _, contract_id_map, _ = _build_context_lookups(
            raw_data.get("companies", pd.DataFrame()),
            raw_data.get("contracts", pd.DataFrame()),
        )
        ctx_rows = list(contract_id_map.values())
        if not ctx_rows:
            base_ctx = build_projects_summary_df(raw_data)
            ctx_df = base_ctx[["اسم المصنع", "اسم الشركة", "اسم المشروع"]] if not base_ctx.empty else pd.DataFrame(columns=["اسم المصنع", "اسم الشركة", "اسم المشروع"])
        else:
            ctx_df = pd.DataFrame(ctx_rows)[["اسم المصنع", "اسم الشركة", "اسم المشروع"]].drop_duplicates()

        c1, c2, c3 = st.columns(3, gap="small")
        with c1:
            factories = sorted(ctx_df["اسم المصنع"].dropna().astype(str).unique().tolist()) if not ctx_df.empty else []
            factory_choice = st.selectbox("المصنع", options=["الكل", *factories], key="ex_factory_filter")
        with c2:
            comp_pool = ctx_df[ctx_df["اسم المصنع"] == factory_choice] if factory_choice != "الكل" else ctx_df
            companies = sorted(comp_pool["اسم الشركة"].dropna().astype(str).unique().tolist()) if not comp_pool.empty else []
            company_choice = st.selectbox("الشركة", options=["الكل", *companies], key="ex_company_filter")
        with c3:
            proj_pool = comp_pool[comp_pool["اسم الشركة"] == company_choice] if company_choice != "الكل" else comp_pool
            projects = sorted(proj_pool["اسم المشروع"].dropna().astype(str).unique().tolist()) if not proj_pool.empty else []
            project_choice = st.selectbox("المشروع", options=["الكل", *projects], key="ex_project_filter")

    period_label = format_period_label(start_ym, end_ym)
    f_arg = None if factory_choice == "الكل" else factory_choice
    c_arg = None if company_choice == "الكل" else company_choice
    p_arg = None if project_choice == "الكل" else project_choice

    projects_df = build_projects_summary_df(
        raw_data,
        factory_name=f_arg,
        company_name=c_arg,
        project_name=p_arg,
        only_2026_active=only_2026,
        start_ym=start_ym,
        end_ym=end_ym,
        only_active_in_period=only_active_period,
    )
    supplier_breakdown_df = build_factory_supplier_breakdown_df(
        raw_data,
        factory_name=f_arg,
        company_name=c_arg,
        only_2026_active=only_2026,
        start_ym=start_ym,
        end_ym=end_ym,
    )
    companies_df = build_companies_summary_df(projects_df)
    factories_df = build_factories_summary_df(projects_df, supplier_breakdown_df=supplier_breakdown_df)
    monthly_df = build_monthly_summary_df(
        raw_data,
        factory_name=f_arg,
        company_name=c_arg,
        project_name=p_arg,
        start_ym=start_ym,
        end_ym=end_ym,
    )
    kpis = compute_executive_kpis(projects_df, companies_df, factories_df)

    excel_bytes = build_executive_summary_excel_bytes(
        projects_df,
        companies_df,
        factories_df,
        supplier_breakdown_df=supplier_breakdown_df,
        monthly_df=monthly_df,
        period_label=period_label,
    )
    dl_file_name = (
        f"الملخص_التنفيذي_{start_ym[0]:04d}-{start_ym[1]:02d}_الى_{end_ym[0]:04d}-{end_ym[1]:02d}.xlsx"
        if start_ym is not None and end_ym is not None
        else EXECUTIVE_EXCEL_FILE_NAME
    )

    h1, h2 = st.columns([2.2, 1.1], gap="small")
    with h1:
        st.markdown("<h2 style='text-align:right; margin:0;'>📈 الملخص التنفيذي الشامل</h2>", unsafe_allow_html=True)
        st.markdown(
            f'<div class="ex-period-badge">📅 الفترة المختارة: {html.escape(period_label)}</div>',
            unsafe_allow_html=True,
        )
    with h2:
        if excel_bytes:
            st.download_button(
                label="📥 تنزيل Excel (الملخص التنفيذي)",
                data=excel_bytes,
                file_name=dl_file_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="executive_summary_excel_dl",
                use_container_width=True,
            )

    if projects_df.empty and monthly_df.empty:
        st.info("لا توجد بيانات مطابقة للفترة والتصفية المحددة.")
        return

    _render_kpi_cards(kpis)

    level = _segmented_level(
        ["projects", "companies", "factories", "monthly"],
        {
            "projects": "🏗️ ملخص المشاريع",
            "companies": "🏢 ملخص الشركات",
            "factories": "🏭 ملخص المصانع",
            "monthly": "📆 الملخص الشهري",
        },
        key="ex_level_view",
    )

    if level == "projects":
        st.markdown('<h3 class="hsec">📋 جدول ملخص المشاريع الكامل</h3>', unsafe_allow_html=True)
        render_selectable_dataframe(
            projects_df,
            key="ex_projects_summary_tbl",
            column_config=_column_config_for_summary(projects_df),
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
    elif level == "factories":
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
    else:
        st.markdown('<h3 class="hsec">📆 الملخص الشهري خلال الفترة المختارة (شهور وسنين)</h3>', unsafe_allow_html=True)
        if monthly_df.empty:
            st.info("لا توجد حركات مسجلة في الشهور المحددة.")
        else:
            render_selectable_dataframe(
                monthly_df,
                key="ex_monthly_summary_tbl",
                column_config=_column_config_for_summary(monthly_df),
                hide_index=True,
            )
