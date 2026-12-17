"""Dedicated Social Insurance Report (تقرير التأمينات الاجتماعية / شهادة تامينات)."""

from __future__ import annotations

from datetime import date
import html
from io import BytesIO
from typing import Any, Optional

import numpy as np
import pandas as pd
import streamlit as st
from supabase import Client

from components.selectable_dataframe import render_selectable_dataframe
from db.connection import fetch_social_insurance_report_data
from utils.money_format import (
    EXCEL_MONEY_FORMAT,
    is_money_column,
    is_percentage_column,
    parse_numeric_scalar,
)

SOCIAL_INSURANCE_EXCEL_FILE_NAME = "تقرير_التأمينات_الاجتماعية.xlsx"

GROUP_KEYS = ["اسم المصنع", "اسم الشركة", "اسم المشروع"]
COMPANY_GROUP_KEYS = ["اسم المصنع", "اسم الشركة"]

EXPENSE_PROJECT_COLUMNS = [
    "اسم المصنع",
    "اسم الشركة",
    "اسم المشروع",
    "عدد الشهادات",
    "قيمة التأمين",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "تامينات اجتماعية",
    "رد تامينات اجتماعيه (شيكات)",
    "المستحق صرفه من تامينات اجتماعيه",
]

EXPENSE_COMPANY_COLUMNS = [
    "اسم المصنع",
    "اسم الشركة",
    "عدد المشاريع",
    "عدد الشهادات",
    "قيمة التأمين",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "تامينات اجتماعية",
    "رد تامينات اجتماعيه (شيكات)",
    "المستحق صرفه من تامينات اجتماعيه",
]

CERTIFICATE_DETAIL_COLUMNS = [
    "اسم المصنع",
    "اسم الشركة",
    "اسم المشروع",
    "تاريخ الإصدار",
    "رقم الملف",
    "اسم الشهادة",
    "قيمة التأمين",
    "رابط شهادة تامينات",
]

CHECKS_DETAIL_COLUMNS = [
    "اسم المصنع",
    "اسم الشركة",
    "اسم المشروع",
    "رقم الشيك",
    "تاريخ الشيك",
    "تاريخ استلام شيك",
    "البنك",
    "قيمة الشيك",
    "الغرض من إصدار الشيك",
]


def _flatten_html(raw_html: str) -> str:
    return "".join(line.strip() for line in raw_html.strip().splitlines())


def _normalize_arabic(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = " ".join(str(val).replace("\u200f", "").replace("\u200e", "").strip().split())
    return s.translate(str.maketrans({"أ": "ا", "إ": "ا", "آ": "ا", "ى": "ي", "ئ": "ي", "ة": "ه"}))


def _clean_label(val: Any, fallback: str = "غير محدد") -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return fallback
    text = str(val).replace("\u200f", "").replace("\u200e", "").strip()
    if not text or text.lower() in ("nan", "none", "null"):
        return fallback
    return text


def is_social_insurance_check_purpose(val: Any) -> bool:
    """Return True when a check purpose refers to social insurance refunds or payments."""
    norm = _normalize_arabic(val)
    return "تامينات" in norm if norm else False


def _safe_sum(series: pd.Series) -> Optional[float]:
    if series is None or series.empty:
        return None
    nums = pd.to_numeric(series.map(parse_numeric_scalar), errors="coerce")
    if not nums.notna().any():
        return None
    return float(nums.sum(min_count=1))


def _to_date_series(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce").dt.date


def _build_lookups(
    companies_df: pd.DataFrame,
    contracts_df: pd.DataFrame,
) -> tuple[dict[Any, dict[str, str]], dict[Any, dict[str, Any]], dict[str, dict[str, Any]]]:
    company_map: dict[Any, dict[str, str]] = {}
    if companies_df is not None and not companies_df.empty and "companyid" in companies_df.columns:
        for _, row in companies_df.iterrows():
            cid = row.get("companyid")
            if pd.isna(cid):
                continue
            company_map[cid] = {
                "companyid": cid,
                "اسم الشركة": _clean_label(row.get("companyname")),
                "اسم المصنع": _clean_label(row.get("factoryname")),
            }

    contract_map: dict[Any, dict[str, Any]] = {}
    project_map: dict[str, dict[str, Any]] = {}
    if contracts_df is not None and not contracts_df.empty:
        for _, row in contracts_df.iterrows():
            ctid = row.get("contractid")
            cid = row.get("companyid")
            comp_info = company_map.get(cid, {})
            proj_name = _clean_label(row.get("اسم المشروع"))
            comp_name = _clean_label(row.get("companyname"), comp_info.get("اسم الشركة", "غير محدد"))
            fac_name = _clean_label(row.get("factoryname"), comp_info.get("اسم المصنع", "غير محدد"))
            entry = {
                "contractid": ctid,
                "companyid": cid,
                "اسم المصنع": fac_name,
                "اسم الشركة": comp_name,
                "اسم المشروع": proj_name,
            }
            if pd.notna(ctid):
                contract_map[ctid] = entry
            if proj_name != "غير محدد" and proj_name not in project_map:
                project_map[proj_name] = entry

    return company_map, contract_map, project_map


def _attach_context(
    df: pd.DataFrame,
    company_map: dict[Any, dict[str, str]],
    contract_map: dict[Any, dict[str, Any]],
    project_map: dict[str, dict[str, Any]],
) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()

    out = df.copy()
    factories: list[str] = []
    companies: list[str] = []
    projects: list[str] = []

    for _, row in out.iterrows():
        ctid = row.get("contractid")
        cid = row.get("companyid")
        raw_proj = _clean_label(row.get("اسم المشروع") or row.get("contractname"), "")
        ctx = contract_map.get(ctid) if pd.notna(ctid) else None
        if ctx is None and raw_proj and raw_proj in project_map:
            ctx = project_map[raw_proj]
        comp_ctx = company_map.get(cid) if pd.notna(cid) else None

        fac = _clean_label(
            row.get("اسم المصنع") or row.get("factoryname"),
            (ctx or {}).get("اسم المصنع") or (comp_ctx or {}).get("اسم المصنع") or "غير محدد",
        )
        comp = _clean_label(
            row.get("اسم الشركة") or row.get("companyname"),
            (ctx or {}).get("اسم الشركة") or (comp_ctx or {}).get("اسم الشركة") or "غير محدد",
        )
        proj = raw_proj or (ctx or {}).get("اسم المشروع") or "غير محدد"

        factories.append(fac)
        companies.append(comp)
        projects.append(proj)

    out["اسم المصنع"] = factories
    out["اسم الشركة"] = companies
    out["اسم المشروع"] = projects
    return out


def _apply_common_filters(
    df: pd.DataFrame,
    *,
    factory_name: Optional[str],
    company_name: Optional[str],
    project_name: Optional[str],
    year_filter: Optional[int],
    date_from: Optional[date],
    date_to: Optional[date],
    date_col: Optional[str] = None,
    fallback_date_col: Optional[str] = None,
    search_query: str = "",
    search_cols: tuple[str, ...] = (),
) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=df.columns if df is not None else [])

    work = df.copy()
    if factory_name and factory_name != "الكل":
        work = work[work["اسم المصنع"] == factory_name]
    if company_name and company_name != "الكل":
        work = work[work["اسم الشركة"] == company_name]
    if project_name and project_name != "الكل":
        work = work[work["اسم المشروع"] == project_name]

    if not work.empty and (year_filter is not None or date_from is not None or date_to is not None) and date_col:
        dates = pd.Series(pd.NaT, index=work.index)
        if date_col in work.columns:
            dates = pd.to_datetime(work[date_col], errors="coerce")
        if fallback_date_col and fallback_date_col in work.columns:
            dates = dates.combine_first(pd.to_datetime(work[fallback_date_col], errors="coerce"))
        d_series = dates.dt.date
        mask = pd.Series(True, index=work.index)
        if year_filter is not None:
            mask &= dates.dt.year == int(year_filter)
        if date_from is not None:
            mask &= d_series.notna() & (d_series >= date_from)
        if date_to is not None:
            mask &= d_series.notna() & (d_series <= date_to)
        work = work[mask]

    if not work.empty and search_query and search_query.strip():
        q = _normalize_arabic(search_query.strip())
        cols_present = [c for c in search_cols if c in work.columns]
        if cols_present:
            q_mask = pd.Series(False, index=work.index)
            for c in cols_present:
                q_mask |= work[c].map(lambda v: q in _normalize_arabic(v))
            work = work[q_mask]

    return work.reset_index(drop=True)


def prepare_social_insurance_datasets(
    raw_data: dict[str, pd.DataFrame],
    *,
    factory_name: Optional[str] = None,
    company_name: Optional[str] = None,
    project_name: Optional[str] = None,
    year_filter: Optional[int] = None,
    date_from: Optional[date] = None,
    date_to: Optional[date] = None,
    search_query: str = "",
    only_with_link: bool = False,
) -> dict[str, pd.DataFrame]:
    """Normalize, join, and filter all social insurance datasets while preserving NULLs."""
    companies_df = raw_data.get("companies", pd.DataFrame())
    contracts_df = raw_data.get("contracts", pd.DataFrame())
    company_map, contract_map, project_map = _build_lookups(companies_df, contracts_df)

    # 1. Certificates
    certs = _attach_context(raw_data.get("certificates", pd.DataFrame()), company_map, contract_map, project_map)
    if not certs.empty:
        if "قيمة التأمين" in certs.columns:
            certs["قيمة التأمين"] = pd.to_numeric(certs["قيمة التأمين"].map(parse_numeric_scalar), errors="coerce")
        if only_with_link and "رابط شهادة تامينات" in certs.columns:
            certs = certs[
                certs["رابط شهادة تامينات"].apply(
                    lambda v: pd.notna(v) and str(v).strip().lower().startswith(("http://", "https://"))
                )
            ]
        certs = _apply_common_filters(
            certs,
            factory_name=factory_name,
            company_name=company_name,
            project_name=project_name,
            year_filter=year_filter,
            date_from=date_from,
            date_to=date_to,
            date_col="تاريخ الإصدار",
            search_query=search_query,
            search_cols=("رقم الملف", "اسم الشهادة", "اسم الشركة", "اسم المشروع", "اسم المصنع"),
        )

    # 2. v_contract_summary (keeps companyid=2 & DB view metrics intact)
    summary = _attach_context(raw_data.get("contract_summary", pd.DataFrame()), company_map, contract_map, project_map)
    if not summary.empty:
        si_cols = [
            c
            for c in ("مصروفات تامينات اجتماعية", "مصروفات تامينات اجتماعية 2026", "المستحق صرفه من تامينات اجتماعيه")
            if c in summary.columns
        ]
        if si_cols:
            for c in si_cols:
                summary[c] = pd.to_numeric(summary[c].map(parse_numeric_scalar), errors="coerce")
            summary = summary[summary[si_cols].notna().any(axis=1)].copy()
        summary = _apply_common_filters(
            summary,
            factory_name=factory_name,
            company_name=company_name,
            project_name=project_name,
            year_filter=None,
            date_from=None,
            date_to=None,
            search_query=search_query,
            search_cols=("اسم الشركة", "اسم المشروع", "اسم المصنع"),
        )

    # 3. Invoice social insurance deductions
    invoices = _attach_context(raw_data.get("invoices", pd.DataFrame()), company_map, contract_map, project_map)
    if not invoices.empty and "تامينات اجتماعية" in invoices.columns:
        invoices["تامينات اجتماعية"] = pd.to_numeric(invoices["تامينات اجتماعية"].map(parse_numeric_scalar), errors="coerce")
        invoices = invoices[invoices["تامينات اجتماعية"].notna()].copy()
        invoices = _apply_common_filters(
            invoices,
            factory_name=factory_name,
            company_name=company_name,
            project_name=project_name,
            year_filter=year_filter,
            date_from=date_from,
            date_to=date_to,
            date_col="تاريخ إصدار المستخلص",
            search_query=search_query,
            search_cols=("اسم الشركة", "اسم المشروع", "اسم المصنع"),
        )
    else:
        invoices = pd.DataFrame()

    # 4. Social insurance checks
    checks = _attach_context(raw_data.get("checks", pd.DataFrame()), company_map, contract_map, project_map)
    if not checks.empty and "الغرض من إصدار الشيك" in checks.columns:
        checks = checks[checks["الغرض من إصدار الشيك"].map(is_social_insurance_check_purpose)].copy()
        if "قيمة الشيك" in checks.columns:
            checks["قيمة الشيك"] = pd.to_numeric(checks["قيمة الشيك"].map(parse_numeric_scalar), errors="coerce")
        checks = _apply_common_filters(
            checks,
            factory_name=factory_name,
            company_name=company_name,
            project_name=project_name,
            year_filter=year_filter,
            date_from=date_from,
            date_to=date_to,
            date_col="تاريخ الشيك",
            fallback_date_col="تاريخ استلام شيك",
            search_query=search_query,
            search_cols=("رقم الشيك", "البنك", "الغرض من إصدار الشيك", "اسم الشركة", "اسم المشروع", "اسم المصنع"),
        )
    else:
        checks = pd.DataFrame()

    # 5. Financial flow rows related to social insurance
    flow = _attach_context(raw_data.get("financial_flow", pd.DataFrame()), company_map, contract_map, project_map)
    if not flow.empty:
        flow_mask = pd.Series(False, index=flow.index)
        for col in ("تامينات اجتماعية", "المستحق صرفه من تامينات اجتماعيه"):
            if col in flow.columns:
                flow[col] = pd.to_numeric(flow[col].map(parse_numeric_scalar), errors="coerce")
                flow_mask |= flow[col].notna()
        if "الغرض من إصدار الشيك" in flow.columns:
            flow_mask |= flow["الغرض من إصدار الشيك"].map(is_social_insurance_check_purpose)
        if "قيمة الشيك" in flow.columns:
            flow["قيمة الشيك"] = pd.to_numeric(flow["قيمة الشيك"].map(parse_numeric_scalar), errors="coerce")
        flow = flow[flow_mask].copy()
        flow = _apply_common_filters(
            flow,
            factory_name=factory_name,
            company_name=company_name,
            project_name=project_name,
            year_filter=year_filter,
            date_from=date_from,
            date_to=date_to,
            date_col="التاريخ",
            search_query=search_query,
            search_cols=("نوع العملية", "الغرض من إصدار الشيك", "اسم الشركة", "اسم المشروع", "اسم المصنع"),
        )

    return {
        "certificates": certs,
        "contract_summary": summary,
        "invoices": invoices,
        "checks": checks,
        "financial_flow": flow,
    }


def _agg_sum_min_count_1(df: pd.DataFrame, col_name: str, out_name: Optional[str] = None) -> pd.DataFrame:
    target = out_name or col_name
    if df is None or df.empty or col_name not in df.columns:
        return pd.DataFrame(columns=[*GROUP_KEYS, target])
    work = df[[*GROUP_KEYS, col_name]].copy()
    work[col_name] = pd.to_numeric(work[col_name], errors="coerce")
    grouped = (
        work.groupby(GROUP_KEYS, dropna=False, as_index=False)[col_name]
        .sum(min_count=1)
        .rename(columns={col_name: target})
    )
    return grouped


def build_company_project_expenses_df(datasets: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Aggregate social insurance metrics for every (factory, company, project) without turning NULLs to 0."""
    certs = datasets.get("certificates", pd.DataFrame())
    summary = datasets.get("contract_summary", pd.DataFrame())
    invoices = datasets.get("invoices", pd.DataFrame())
    checks = datasets.get("checks", pd.DataFrame())
    flow = datasets.get("financial_flow", pd.DataFrame())

    base_frames = [f[GROUP_KEYS] for f in (certs, summary, invoices, checks) if f is not None and not f.empty]
    if not base_frames:
        return pd.DataFrame(columns=EXPENSE_PROJECT_COLUMNS)

    base = pd.concat(base_frames, ignore_index=True).drop_duplicates(subset=GROUP_KEYS).reset_index(drop=True)

    # Certificate counts & values
    if certs is not None and not certs.empty:
        cert_cnt = certs.groupby(GROUP_KEYS, dropna=False, as_index=False).size().rename(columns={"size": "عدد الشهادات"})
        base = base.merge(cert_cnt, on=GROUP_KEYS, how="left")
        base["عدد الشهادات"] = pd.to_numeric(base["عدد الشهادات"], errors="coerce").fillna(0).astype(int)
        base = base.merge(_agg_sum_min_count_1(certs, "قيمة التأمين"), on=GROUP_KEYS, how="left")
    else:
        base["عدد الشهادات"] = 0
        base["قيمة التأمين"] = np.nan

    # v_contract_summary expenses & due
    for col in ("مصروفات تامينات اجتماعية", "مصروفات تامينات اجتماعية 2026"):
        if summary is not None and not summary.empty and col in summary.columns:
            base = base.merge(_agg_sum_min_count_1(summary, col), on=GROUP_KEYS, how="left")
        else:
            base[col] = np.nan

    # Invoices deductions
    base = base.merge(_agg_sum_min_count_1(invoices, "تامينات اجتماعية"), on=GROUP_KEYS, how="left")

    # Refund checks
    base = base.merge(_agg_sum_min_count_1(checks, "قيمة الشيك", "رد تامينات اجتماعيه (شيكات)"), on=GROUP_KEYS, how="left")

    # Amount due from v_contract_summary, with optional fallback to latest v_financial_flow balance per project
    due_col = "المستحق صرفه من تامينات اجتماعيه"
    if summary is not None and not summary.empty and due_col in summary.columns:
        base = base.merge(_agg_sum_min_count_1(summary, due_col), on=GROUP_KEYS, how="left")
    else:
        base[due_col] = np.nan

    if flow is not None and not flow.empty and due_col in flow.columns:
        flow_valid = flow[flow[due_col].notna()].copy()
        if not flow_valid.empty:
            if "التاريخ" in flow_valid.columns:
                flow_valid["_dt"] = pd.to_datetime(flow_valid["التاريخ"], errors="coerce")
                flow_valid = flow_valid.sort_values("_dt", na_position="first")
            flow_due = flow_valid.groupby(GROUP_KEYS, dropna=False, as_index=False)[due_col].last()
            base = base.merge(flow_due, on=GROUP_KEYS, how="left", suffixes=("", "_flow"))
            base[due_col] = base[due_col].combine_first(base[f"{due_col}_flow"])
            base = base.drop(columns=[f"{due_col}_flow"])

    for col in EXPENSE_PROJECT_COLUMNS:
        if col not in base.columns:
            base[col] = np.nan

    base = base[EXPENSE_PROJECT_COLUMNS].sort_values(GROUP_KEYS, ascending=True, na_position="last").reset_index(drop=True)
    return base


def build_company_only_expenses_df(company_project_df: pd.DataFrame) -> pd.DataFrame:
    """Roll up social insurance expenses per (factory, company) cleanly."""
    if company_project_df is None or company_project_df.empty:
        return pd.DataFrame(columns=EXPENSE_COMPANY_COLUMNS)

    money_cols = [
        "قيمة التأمين",
        "مصروفات تامينات اجتماعية",
        "مصروفات تامينات اجتماعية 2026",
        "تامينات اجتماعية",
        "رد تامينات اجتماعيه (شيكات)",
        "المستحق صرفه من تامينات اجتماعيه",
    ]
    rows: list[dict[str, Any]] = []
    for (fac, comp), grp in company_project_df.groupby(COMPANY_GROUP_KEYS, dropna=False, sort=True):
        row: dict[str, Any] = {
            "اسم المصنع": fac,
            "اسم الشركة": comp,
            "عدد المشاريع": int(grp["اسم المشروع"].nunique()),
            "عدد الشهادات": int(pd.to_numeric(grp["عدد الشهادات"], errors="coerce").fillna(0).sum()),
        }
        for col in money_cols:
            row[col] = _safe_sum(grp[col]) if col in grp.columns else None
        rows.append(row)

    out = pd.DataFrame(rows, columns=EXPENSE_COMPANY_COLUMNS)
    for col in money_cols:
        out[col] = pd.to_numeric(out[col], errors="coerce").astype("float64")
    return out.sort_values(COMPANY_GROUP_KEYS, ascending=True, na_position="last").reset_index(drop=True)


def build_certificates_detail_df(datasets: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Return all certificate rows sorted by factory -> company -> project -> issue date."""
    certs = datasets.get("certificates", pd.DataFrame())
    if certs is None or certs.empty:
        return pd.DataFrame(columns=CERTIFICATE_DETAIL_COLUMNS)

    work = certs.copy()
    for col in CERTIFICATE_DETAIL_COLUMNS:
        if col not in work.columns:
            work[col] = np.nan

    work["_issue_dt"] = pd.to_datetime(work["تاريخ الإصدار"], errors="coerce")
    work = work.sort_values(
        ["اسم المصنع", "اسم الشركة", "اسم المشروع", "_issue_dt"],
        ascending=[True, True, True, True],
        na_position="last",
    ).reset_index(drop=True)

    work["تاريخ الإصدار"] = work["_issue_dt"].dt.strftime("%Y-%m-%d").fillna("")
    work["قيمة التأمين"] = pd.to_numeric(work["قيمة التأمين"], errors="coerce").astype("float64")
    work["رابط شهادة تامينات"] = work["رابط شهادة تامينات"].apply(
        lambda v: str(v).strip() if pd.notna(v) and str(v).strip().lower().startswith(("http://", "https://")) else None
    )
    return work[CERTIFICATE_DETAIL_COLUMNS].copy()


def build_social_insurance_checks_df(datasets: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Return social insurance refund/disbursement checks sorted by factory -> company -> project -> check date."""
    checks = datasets.get("checks", pd.DataFrame())
    if checks is None or checks.empty:
        return pd.DataFrame(columns=CHECKS_DETAIL_COLUMNS)

    work = checks.copy()
    for col in CHECKS_DETAIL_COLUMNS:
        if col not in work.columns:
            work[col] = np.nan

    work["_chk_dt"] = pd.to_datetime(work["تاريخ الشيك"], errors="coerce")
    work = work.sort_values(
        ["اسم المصنع", "اسم الشركة", "اسم المشروع", "_chk_dt"],
        ascending=[True, True, True, True],
        na_position="last",
    ).reset_index(drop=True)

    for dcol in ("تاريخ الشيك", "تاريخ استلام شيك"):
        work[dcol] = pd.to_datetime(work[dcol], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    work["قيمة الشيك"] = pd.to_numeric(work["قيمة الشيك"], errors="coerce").astype("float64")
    return work[CHECKS_DETAIL_COLUMNS].copy()


def compute_social_insurance_kpis(
    company_project_df: pd.DataFrame,
    certificates_df: pd.DataFrame,
) -> dict[str, Any]:
    """Compute top-level summary metrics without substituting NULL totals with misleading zeros."""
    return {
        "certificates_count": int(len(certificates_df)) if certificates_df is not None else 0,
        "projects_count": int(len(company_project_df)) if company_project_df is not None else 0,
        "certificate_value_total": _safe_sum(certificates_df["قيمة التأمين"]) if certificates_df is not None and not certificates_df.empty else None,
        "expenses_total": _safe_sum(company_project_df["مصروفات تامينات اجتماعية"]) if not company_project_df.empty else None,
        "expenses_2026_total": _safe_sum(company_project_df["مصروفات تامينات اجتماعية 2026"]) if not company_project_df.empty else None,
        "invoice_deductions_total": _safe_sum(company_project_df["تامينات اجتماعية"]) if not company_project_df.empty else None,
        "checks_refund_total": _safe_sum(company_project_df["رد تامينات اجتماعيه (شيكات)"]) if not company_project_df.empty else None,
        "amount_due_total": _safe_sum(company_project_df["المستحق صرفه من تامينات اجتماعيه"]) if not company_project_df.empty else None,
    }


def _write_si_excel_sheet(
    writer: pd.ExcelWriter,
    df: pd.DataFrame,
    sheet_name: str,
    banner_title: str,
    *,
    link_col_name: Optional[str] = None,
) -> None:
    if df is None or df.empty:
        return
    from xlsxwriter.utility import xl_col_to_name

    wb = writer.book
    safe_sheet = sheet_name[:31]
    start_row = 3
    df.to_excel(writer, index=False, sheet_name=safe_sheet, startrow=start_row)
    ws = writer.sheets[safe_sheet]
    ws.right_to_left()
    ws.hide_gridlines(2)
    ws.set_zoom(110)

    nrows, ncols = df.shape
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
    int_fmt = wb.add_format({"num_format": "#,##0", "align": "center"})
    text_fmt = wb.add_format({"align": "right"})
    link_fmt = wb.add_format({"font_color": "#0563C1", "underline": 1, "align": "center"})
    total_lbl_fmt = wb.add_format(
        {"bold": True, "bg_color": "#D9E1F2", "border": 1, "align": "right"}
    )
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
            "columns": [{"header": str(c)} for c in df.columns],
        },
    )

    count_cols = {"عدد الشهادات", "عدد المشاريع"}
    no_comma_str_cols = {"رقم الشيك", "رقم الملف"}
    total_row_idx = start_row + nrows + 1
    ws.write(total_row_idx, 0, "الإجمالي", total_lbl_fmt)

    for ci, col in enumerate(df.columns):
        col_str = str(col)
        is_money = is_money_column(col_str) and not is_percentage_column(col_str)
        is_cnt = col_str in count_cols
        max_len = len(col_str)

        for ri, val in enumerate(df.iloc[:, ci], start=start_row + 1):
            is_missing = val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val)
            if link_col_name and col_str == link_col_name:
                if is_missing or not str(val).strip().lower().startswith(("http://", "https://")):
                    ws.write_blank(ri, ci, None, text_fmt)
                else:
                    ws.write_url(ri, ci, str(val).strip(), link_fmt, string="فتح الشهادة")
                    max_len = max(max_len, 14)
            elif is_missing or (isinstance(val, str) and not val.strip()):
                ws.write_blank(ri, ci, None, money_fmt if is_money else text_fmt)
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
                ws.write(ri, ci, sval, text_fmt if col_str not in no_comma_str_cols else None)
                max_len = max(max_len, len(sval))

        if ci > 0:
            if is_money:
                col_sum = _safe_sum(df[col])
                if col_sum is not None:
                    ws.write_number(total_row_idx, ci, float(col_sum), total_money_fmt)
                else:
                    ws.write_blank(total_row_idx, ci, None, total_lbl_fmt)
            elif is_cnt:
                cnt_sum = pd.to_numeric(df[col], errors="coerce").fillna(0).sum()
                ws.write_number(total_row_idx, ci, int(round(cnt_sum)), total_int_fmt)
            else:
                ws.write(total_row_idx, ci, "", total_lbl_fmt)

        ws.set_column(ci, ci, min(max(max_len + 5, 16), 44), money_fmt if is_money else None)

    ws.freeze_panes(start_row + 1, 0)


def build_social_insurance_excel_bytes(
    company_project_df: pd.DataFrame,
    company_only_df: pd.DataFrame,
    certificates_df: pd.DataFrame,
    checks_df: Optional[pd.DataFrame] = None,
) -> bytes:
    """Build multi-sheet RTL Excel workbook for Social Insurance report."""
    has_any = any(
        frame is not None and not frame.empty
        for frame in (company_project_df, company_only_df, certificates_df, checks_df)
    )
    if not has_any:
        return b""

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        _write_si_excel_sheet(
            writer,
            company_project_df,
            "مصروفات كل شركة ومشروع",
            "مصروفات التأمينات الاجتماعية — كل شركة وكل مشروع",
        )
        _write_si_excel_sheet(
            writer,
            company_only_df,
            "مصروفات كل شركة",
            "مصروفات التأمينات الاجتماعية — إجمالي كل شركة",
        )
        _write_si_excel_sheet(
            writer,
            certificates_df,
            "كل شهادات التأمينات",
            "بيان كل شهادات التأمينات الاجتماعية (مرتبة حسب المصنع والشركة والمشروع)",
            link_col_name="رابط شهادة تامينات",
        )
        if checks_df is not None and not checks_df.empty:
            _write_si_excel_sheet(
                writer,
                checks_df,
                "شيكات رد التأمينات",
                "شيكات رد وصرف التأمينات الاجتماعية",
            )
    return buffer.getvalue()


def _inject_social_insurance_css() -> None:
    st.markdown(
        _flatten_html(
            """
            <style>
            .si-kpi-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(185px, 1fr));
                gap: 12px;
                margin: 12px 0 18px 0;
                direction: rtl;
            }
            .si-kpi-card {
                background: linear-gradient(145deg, #0d1b34 0%, #091120 100%);
                border: 1px solid rgba(56, 189, 248, 0.32);
                border-top: 3px solid #2563eb;
                border-radius: 14px;
                padding: 13px 15px;
                box-shadow: 0 6px 18px rgba(3, 10, 24, 0.32);
                text-align: right;
            }
            .si-kpi-label {
                font-size: 12px;
                font-weight: 700;
                color: #93c5fd;
                margin-bottom: 6px;
            }
            .si-kpi-value {
                font-size: 19px;
                font-weight: 800;
                color: #f8fafc;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                unicode-bidi: isolate;
                text-align: left;
                overflow-wrap: anywhere;
            }
            .si-kpi-sub {
                font-size: 11px;
                color: #94a3b8;
                margin-top: 4px;
            }
            @media (max-width: 640px) {
                .si-kpi-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
                    gap: 8px !important;
                }
                .si-kpi-card {
                    padding: 10px 11px !important;
                }
                .si-kpi-value {
                    font-size: 15px !important;
                }
            }
            </style>
            """
        ),
        unsafe_allow_html=True,
    )


def _format_kpi_amount(val: Optional[float]) -> str:
    return "—" if val is None else f"{val:,.2f}"


def _render_kpi_cards(kpis: dict[str, Any]) -> None:
    items = [
        ("إجمالي قيمة الشهادات", _format_kpi_amount(kpis["certificate_value_total"]), f"{kpis['certificates_count']:,} شهادة"),
        ("مصروفات تامينات اجتماعية", _format_kpi_amount(kpis["expenses_total"]), f"{kpis['projects_count']:,} مشروع"),
        ("مصروفات تامينات اجتماعية 2026", _format_kpi_amount(kpis["expenses_2026_total"]), "سنة 2026"),
        ("خصم تأمينات بالمستخلصات", _format_kpi_amount(kpis["invoice_deductions_total"]), "إجمالي الفواتير"),
        ("رد تامينات اجتماعيه (شيكات)", _format_kpi_amount(kpis["checks_refund_total"]), "شيكات التأمينات"),
        ("المستحق صرفه من تامينات اجتماعيه", _format_kpi_amount(kpis["amount_due_total"]), "من ملخص العقود"),
    ]
    cards = "".join(
        f'<div class="si-kpi-card">'
        f'<div class="si-kpi-label">{html.escape(lbl)}</div>'
        f'<div class="si-kpi-value">{html.escape(val)}</div>'
        f'<div class="si-kpi-sub">{html.escape(sub)}</div>'
        f"</div>"
        for lbl, val, sub in items
    )
    st.markdown(_flatten_html(f'<div class="si-kpi-grid">{cards}</div>'), unsafe_allow_html=True)


def render_social_insurance_report(conn: Optional[Client]) -> None:
    """Render the comprehensive Social Insurance Report (شهادة تامينات)."""
    _inject_social_insurance_css()

    if conn is None:
        st.error("تعذر الاتصال بقاعدة البيانات.")
        return

    try:
        raw_data = fetch_social_insurance_report_data(conn)
    except Exception as exc:
        st.error(f"تعذر تحميل بيانات التأمينات الاجتماعية: {exc}")
        return

    unfiltered = prepare_social_insurance_datasets(raw_data)

    # Filter options sourced from all social insurance rows
    all_frames = [
        f
        for f in (
            unfiltered["certificates"],
            unfiltered["contract_summary"],
            unfiltered["invoices"],
            unfiltered["checks"],
        )
        if not f.empty
    ]
    if not all_frames:
        st.info("لا توجد بيانات تأمينات اجتماعية مسجلة حالياً.")
        return

    combined_ctx = pd.concat([f[GROUP_KEYS] for f in all_frames], ignore_index=True).drop_duplicates()

    with st.container(border=True):
        c1, c2, c3, c4 = st.columns([0.9, 1.2, 1.2, 0.9], gap="small")
        with c1:
            factories = sorted(combined_ctx["اسم المصنع"].dropna().astype(str).unique().tolist())
            factory_choice = st.selectbox("المصنع", options=["الكل", *factories], key="si_factory_filter")
        with c2:
            comp_pool = (
                combined_ctx[combined_ctx["اسم المصنع"] == factory_choice]
                if factory_choice != "الكل"
                else combined_ctx
            )
            companies = sorted(comp_pool["اسم الشركة"].dropna().astype(str).unique().tolist())
            company_choice = st.selectbox("الشركة", options=["الكل", *companies], key="si_company_filter")
        with c3:
            proj_pool = comp_pool[comp_pool["اسم الشركة"] == company_choice] if company_choice != "الكل" else comp_pool
            projects = sorted(proj_pool["اسم المشروع"].dropna().astype(str).unique().tolist())
            project_choice = st.selectbox("المشروع", options=["الكل", *projects], key="si_project_filter")
        with c4:
            period_choice = st.selectbox(
                "الفترة / السنة",
                options=["الكل", "2026", "2025", "2024", "فترة مخصصة"],
                key="si_period_filter",
            )

        year_filter: Optional[int] = None
        d_from: Optional[date] = None
        d_to: Optional[date] = None
        if period_choice in ("2026", "2025", "2024"):
            year_filter = int(period_choice)
        elif period_choice == "فترة مخصصة":
            dc1, dc2 = st.columns(2, gap="small")
            with dc1:
                d_from = st.date_input("من تاريخ", value=None, format="DD/MM/YYYY", key="si_date_from")
            with dc2:
                d_to = st.date_input("إلى تاريخ", value=None, format="DD/MM/YYYY", key="si_date_to")

        sc1, sc2 = st.columns([2.4, 1.0], gap="small")
        with sc1:
            search_q = st.text_input(
                "بحث سريع (رقم الملف / اسم الشهادة / الشركة / المشروع)",
                key="si_search_input",
            )
        with sc2:
            st.markdown('<div class="desktop-spacer" style="height:26px"></div>', unsafe_allow_html=True)
            only_links = st.checkbox("شهادات برابط فقط", value=False, key="si_only_links")

    filtered = prepare_social_insurance_datasets(
        raw_data,
        factory_name=None if factory_choice == "الكل" else factory_choice,
        company_name=None if company_choice == "الكل" else company_choice,
        project_name=None if project_choice == "الكل" else project_choice,
        year_filter=year_filter,
        date_from=d_from,
        date_to=d_to,
        search_query=search_q,
        only_with_link=only_links,
    )

    company_project_df = build_company_project_expenses_df(filtered)
    company_only_df = build_company_only_expenses_df(company_project_df)
    certificates_df = build_certificates_detail_df(filtered)
    checks_df = build_social_insurance_checks_df(filtered)
    kpis = compute_social_insurance_kpis(company_project_df, certificates_df)

    excel_bytes = build_social_insurance_excel_bytes(
        company_project_df,
        company_only_df,
        certificates_df,
        checks_df=checks_df,
    )
    h1, h2 = st.columns([2.2, 1.1], gap="small")
    with h1:
        st.markdown(
            "<h2 style='text-align:right; margin:0;'>🏥 تقرير التأمينات الاجتماعية (شهادة تامينات)</h2>",
            unsafe_allow_html=True,
        )
    with h2:
        if excel_bytes:
            st.download_button(
                label="📥 تنزيل Excel (التأمينات الاجتماعية)",
                data=excel_bytes,
                file_name=SOCIAL_INSURANCE_EXCEL_FILE_NAME,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="social_insurance_excel_dl",
                use_container_width=True,
            )

    if company_project_df.empty and certificates_df.empty and checks_df.empty:
        st.info("لا توجد بيانات مطابقة للتصفية المحددة.")
        return

    _render_kpi_cards(kpis)

    # 1. مصروفات التأمينات — كل شركة وكل مشروع
    st.markdown('<h3 class="hsec">📊 مصروفات التأمينات — لكل شركة وكل مشروع</h3>', unsafe_allow_html=True)
    if company_project_df.empty:
        st.info("لا توجد بيانات مصروفات على مستوى المشاريع.")
    else:
        render_selectable_dataframe(
            company_project_df,
            key="si_company_project_tbl",
            hide_index=True,
        )

    # 2. مصروفات التأمينات — كل شركة لوحدها
    st.markdown('<h3 class="hsec">🏢 مصروفات التأمينات — لكل شركة لوحدها</h3>', unsafe_allow_html=True)
    if company_only_df.empty:
        st.info("لا توجد بيانات مجمعة للشركات.")
    else:
        render_selectable_dataframe(
            company_only_df,
            key="si_company_only_tbl",
            hide_index=True,
        )

    # 3. كل الداتا مرتبة حسب المصنع ثم الشركة ثم المشروع
    st.markdown(
        '<h3 class="hsec">📋 كل بيانات شهادات التأمينات (مرتبة حسب المصنع والشركة والمشروع)</h3>',
        unsafe_allow_html=True,
    )
    if certificates_df.empty:
        st.info("لا توجد شهادات تأمينات مطابقة.")
    else:
        cert_col_cfg = {
            "رابط شهادة تامينات": st.column_config.LinkColumn(
                label="رابط شهادة تامينات",
                display_text="🔗 فتح الشهادة",
            )
        }
        render_selectable_dataframe(
            certificates_df,
            key="si_certificates_detail_tbl",
            column_config=cert_col_cfg,
            hide_index=True,
        )

    # 4. شيكات رد التأمينات الاجتماعية وتفاصيل التدفق (إن وجدت)
    flow_df = filtered.get("financial_flow", pd.DataFrame())
    if not checks_df.empty or (flow_df is not None and not flow_df.empty):
        with st.expander("💳 تفاصيل شيكات رد التأمينات وحركات دفتر التدفق", expanded=False):
            if not checks_df.empty:
                st.markdown("**شيكات رد التأمينات الاجتماعية**")
                render_selectable_dataframe(checks_df, key="si_checks_detail_tbl", hide_index=True)
            if flow_df is not None and not flow_df.empty:
                flow_cols = [
                    c
                    for c in (
                        "اسم المصنع",
                        "اسم الشركة",
                        "اسم المشروع",
                        "التاريخ",
                        "نوع العملية",
                        "تامينات اجتماعية",
                        "قيمة الشيك",
                        "الغرض من إصدار الشيك",
                        "المستحق صرفه من تامينات اجتماعيه",
                    )
                    if c in flow_df.columns
                ]
                flow_disp = flow_df[flow_cols].sort_values(
                    [c for c in ("اسم المصنع", "اسم الشركة", "اسم المشروع", "التاريخ") if c in flow_cols],
                    na_position="last",
                )
                st.markdown("**حركات التأمينات في دفتر التدفق (v_financial_flow)**")
                render_selectable_dataframe(flow_disp, key="si_flow_detail_tbl", hide_index=True)
