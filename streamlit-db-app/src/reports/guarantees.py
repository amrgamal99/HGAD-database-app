"""Interactive Guarantees & Guarantee Checks report (خطابات ضمان و شيكات الضمان)."""

from __future__ import annotations

from datetime import date, datetime
import html
from io import BytesIO
from typing import Any, Optional
import urllib.parse

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st
from supabase import Client

from components.selectable_dataframe import render_selectable_dataframe

EXCEL_FILE_NAME = "تقرير_شامل_لكل_خطابات_الضمان.xlsx"
LETTERS_EXCEL_FILE_NAME = "تقرير_خطابات_الضمان.xlsx"
CHECKS_EXCEL_FILE_NAME = "تقرير_شيكات_الضمان.xlsx"

CLR_HEADER = "1F4E79"
CLR_PROJECT = "D6E4F0"
CLR_TOTAL = "FFF2CC"
CLR_GRAND = "FCE4D6"
CLR_ODD = "FFFFFF"
CLR_EVEN = "EBF3FB"
CLR_DONE = "F2F2F2"

BANK_ABC_GROUP = ("Bank ABC", "KFH", "Ahli United Bank")
BANK_UNITED_GROUP = ("The United Bank", "NBE")
PURPOSES_INIT_FINAL = ("تامين نهائى", "تامين ابتدائي")
ZERO_TOLERANCE = 5.0

DEFAULT_START_DATE = date(2024, 1, 1)
DEFAULT_END_DATE = date(2027, 1, 1)

VALID_GUARANTEE_TYPES = ("cash cover", "تسهيلات")
GTYPE_ABBR = {"cash cover": "Cash Cover", "تسهيلات": "تسهيلات"}

COLS_S1 = [
    "companyname",
    "اسم المشروع",
    "رقم خطاب الضمان",
    "البنك المصدر",
    "تاريخ إصدار الضمان",
    "تاريخ انتهاء الضمان",
    "قيمة خطاب الضمان الحالية",
    "الغرض من اصدار خطاب ضمان",
    "عملة خطاب الضمان",
    "رابط نسخة الضمان",
]
HEADERS_S1 = {
    "companyname": "اسم الشركة",
    "اسم المشروع": "اسم المشروع",
    "رقم خطاب الضمان": "رقم خطاب الضمان",
    "البنك المصدر": "البنك المصدر",
    "تاريخ إصدار الضمان": "تاريخ الإصدار",
    "تاريخ انتهاء الضمان": "تاريخ الانتهاء",
    "قيمة خطاب الضمان الحالية": "القيمة الحالية",
    "الغرض من اصدار خطاب ضمان": "الغرض",
    "عملة خطاب الضمان": "العملة",
    "رابط نسخة الضمان": "نسخة الضمان",
}

COLS_S2 = [
    "companyname",
    "الجهه المسند اليها",
    "رقم خطاب الضمان",
    "البنك المصدر",
    "تاريخ إصدار الضمان",
    "تاريخ انتهاء الضمان",
    "قيمة خطاب الضمان الحالية",
    "قيمه ما تم تخفيضه في خطاب ضمان",
    "المتبقي",
    "الغرض من اصدار خطاب ضمان",
    "عملة خطاب الضمان",
    "رابط نسخة الضمان",
]
HEADERS_S2 = {
    "companyname": "اسم الشركة",
    "الجهه المسند اليها": "الجهة المسند إليها",
    "رقم خطاب الضمان": "رقم الخطاب",
    "البنك المصدر": "البنك المصدر",
    "تاريخ إصدار الضمان": "تاريخ الإصدار",
    "تاريخ انتهاء الضمان": "تاريخ الانتهاء",
    "قيمة خطاب الضمان الحالية": "قيمة الخطاب",
    "قيمه ما تم تخفيضه في خطاب ضمان": "قيمة التخفيضات",
    "المتبقي": "المتبقي",
    "الغرض من اصدار خطاب ضمان": "الغرض",
    "عملة خطاب الضمان": "العملة",
    "رابط نسخة الضمان": "نسخة الضمان",
}

COLS_S3 = [
    "companyname",
    "اسم المشروع",
    "رقم خطاب الضمان",
    "البنك المصدر",
    "تاريخ إصدار الضمان",
    "قيمة خطاب الضمان الحالية",
    "الغرض من اصدار خطاب ضمان",
    "عملة خطاب الضمان",
    "رابط نسخة الضمان",
]
HEADERS_S3 = {
    "companyname": "اسم الشركة",
    "اسم المشروع": "اسم المشروع",
    "رقم خطاب الضمان": "رقم شيك ضمان",
    "البنك المصدر": "البنك المصدر",
    "تاريخ إصدار الضمان": "تاريخ الإصدار",
    "قيمة خطاب الضمان الحالية": "قيمه شيك ضمان",
    "الغرض من اصدار خطاب ضمان": "الغرض",
    "عملة خطاب الضمان": "العملة",
    "رابط نسخة الضمان": "نسخه الشيك",
}

CUSTOM_GUARANTEE_RECORDS: list[dict[str, Any]] = [
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "سيراميكا كليوباترا",
        "اسم المشروع": "سيراميكا كليوباترا",
        "رقم خطاب الضمان": "340",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2024-07-15",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 252000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1-QsUl5shtO1Y4QVyfRFo_nBnpZWGF8Gi/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "لاينر - ايمن جابر عبد الحميد",
        "اسم المشروع": "لاينر - ايمن جابر عبد الحميد",
        "رقم خطاب الضمان": "13766804 ",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2024-10-14",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 50000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1n15j3dhoP2acqeCbfpqxiRO2DH753bFU/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "سيراميكا كليوباترا",
        "اسم المشروع": "سيراميكا كليوباترا",
        "رقم خطاب الضمان": "13756806",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2024-10-29",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 410000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1iv-eMlpg91lZY8LV9vmbBbD3c2o4q0yi/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الاهلي للتنميه العقاريه",
        "اسم المشروع": "الاهلي للتنميه العقاريه",
        "رقم خطاب الضمان": "215",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2023-12-01",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 4648000,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": None,
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "جود شبيرد",
        "اسم المشروع": "جود شبيرد",
        "رقم خطاب الضمان": "291",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2024-02-01",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 566000,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": None,
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الهندسيه للعماره والديكور هاي ارت",
        "اسم المشروع": "هاي ارت",
        "رقم خطاب الضمان": "13756848",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2025-03-25",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 15000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1cUVvGIM6ieqpL-2Reyfunhsb4Uu2rwZN/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الهندسيه للعماره والديكور هاي ارت",
        "اسم المشروع": "هاي ارت",
        "رقم خطاب الضمان": "13756843",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2025-03-18",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 500000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1RRQghx1jB_FF7maiDVhnjF7x24m0HV2v/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الهندسيه للعماره والديكور هاي ارت",
        "اسم المشروع": "هاي ارت",
        "رقم خطاب الضمان": "13756844",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2025-03-18",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 385000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1Gm-apRqp7Rp4-i6U1394LF7Ucmj0hqMP/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الهندسيه للعماره والديكور هاي ارت",
        "اسم المشروع": "هاي ارت",
        "رقم خطاب الضمان": "13756936",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2025-08-13",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 616000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1rDrTGyPY-QAo3e3b-xOBEEhoHi8UNeOW/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الهندسيه للعماره والديكور هاي ارت",
        "اسم المشروع": "هاي ارت",
        "رقم خطاب الضمان": "14301078",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2026-04-10",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 57324.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1AD-cHhpXnj_vEcfjaE2ob94Np9DETMUz/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "الهندسيه للعماره والديكور هاي ارت",
        "اسم المشروع": "هاي ارت",
        "رقم خطاب الضمان": "14301079",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2026-04-10",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 1000000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/16aggOPhHDkYnft1tF_GuTvHmVGRMa-CT/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "نيووم نيو كايرو للتنميه السياحية",
        "اسم المشروع": "نيووم نيو",
        "رقم خطاب الضمان": "14301086",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2026-04-30",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 1200000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/16aggOPhHDkYnft1tF_GuTvHmVGRMa-CT/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "اكس ستيت للتنميه العمرانيه",
        "اسم المشروع": "اكس ستيت للتنميه العمرانيه",
        "رقم خطاب الضمان": "9522367",
        "البنك المصدر": "Ahli United Bank",
        "تاريخ إصدار الضمان": "2025-12-23",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 250000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1tSTtb6zxrX1OlnxgH4bRoroRKRM8cMDm/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "A squared landscape",
        "اسم المشروع": "A squared landscape",
        "رقم خطاب الضمان": "14301111",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2026-06-10",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 457314.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1CG1p8yr2457pq7gedY2Jn7qZNxthYcQ1/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "A squared landscape",
        "اسم المشروع": "A squared landscape",
        "رقم خطاب الضمان": "13757048 ",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2025-12-25",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 140000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1QU8Qii4rWxcIuhteAIDkN2rmvvwXOYAH/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "عماد مرزوق عزيز",
        "اسم المشروع": "عماد مرزوق عزيز",
        "رقم خطاب الضمان": "14301181",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2026-09-30",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 700000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1snExoy-jc8T4BQMZ5HihVzMeV1x3jtns/view?usp=drive_link",
    },
    {
        "guaranteeid": None,
        "companyid": None,
        "contractid": None,
        "companyname": "عماد مرزوق عزيز",
        "اسم المشروع": "عماد مرزوق عزيز",
        "رقم خطاب الضمان": "14301158",
        "البنك المصدر": "Bank ABC",
        "تاريخ إصدار الضمان": "2026-09-05",
        "تاريخ انتهاء الضمان": None,
        "قيمة خطاب الضمان الحالية": 140000.00,
        "قيمه ما تم تخفيضه في خطاب ضمان": None,
        "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
        "عملة خطاب الضمان": "EGP",
        "رابط نسخة الضمان": "https://drive.google.com/file/d/1QU8Qii4rWxcIuhteAIDkN2rmvvwXOYAH/view?usp=drive_link",
    },
]


def _flatten_html(raw_html: str) -> str:
    return "".join(line.strip() for line in raw_html.strip().splitlines())


def _to_date(value: Any) -> Optional[date]:
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    parsed = pd.to_datetime(value, errors="coerce")
    return None if pd.isna(parsed) else parsed.date()


# =========================================================
# Fetching, Preparation & Classification
# =========================================================
@st.cache_data(ttl=300, show_spinner=False)
def fetch_guarantees_raw(_supabase: Client) -> pd.DataFrame:
    """Fetch guarantees joined with company and contract names from Supabase."""
    if _supabase is None:
        return pd.DataFrame()

    df_guarantee = pd.DataFrame(_supabase.table("guarantee").select("*").execute().data or [])
    if df_guarantee.empty:
        return df_guarantee

    df_company = pd.DataFrame(_supabase.table("company").select("companyid, companyname").execute().data or [])
    df_contract = pd.DataFrame(_supabase.table("contract").select('contractid, "اسم المشروع"').execute().data or [])

    out = df_guarantee.copy()
    if not df_company.empty and {"companyid", "companyname"}.issubset(df_company.columns) and "companyid" in out.columns:
        out = out.merge(df_company[["companyid", "companyname"]], on="companyid", how="left")
    elif "companyname" not in out.columns:
        out["companyname"] = None

    if not df_contract.empty and {"contractid", "اسم المشروع"}.issubset(df_contract.columns) and "contractid" in out.columns:
        out = out.merge(df_contract[["contractid", "اسم المشروع"]], on="contractid", how="left")
    elif "اسم المشروع" not in out.columns:
        out["اسم المشروع"] = None

    return out


def prepare_guarantees_dataframe(
    raw_df: Optional[pd.DataFrame],
    *,
    date_from: Optional[date] = None,
    date_to: Optional[date] = None,
    include_custom_records: bool = True,
) -> pd.DataFrame:
    """Normalize columns, inject custom records, and apply date filtering."""
    base = raw_df.copy() if raw_df is not None else pd.DataFrame()
    if include_custom_records:
        custom_df = pd.DataFrame(CUSTOM_GUARANTEE_RECORDS)
        df = custom_df if base.empty else pd.concat([base, custom_df], ignore_index=True)
    else:
        df = base

    if df.empty:
        return df

    required_cols = [
        "guaranteeid",
        "companyid",
        "contractid",
        "companyname",
        "اسم المشروع",
        "الجهه المسند اليها",
        "رقم خطاب الضمان",
        "البنك المصدر",
        "تاريخ إصدار الضمان",
        "تاريخ انتهاء الضمان",
        "قيمة خطاب الضمان الحالية",
        "قيمه ما تم تخفيضه في خطاب ضمان",
        "الغرض من اصدار خطاب ضمان",
        "عملة خطاب الضمان",
        "رابط نسخة الضمان",
        "نوع الضمان",
    ]
    for col in required_cols:
        if col not in df.columns:
            df[col] = np.nan

    df["تاريخ إصدار الضمان"] = pd.to_datetime(df["تاريخ إصدار الضمان"], errors="coerce")
    df["تاريخ انتهاء الضمان"] = pd.to_datetime(df["تاريخ انتهاء الضمان"], errors="coerce")

    start_d = _to_date(date_from)
    end_d = _to_date(date_to)
    if start_d is not None:
        df = df[df["تاريخ إصدار الضمان"].dt.date >= start_d].copy()
    if end_d is not None:
        df = df[df["تاريخ إصدار الضمان"].dt.date <= end_d].copy()

    if df.empty:
        return df

    df["قيمة خطاب الضمان الحالية"] = pd.to_numeric(df["قيمة خطاب الضمان الحالية"], errors="coerce").fillna(0.0)
    df["قيمه ما تم تخفيضه في خطاب ضمان"] = pd.to_numeric(
        df["قيمه ما تم تخفيضه في خطاب ضمان"], errors="coerce"
    ).fillna(0.0)
    df["المتبقي"] = df["قيمة خطاب الضمان الحالية"] - df["قيمه ما تم تخفيضه في خطاب ضمان"]

    df["نوع الضمان"] = df["نوع الضمان"].fillna("cash cover").astype(str).str.strip()
    df.loc[~df["نوع الضمان"].isin(VALID_GUARANTEE_TYPES), "نوع الضمان"] = "cash cover"

    for col in ("البنك المصدر", "عملة خطاب الضمان", "الغرض من اصدار خطاب ضمان", "رقم خطاب الضمان"):
        df[col] = df[col].apply(lambda v: np.nan if pd.isna(v) or str(v).strip().lower() in ("", "nan", "none") else str(v).strip())

    return df.reset_index(drop=True)


def split_by_letter_remainder(
    sub_df: pd.DataFrame,
    tolerance: float = ZERO_TOLERANCE,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Split letters strictly by remaining balance (finished when |value - deductions| <= tolerance)."""
    if sub_df is None or sub_df.empty:
        return pd.DataFrame(columns=sub_df.columns if sub_df is not None else []), pd.DataFrame(
            columns=sub_df.columns if sub_df is not None else []
        )

    finished_letters: list[Any] = []
    for letter, grp in sub_df.groupby("رقم خطاب الضمان", sort=False, dropna=False):
        total_val = grp["قيمة خطاب الضمان الحالية"].sum()
        total_ded = grp["قيمه ما تم تخفيضه في خطاب ضمان"].sum()
        remainder = total_val - total_ded
        if pd.notna(letter) and abs(remainder) <= tolerance:
            finished_letters.append(letter)

    is_finished_mask = sub_df["رقم خطاب الضمان"].isin(finished_letters)
    return sub_df.loc[~is_finished_mask].copy(), sub_df.loc[is_finished_mask].copy()


def classify_guarantees(
    df: pd.DataFrame,
    currency: Optional[str] = None,
) -> dict[str, pd.DataFrame]:
    """Classify guarantees into init_final, checks, active_letters, and finished_letters."""
    empty_cols = list(df.columns) if df is not None else []
    empty_result = {
        "init_final": pd.DataFrame(columns=empty_cols),
        "checks": pd.DataFrame(columns=empty_cols),
        "active_letters": pd.DataFrame(columns=empty_cols),
        "finished_letters": pd.DataFrame(columns=empty_cols),
    }
    if df is None or df.empty:
        return empty_result

    work = df.copy()
    if currency:
        work = work[work["عملة خطاب الضمان"] == currency].copy()
    if work.empty:
        return empty_result

    purpose_series = work["الغرض من اصدار خطاب ضمان"].fillna("").astype(str).str.strip()
    is_init_final = purpose_series.isin(PURPOSES_INIT_FINAL)

    init_final_df = work.loc[is_init_final].copy()
    adv_df = work.loc[~is_init_final].copy()

    is_egp = adv_df["عملة خطاب الضمان"] == "EGP"
    is_abc_group = adv_df["البنك المصدر"].isin(BANK_ABC_GROUP)
    checks_df = adv_df.loc[is_egp & is_abc_group].copy()
    pool_df = adv_df.loc[~is_abc_group].copy()

    active_parts: list[pd.DataFrame] = []
    finished_parts: list[pd.DataFrame] = []
    if not pool_df.empty:
        for _, cur_df in pool_df.groupby("عملة خطاب الضمان", dropna=False, sort=False):
            act, fin = split_by_letter_remainder(cur_df)
            if not act.empty:
                active_parts.append(act)
            if not fin.empty:
                finished_parts.append(fin)

    active_letters_df = pd.concat(active_parts, ignore_index=True) if active_parts else pd.DataFrame(columns=empty_cols)
    finished_letters_df = (
        pd.concat(finished_parts, ignore_index=True) if finished_parts else pd.DataFrame(columns=empty_cols)
    )

    return {
        "init_final": init_final_df.reset_index(drop=True),
        "checks": checks_df.reset_index(drop=True),
        "active_letters": active_letters_df.reset_index(drop=True),
        "finished_letters": finished_letters_df.reset_index(drop=True),
    }


def build_bank_summary(active_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate active letters per issuing bank and currency with Cash Cover / تسهيلات counts."""
    cols = [
        "البنك المصدر",
        "العملة",
        "عدد الخطابات",
        "إجمالي القيمة",
        "إجمالي التخفيضات",
        "صافي المتبقي",
        "نسبة التخفيض",
        "Cash Cover",
        "تسهيلات",
        "عدد Cash Cover",
        "عدد تسهيلات",
    ]
    if active_df is None or active_df.empty:
        return pd.DataFrame(columns=cols)

    work = active_df.copy()
    work["البنك المصدر"] = work["البنك المصدر"].fillna("غير محدد")
    work["العملة"] = work["عملة خطاب الضمان"].fillna("غير محدد")

    rows: list[dict[str, Any]] = []
    for (bank, cur), grp in work.groupby(["البنك المصدر", "العملة"], sort=True):
        total_val = float(grp["قيمة خطاب الضمان الحالية"].sum())
        total_ded = float(grp["قيمه ما تم تخفيضه في خطاب ضمان"].sum())
        remaining = float(grp["المتبقي"].sum())
        pct = (total_ded / total_val * 100.0) if total_val > 0 else 0.0
        cash_grp = grp[grp["نوع الضمان"] == "cash cover"]
        fac_grp = grp[grp["نوع الضمان"] == "تسهيلات"]
        cash_cover_rem = float(cash_grp["المتبقي"].sum())
        facility_rem = float(fac_grp["المتبقي"].sum())
        cash_count = int(cash_grp["رقم خطاب الضمان"].dropna().nunique() or len(cash_grp))
        fac_count = int(fac_grp["رقم خطاب الضمان"].dropna().nunique() or len(fac_grp))
        letter_count = int(grp["رقم خطاب الضمان"].dropna().nunique() or len(grp))
        rows.append(
            {
                "البنك المصدر": bank,
                "العملة": cur,
                "عدد الخطابات": letter_count,
                "إجمالي القيمة": total_val,
                "إجمالي التخفيضات": total_ded,
                "صافي المتبقي": remaining,
                "نسبة التخفيض": pct,
                "Cash Cover": cash_cover_rem,
                "تسهيلات": facility_rem,
                "عدد Cash Cover": cash_count,
                "عدد تسهيلات": fac_count,
            }
        )

    out = pd.DataFrame(rows, columns=cols)
    return out.sort_values("صافي المتبقي", ascending=False).reset_index(drop=True)


def build_currency_type_summary(classified: dict[str, pd.DataFrame]) -> list[dict[str, Any]]:
    """Build per-currency (EGP, USD, ...) rollups comparing Cash Cover vs تسهيلات without mixing currencies."""
    active_df = classified.get("active_letters", pd.DataFrame())
    init_df = classified.get("init_final", pd.DataFrame())
    finished_df = classified.get("finished_letters", pd.DataFrame())

    present: set[str] = set()
    for frame in (active_df, init_df, finished_df):
        if frame is not None and not frame.empty and "عملة خطاب الضمان" in frame.columns:
            for c in frame["عملة خطاب الضمان"].dropna().unique():
                s = str(c).strip()
                if s:
                    present.add(s)

    order_priority = {"EGP": 0, "USD": 1}
    ordered_currencies = sorted(present, key=lambda c: (order_priority.get(c, 99), c))

    summaries: list[dict[str, Any]] = []
    for cur in ordered_currencies:
        act = active_df[active_df["عملة خطاب الضمان"] == cur] if not active_df.empty else pd.DataFrame()
        ini = init_df[init_df["عملة خطاب الضمان"] == cur] if not init_df.empty else pd.DataFrame()
        fin = finished_df[finished_df["عملة خطاب الضمان"] == cur] if not finished_df.empty else pd.DataFrame()

        active_val = float(act["قيمة خطاب الضمان الحالية"].sum()) if not act.empty else 0.0
        active_ded = float(act["قيمه ما تم تخفيضه في خطاب ضمان"].sum()) if not act.empty else 0.0
        active_rem = float(act["المتبقي"].sum()) if not act.empty else 0.0
        ded_pct = (active_ded / active_val * 100.0) if active_val > 0 else 0.0
        active_count = int(act["رقم خطاب الضمان"].dropna().nunique() or len(act)) if not act.empty else 0

        cash_grp = act[act["نوع الضمان"] == "cash cover"] if not act.empty else pd.DataFrame()
        fac_grp = act[act["نوع الضمان"] == "تسهيلات"] if not act.empty else pd.DataFrame()
        cash_rem = float(cash_grp["المتبقي"].sum()) if not cash_grp.empty else 0.0
        fac_rem = float(fac_grp["المتبقي"].sum()) if not fac_grp.empty else 0.0
        cash_cnt = int(cash_grp["رقم خطاب الضمان"].dropna().nunique() or len(cash_grp)) if not cash_grp.empty else 0
        fac_cnt = int(fac_grp["رقم خطاب الضمان"].dropna().nunique() or len(fac_grp)) if not fac_grp.empty else 0

        init_total = float(ini["قيمة خطاب الضمان الحالية"].sum()) if not ini.empty else 0.0
        init_count = len(ini)
        finished_count = int(fin["رقم خطاب الضمان"].dropna().nunique() or len(fin)) if not fin.empty else 0

        summaries.append(
            {
                "currency": cur,
                "active_count": active_count,
                "active_value": active_val,
                "active_deduction": active_ded,
                "active_remaining": active_rem,
                "deduction_pct": ded_pct,
                "cash_cover_remaining": cash_rem,
                "cash_cover_count": cash_cnt,
                "facilities_remaining": fac_rem,
                "facilities_count": fac_cnt,
                "init_final_total": init_total,
                "init_final_count": init_count,
                "finished_count": finished_count,
            }
        )
    return summaries


def build_expiry_alerts(
    df: pd.DataFrame,
    *,
    reference_date: Optional[date] = None,
) -> pd.DataFrame:
    """Identify active guarantees that are expired or expiring within 90 days."""
    cols = [
        "الحالة",
        "الأيام المتبقية",
        "اسم الشركة",
        "اسم المشروع",
        "رقم الخطاب",
        "البنك المصدر",
        "تاريخ الانتهاء",
        "المتبقي",
        "العملة",
    ]
    if df is None or df.empty:
        return pd.DataFrame(columns=cols)

    ref_d = reference_date or date.today()
    classified = classify_guarantees(df, currency=None)
    active_pool = pd.concat(
        [classified["init_final"], classified["active_letters"]],
        ignore_index=True,
    )
    if active_pool.empty:
        return pd.DataFrame(columns=cols)

    valid = active_pool[active_pool["تاريخ انتهاء الضمان"].notna()].copy()
    if valid.empty:
        return pd.DataFrame(columns=cols)

    valid["_exp_date"] = pd.to_datetime(valid["تاريخ انتهاء الضمان"], errors="coerce").dt.date
    valid = valid[valid["_exp_date"].notna()].copy()
    valid["الأيام المتبقية"] = valid["_exp_date"].map(lambda d: (d - ref_d).days)
    alerts = valid[valid["الأيام المتبقية"] <= 90].copy()
    if alerts.empty:
        return pd.DataFrame(columns=cols)

    def _status_label(days: int) -> str:
        if days < 0:
            return "منتهي الصلاحية"
        if days <= 30:
            return "عاجل (خلال 30 يوم)"
        return "قريب الانتهاء (31-90 يوم)"

    alerts["الحالة"] = alerts["الأيام المتبقية"].map(_status_label)
    alerts["اسم الشركة"] = alerts["companyname"].fillna("-")
    alerts["اسم المشروع"] = alerts["اسم المشروع"].fillna(alerts["companyname"]).fillna("-")
    alerts["رقم الخطاب"] = alerts["رقم خطاب الضمان"].fillna("-")
    alerts["البنك المصدر"] = alerts["البنك المصدر"].fillna("-")
    alerts["تاريخ الانتهاء"] = alerts["_exp_date"].map(lambda d: d.isoformat())
    alerts["العملة"] = alerts["عملة خطاب الضمان"].fillna("-")

    return alerts[cols].sort_values("الأيام المتبقية", ascending=True).reset_index(drop=True)


def update_guarantee_type(supabase: Client, guaranteeid: int, new_type: str):
    """Update نوع الضمان for a single guarantee row (must be 'cash cover' or 'تسهيلات')."""
    if new_type not in VALID_GUARANTEE_TYPES:
        raise ValueError("نوع الضمان يجب أن يكون 'cash cover' أو 'تسهيلات'")
    resp = (
        supabase.table("guarantee")
        .update({"نوع الضمان": new_type})
        .eq("guaranteeid", guaranteeid)
        .execute()
    )
    fetch_guarantees_raw.clear()
    return resp


# =========================================================
# Excel Export Builders (Multi-Sheet RTL Workbook)
# =========================================================
def _fill(hex_color: str) -> PatternFill:
    return PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")


def _border(style: str = "thin") -> Border:
    side = Side(style=style, color="B7B7B7" if style == "thin" else "808080")
    return Border(left=side, right=side, top=side, bottom=side)


def _align(horizontal: str = "center") -> Alignment:
    return Alignment(horizontal=horizontal, vertical="center", wrap_text=True)


def fully_decode_url(raw: str) -> str:
    """Decode percent-encoded links while preserving http/https forward slashes."""
    if not raw:
        return ""
    s = str(raw).strip()
    for _ in range(10):
        decoded = urllib.parse.unquote(s, encoding="utf-8", errors="replace")
        if decoded == s:
            break
        s = decoded
    lower = s.lower()
    if lower.startswith(("http://", "https://")):
        return s.strip('"').strip("'").strip()
    if lower.startswith("file:///"):
        s = s[8:]
    elif lower.startswith("file://"):
        s = s[7:]
    s = s.replace("/", "\\")
    if "#" in s:
        s = s.split("#")[0]
    return s.strip('"').strip("'").strip()


def make_hyperlink_cell(cell, raw_val) -> None:
    val_str = str(raw_val).strip() if pd.notna(raw_val) else ""
    if val_str.lower() in ("", "none", "nan", "-", "null"):
        cell.value, cell.font, cell.alignment = "-", Font(color="A0A0A0"), _align()
        return
    clean = fully_decode_url(val_str)
    if not clean:
        cell.value, cell.font, cell.alignment = "-", Font(color="A0A0A0"), _align()
        return
    if len(clean) <= 255 and '"' not in clean:
        cell.value = f'=HYPERLINK("{clean}", "افتح")'
        cell.font = Font(color="0563C1", underline="single", bold=True, size=10)
        cell.alignment = _align()
    else:
        cell.value = clean
        cell.font = Font(color="404040", italic=True, size=9)
        cell.alignment = _align("right")


def safe_sheet_title(base_title: str, used_titles: set[str]) -> str:
    for ch in r'\/?*[]:':
        base_title = base_title.replace(ch, "-")
    base_title = base_title.strip() or "Sheet"
    title = base_title[:31]
    n = 1
    while title in used_titles:
        suffix = f"~{n}"
        title = base_title[: 31 - len(suffix)] + suffix
        n += 1
    used_titles.add(title)
    return title


def build_smart_title(prefix_parts: list[str], bank: Any, used_titles: set[str]) -> str:
    """Build an Excel-safe sheet title that preserves the full bank name."""
    bank_str = str(bank).strip() if pd.notna(bank) else "غير محدد"
    parts = [str(p).strip() for p in prefix_parts if p]
    base = "-".join([bank_str] + parts)
    for ch in r'\/?*[]:':
        base = base.replace(ch, "-")

    if len(base) <= 31:
        title = base
    else:
        other = "-".join(parts)
        for ch in r'\/?*[]:':
            other = other.replace(ch, "-")
        room = 31 - len(bank_str) - 1
        if room > 3:
            title = f"{bank_str}-{other[:room]}"
        else:
            title = base[:31]

    final = title
    n = 1
    while final in used_titles:
        suffix = f"~{n}"
        final = title[: 31 - len(suffix)] + suffix
        n += 1
    used_titles.add(final)
    return final


def write_cell(ws, row_idx: int, col_idx: int, col_name: str, val: Any, fill_clr: str) -> None:
    cell = ws.cell(row_idx, col_idx)
    cell.fill = _fill(fill_clr)
    cell.border = _border()
    if col_name == "رابط نسخة الضمان":
        make_hyperlink_cell(cell, val)
    elif col_name in ("تاريخ إصدار الضمان", "تاريخ انتهاء الضمان"):
        if pd.notna(val):
            cell.value = val.date() if hasattr(val, "date") else val
            cell.number_format = "YYYY-MM-DD"
        else:
            cell.value = "-"
        cell.alignment = _align()
    elif col_name in ("قيمة خطاب الضمان الحالية", "قيمه ما تم تخفيضه في خطاب ضمان"):
        cell.value = float(val) if pd.notna(val) else 0.0
        cell.number_format = '#,##0.00;-#,##0.00;"-"'
        cell.alignment = _align()
    elif col_name == "المتبقي":
        cell.value = val
        cell.number_format = '#,##0.00;-#,##0.00;"-"'
        cell.alignment = _align()
    else:
        cell.value = str(val) if pd.notna(val) and str(val) not in ("", "nan") else "-"
        cell.alignment = _align("right" if col_idx <= 2 else "center")


def build_init_final_sheet(wb: Workbook, title: str, hdr_text: str, df_sh: pd.DataFrame) -> bool:
    if df_sh.empty:
        return False
    ws = wb.create_sheet(title=title)
    ws.sheet_view.rightToLeft = True
    cols, hdr_map, ncols = COLS_S1, HEADERS_S1, len(COLS_S1)
    for ci, col in enumerate(cols, 1):
        c = ws.cell(1, ci, hdr_map[col])
        c.font, c.fill, c.alignment, c.border = (
            Font(bold=True, size=10, color="FFFFFF"),
            _fill(CLR_HEADER),
            _align(),
            _border(),
        )
    ws.row_dimensions[1].height = 25
    cur = 2
    df_sh = df_sh.sort_values(["اسم المشروع", "رقم خطاب الضمان"], na_position="last")
    projects = df_sh["اسم المشروع"].fillna("بدون مشروع").unique()
    i_val = cols.index("قيمة خطاب الضمان الحالية") + 1
    proj_tots: list[str] = []
    for proj in projects:
        grp = df_sh[df_sh["اسم المشروع"].fillna("بدون مشروع") == proj]
        ws.merge_cells(f"A{cur}:{get_column_letter(ncols)}{cur}")
        pc = ws.cell(cur, 1, f"المشروع: {proj}")
        pc.font, pc.fill, pc.border, pc.alignment = (
            Font(bold=True, size=10, color="1F4E79"),
            _fill(CLR_PROJECT),
            _border(),
            _align("right"),
        )
        cur += 1
        sr = cur
        for ri, (_, row) in enumerate(grp.iterrows()):
            fc = CLR_ODD if ri % 2 == 0 else CLR_EVEN
            for ci, col in enumerate(cols, 1):
                write_cell(ws, cur, ci, col, row.get(col), fc)
            cur += 1
        er = cur - 1
        ws.merge_cells(f"A{cur}:{get_column_letter(i_val - 1)}{cur}")
        lc = ws.cell(cur, 1, f"إجمالي مشروع: {proj}")
        lc.font, lc.fill, lc.alignment, lc.border = (
            Font(bold=True, size=9),
            _fill(CLR_TOTAL),
            _align("right"),
            _border(),
        )
        for ci in range(i_val, ncols + 1):
            cc = ws.cell(cur, ci)
            cc.fill, cc.border = _fill(CLR_TOTAL), _border()
            if ci == i_val:
                cc.value = f"=SUM({get_column_letter(i_val)}{sr}:{get_column_letter(i_val)}{er})"
                cc.number_format = "#,##0.00"
                cc.font = Font(bold=True)
                proj_tots.append(f"{get_column_letter(i_val)}{cur}")
        cur += 1

    ws.merge_cells(f"A{cur}:{get_column_letter(i_val - 1)}{cur}")
    gc = ws.cell(cur, 1, "اجمالي كل مشاريع")
    gc.font, gc.fill, gc.alignment, gc.border = (
        Font(bold=True, size=10),
        _fill(CLR_GRAND),
        _align("right"),
        _border("medium"),
    )
    for ci in range(i_val, ncols + 1):
        gg = ws.cell(cur, ci)
        gg.fill, gg.border = _fill(CLR_GRAND), _border("medium")
        if ci == i_val:
            gg.value = f"=SUM({','.join(proj_tots)})" if proj_tots else 0.0
            gg.number_format = "#,##0.00"
            gg.font = Font(bold=True, size=10)
    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 5, 17)
    return True


def build_adv_deduct_sheet(
    wb: Workbook,
    title: str,
    hdr_text: str,
    df_sh: pd.DataFrame,
    *,
    is_finished: bool = False,
) -> bool:
    if df_sh.empty:
        return False
    ws = wb.create_sheet(title=title)
    ws.sheet_view.rightToLeft = True
    cols, hdr_map, ncols = COLS_S2, HEADERS_S2, len(COLS_S2)
    for ci, col in enumerate(cols, 1):
        c = ws.cell(1, ci, hdr_map[col])
        c.font = Font(bold=True, size=10, color="FFFFFF")
        c.fill = _fill(CLR_HEADER if not is_finished else "6B6B6B")
        c.alignment = _align()
        c.border = _border()
    ws.row_dimensions[1].height = 25

    cur = 2
    letters = df_sh["رقم خطاب الضمان"].dropna().unique()
    i_val = cols.index("قيمة خطاب الضمان الحالية") + 1
    i_red = cols.index("قيمه ما تم تخفيضه في خطاب ضمان") + 1
    i_rem = cols.index("المتبقي") + 1
    gt_val, gt_red, gt_rem = [], [], []

    for letter in letters:
        grp = df_sh[df_sh["رقم خطاب الضمان"] == letter]

        ws.merge_cells(f"A{cur}:{get_column_letter(ncols)}{cur}")
        lc = ws.cell(cur, 1, f"رقم خطاب الضمان: {letter}")
        lc.font = Font(bold=True, size=10, color="1F4E79")
        lc.fill = _fill(CLR_PROJECT)
        lc.border = _border()
        lc.alignment = _align("right")
        cur += 1

        sr = cur
        for ri, (_, row) in enumerate(grp.iterrows()):
            fc = CLR_DONE if is_finished else (CLR_ODD if ri % 2 == 0 else CLR_EVEN)
            for ci, col in enumerate(cols, 1):
                if col == "المتبقي":
                    fml = f"={get_column_letter(i_val)}{cur}-{get_column_letter(i_red)}{cur}"
                    write_cell(ws, cur, ci, col, fml, fc)
                elif col == "الجهه المسند اليها":
                    pv = row.get("اسم المشروع")
                    pv = pv if pd.notna(pv) else row.get("companyname", "-")
                    write_cell(ws, cur, ci, col, pv, fc)
                else:
                    write_cell(ws, cur, ci, col, row.get(col), fc)
            cur += 1
        er = cur - 1

        ws.merge_cells(f"A{cur}:{get_column_letter(i_val - 1)}{cur}")
        sc = ws.cell(cur, 1, f"إجمالي الخطاب: {letter}")
        sc.font, sc.fill, sc.alignment, sc.border = (
            Font(bold=True, size=9),
            _fill(CLR_TOTAL),
            _align("right"),
            _border(),
        )
        for ci in range(i_val, ncols + 1):
            cc = ws.cell(cur, ci)
            cc.fill, cc.border = _fill(CLR_TOTAL), _border()
            if ci == i_val:
                cc.value = f"=SUM({get_column_letter(i_val)}{sr}:{get_column_letter(i_val)}{er})"
                cc.number_format, cc.font = "#,##0.00", Font(bold=True)
                gt_val.append(f"{get_column_letter(i_val)}{cur}")
            elif ci == i_red:
                cc.value = f"=SUM({get_column_letter(i_red)}{sr}:{get_column_letter(i_red)}{er})"
                cc.number_format, cc.font = "#,##0.00", Font(bold=True)
                gt_red.append(f"{get_column_letter(i_red)}{cur}")
            elif ci == i_rem:
                cc.value = f"=SUM({get_column_letter(i_rem)}{sr}:{get_column_letter(i_rem)}{er})"
                cc.number_format, cc.font = "#,##0.00", Font(bold=True)
                gt_rem.append(f"{get_column_letter(i_rem)}{cur}")
        cur += 1

    ws.merge_cells(f"A{cur}:{get_column_letter(i_val - 1)}{cur}")
    label = "إجمالي الخطابات المنتهية" if is_finished else "الإجمالي الكلي"
    gc = ws.cell(cur, 1, label)
    gc.font = Font(bold=True, size=10)
    gc.fill = _fill(CLR_GRAND)
    gc.alignment = _align("right")
    gc.border = _border("medium")
    for ci in range(i_val, ncols + 1):
        gg = ws.cell(cur, ci)
        gg.fill, gg.border, gg.font = _fill(CLR_GRAND), _border("medium"), Font(bold=True, size=10)
        if ci == i_val:
            gg.value = f"=SUM({','.join(gt_val)})" if gt_val else 0.0
            gg.number_format = "#,##0.00"
        elif ci == i_red:
            gg.value = f"=SUM({','.join(gt_red)})" if gt_red else 0.0
            gg.number_format = "#,##0.00"
        elif ci == i_rem:
            gg.value = f"=SUM({','.join(gt_rem)})" if gt_rem else 0.0
            gg.number_format = "#,##0.00"

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 5, 17)
    return True


def build_raw_checks_sheet(wb: Workbook, title: str, df_sh: pd.DataFrame) -> bool:
    if df_sh.empty:
        return False

    ws = wb.create_sheet(title=title)
    ws.sheet_view.rightToLeft = True
    cols, hdr_map = COLS_S3, HEADERS_S3

    for ci, col in enumerate(cols, 1):
        c = ws.cell(1, ci, hdr_map[col])
        c.font = Font(bold=True, size=10, color="FFFFFF")
        c.fill = _fill(CLR_HEADER)
        c.alignment = _align()
        c.border = _border()
    ws.row_dimensions[1].height = 25

    df_sorted = df_sh.sort_values(["companyname", "تاريخ إصدار الضمان"], na_position="last").reset_index(drop=True)
    amt_col_name = "قيمة خطاب الضمان الحالية"
    date_col_name = "تاريخ إصدار الضمان"

    amt_ci = None
    year_cell_ranges: dict[int, list[str]] = {2024: [], 2025: [], 2026: []}
    all_data_cells: list[str] = []

    cur = 2
    for ri, (_, row) in enumerate(df_sorted.iterrows()):
        fc = CLR_ODD if ri % 2 == 0 else CLR_EVEN
        for ci, col in enumerate(cols, 1):
            if col == amt_col_name:
                amt_ci = ci
            if col == "اسم المشروع":
                pv = row.get("الجهه المسند اليها")
                if pd.isna(pv) or str(pv).strip() in ("", "nan", "None"):
                    pv = row.get("اسم المشروع")
                if pd.isna(pv) or str(pv).strip() in ("", "nan", "None"):
                    pv = row.get("companyname", "-")
                write_cell(ws, cur, ci, col, pv, fc)
            else:
                write_cell(ws, cur, ci, col, row.get(col), fc)

        if amt_ci is not None:
            cell_coord = f"{get_column_letter(amt_ci)}{cur}"
            all_data_cells.append(cell_coord)
            raw_date = row.get(date_col_name)
            if pd.notna(raw_date):
                try:
                    yr = raw_date.year if isinstance(raw_date, (datetime, pd.Timestamp)) else pd.to_datetime(raw_date).year
                except Exception:
                    yr = None
                if yr in year_cell_ranges:
                    year_cell_ranges[yr].append(cell_coord)
        cur += 1

    if amt_ci is not None:
        cur += 1
        for year in (2024, 2025, 2026):
            ws.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=amt_ci - 1)
            lbl_cell = ws.cell(cur, 1, f"إجمالي عام {year}")
            lbl_cell.font = Font(bold=True, size=10)
            lbl_cell.alignment = _align("right")
            for ci in range(1, amt_ci):
                ws.cell(cur, ci).fill = _fill(CLR_TOTAL)
                ws.cell(cur, ci).border = _border()
            val_cell = ws.cell(cur, amt_ci)
            val_cell.fill = _fill(CLR_TOTAL)
            val_cell.border = _border()
            val_cell.font = Font(bold=True, size=10)
            val_cell.number_format = "#,##0.00"
            cells_list = year_cell_ranges[year]
            val_cell.value = f"=SUM({','.join(cells_list)})" if cells_list else 0.0
            cur += 1

        ws.merge_cells(start_row=cur, start_column=1, end_row=cur, end_column=amt_ci - 1)
        gt_label = ws.cell(cur, 1, "الإجمالي الكلي (Total)")
        gt_label.font = Font(bold=True, size=11)
        gt_label.alignment = _align("right")
        for ci in range(1, amt_ci):
            ws.cell(cur, ci).fill = _fill(CLR_GRAND)
            ws.cell(cur, ci).border = _border("medium")
        gt_val_cell = ws.cell(cur, amt_ci)
        gt_val_cell.fill = _fill(CLR_GRAND)
        gt_val_cell.border = _border("medium")
        gt_val_cell.font = Font(bold=True, size=11)
        gt_val_cell.number_format = "#,##0.00"
        gt_val_cell.value = f"=SUM({all_data_cells[0]}:{all_data_cells[-1]})" if all_data_cells else 0.0

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 5, 17)

    return True


def _add_init_final_sheets(wb: Workbook, df: pd.DataFrame, used_titles: set[str]) -> None:
    for currency in ("EGP", "USD"):
        df_cur = df[df["عملة خطاب الضمان"] == currency].copy()
        df_sh_cur = df_cur[
            df_cur["الغرض من اصدار خطاب ضمان"].fillna("").astype(str).str.strip().isin(PURPOSES_INIT_FINAL)
        ].copy()
        if df_sh_cur.empty:
            continue
        for bank in df_sh_cur["البنك المصدر"].fillna("غير محدد").unique():
            df_bank = df_sh_cur[df_sh_cur["البنك المصدر"].fillna("غير محدد") == bank]
            title = build_smart_title(["تأمين", currency], bank, used_titles)
            build_init_final_sheet(
                wb,
                title=title,
                hdr_text=f"تقرير خطابات الضمان (تأمين ابتدائي ونهائي) - {bank} - {currency}",
                df_sh=df_bank,
            )


def _add_checks_sheet(wb: Workbook, df: pd.DataFrame, used_titles: set[str]) -> None:
    df_adv = df[
        (df["عملة خطاب الضمان"] == "EGP")
        & (~df["الغرض من اصدار خطاب ضمان"].fillna("").astype(str).str.strip().isin(PURPOSES_INIT_FINAL))
    ].copy()
    df_abc_group = df_adv[df_adv["البنك المصدر"].isin(BANK_ABC_GROUP)].copy()
    chk_title = safe_sheet_title("EGP شيكات ضمان", used_titles)
    if not build_raw_checks_sheet(wb, title=chk_title, df_sh=df_abc_group):
        used_titles.discard(chk_title)


def _add_letter_sheets(wb: Workbook, df: pd.DataFrame, used_titles: set[str]) -> None:
    for currency in ("EGP", "USD"):
        df_adv = df[
            (df["عملة خطاب الضمان"] == currency)
            & (~df["الغرض من اصدار خطاب ضمان"].fillna("").astype(str).str.strip().isin(PURPOSES_INIT_FINAL))
        ].copy()
        df_pool = df_adv[~df_adv["البنك المصدر"].isin(BANK_ABC_GROUP)].copy()
        if df_pool.empty:
            continue

        df_active, df_finished = split_by_letter_remainder(df_pool)
        fin_title = safe_sheet_title(f"{currency} خطابات ضمان - منتهيه", used_titles)
        if not build_adv_deduct_sheet(
            wb,
            title=fin_title,
            hdr_text=f"بيان خطابات الضمان المنتهية - {currency}",
            df_sh=df_finished,
            is_finished=True,
        ):
            used_titles.discard(fin_title)

        if not df_active.empty:
            combos = df_active[["نوع الضمان", "البنك المصدر"]].drop_duplicates().values.tolist()
            for gtype, bank in combos:
                bank_disp = bank if pd.notna(bank) else "غير محدد"
                df_combo = df_active[
                    (df_active["نوع الضمان"] == gtype)
                    & (df_active["البنك المصدر"].fillna("غير محدد") == bank_disp)
                ].copy()
                gtype_label = GTYPE_ABBR.get(gtype, gtype)
                title = build_smart_title([currency, gtype_label], bank_disp, used_titles)
                build_adv_deduct_sheet(
                    wb,
                    title=title,
                    hdr_text=f"بيان خطابات الضمان - {currency} - {gtype} - {bank_disp}",
                    df_sh=df_combo,
                    is_finished=False,
                )


def _workbook_to_bytes(wb: Workbook) -> bytes:
    if not wb.sheetnames:
        return b""
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_guarantee_letters_excel_bytes(df: pd.DataFrame) -> bytes:
    """Build multi-sheet RTL workbook containing only Guarantee Letters (active, finished, init/final)."""
    if df is None or df.empty:
        return b""
    wb = Workbook()
    wb.remove(wb.active)
    used_titles: set[str] = set()
    _add_init_final_sheets(wb, df, used_titles)
    _add_letter_sheets(wb, df, used_titles)
    return _workbook_to_bytes(wb)


def build_guarantee_checks_excel_bytes(df: pd.DataFrame) -> bytes:
    """Build RTL workbook containing only EGP شيكات ضمان."""
    if df is None or df.empty:
        return b""
    wb = Workbook()
    wb.remove(wb.active)
    used_titles: set[str] = set()
    _add_checks_sheet(wb, df, used_titles)
    return _workbook_to_bytes(wb)


def build_guarantees_excel_bytes(df: pd.DataFrame) -> bytes:
    """Build the combined multi-sheet RTL guarantees workbook in memory and return .xlsx bytes."""
    if df is None or df.empty:
        return b""

    wb = Workbook()
    wb.remove(wb.active)
    used_titles: set[str] = set()
    _add_init_final_sheets(wb, df, used_titles)
    _add_checks_sheet(wb, df, used_titles)
    _add_letter_sheets(wb, df, used_titles)
    return _workbook_to_bytes(wb)


def build_letter_summary_dataframe(letters_df: pd.DataFrame) -> pd.DataFrame:
    """Roll up multi-row guarantee letters into one clean summary row per letter (without date clutter)."""
    cols = [
        "اسم الشركة",
        "اسم المشروع",
        "رقم الخطاب",
        "البنك المصدر",
        "نوع الضمان",
        "قيمة الخطاب",
        "قيمة التخفيضات",
        "المتبقي",
        "نسبة التخفيض %",
        "عدد الحركات",
        "العملة",
        "نسخة الضمان",
    ]
    if letters_df is None or letters_df.empty:
        return pd.DataFrame(columns=cols)

    work = letters_df.copy()
    work["_letter_key"] = work["رقم خطاب الضمان"].fillna("بدون رقم").astype(str)
    work["_cur_key"] = work["عملة خطاب الضمان"].fillna("-").astype(str)

    def _first_valid_str(series: pd.Series, fallback: str = "-") -> str:
        for val in series:
            if pd.notna(val) and str(val).strip() not in ("", "nan", "None", "-"):
                return str(val).strip()
        return fallback

    def _first_valid_url(series: pd.Series) -> Optional[str]:
        for val in series:
            if pd.notna(val):
                s = str(val).strip()
                if s.lower().startswith(("http://", "https://")):
                    return s
        return None

    rows: list[dict[str, Any]] = []
    for (letter_no, cur), grp in work.groupby(["_letter_key", "_cur_key"], sort=False):
        company = _first_valid_str(grp["companyname"])
        project = _first_valid_str(grp["اسم المشروع"], fallback="")
        if not project:
            project = _first_valid_str(grp["الجهه المسند اليها"], fallback=company)
        bank = _first_valid_str(grp["البنك المصدر"])
        raw_gtype = _first_valid_str(grp["نوع الضمان"], fallback="cash cover")
        gtype_label = GTYPE_ABBR.get(raw_gtype, raw_gtype)

        total_val = float(grp["قيمة خطاب الضمان الحالية"].sum())
        total_ded = float(grp["قيمه ما تم تخفيضه في خطاب ضمان"].sum())
        remaining = total_val - total_ded
        pct = round((total_ded / total_val * 100.0), 1) if total_val > 0 else 0.0

        rows.append(
            {
                "اسم الشركة": company,
                "اسم المشروع": project,
                "رقم الخطاب": letter_no,
                "البنك المصدر": bank,
                "نوع الضمان": gtype_label,
                "قيمة الخطاب": total_val,
                "قيمة التخفيضات": total_ded,
                "المتبقي": remaining,
                "نسبة التخفيض %": pct,
                "عدد الحركات": len(grp),
                "العملة": cur,
                "نسخة الضمان": _first_valid_url(grp["رابط نسخة الضمان"]),
            }
        )

    out = pd.DataFrame(rows, columns=cols)
    return out.sort_values("المتبقي", ascending=False).reset_index(drop=True)


def build_checks_bank_summary(checks_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate guarantee checks per issuing bank with counts and share percentages."""
    cols = ["البنك المصدر", "عدد الشيكات", "الإجمالي", "النسبة %"]
    if checks_df is None or checks_df.empty:
        return pd.DataFrame(columns=cols)

    work = checks_df.copy()
    work["البنك المصدر"] = work["البنك المصدر"].fillna("غير محدد")
    grand_total = float(work["قيمة خطاب الضمان الحالية"].sum())

    rows: list[dict[str, Any]] = []
    for bank, grp in work.groupby("البنك المصدر", sort=True):
        bank_total = float(grp["قيمة خطاب الضمان الحالية"].sum())
        pct = (bank_total / grand_total * 100.0) if grand_total > 0 else 0.0
        rows.append(
            {
                "البنك المصدر": bank,
                "عدد الشيكات": len(grp),
                "الإجمالي": bank_total,
                "النسبة %": pct,
            }
        )

    return pd.DataFrame(rows, columns=cols).sort_values("الإجمالي", ascending=False).reset_index(drop=True)


# =========================================================
# UI Rendering Helpers
# =========================================================
def _inject_guarantees_css() -> None:
    st.markdown(
        _flatten_html(
            """
            <style>
            .gr-kpi-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
                gap: 12px;
                margin: 10px 0 16px 0;
                direction: rtl;
            }
            .gr-kpi-card {
                background: linear-gradient(145deg, #0f1a2e 0%, #0b1220 100%);
                border: 1px solid rgba(59, 130, 246, 0.25);
                border-radius: 14px;
                padding: 13px 15px;
                text-align: right;
                box-shadow: 0 6px 18px rgba(2, 6, 23, 0.28);
            }
            .gr-kpi-card.is-primary {
                background: linear-gradient(135deg, rgba(30, 58, 138, 0.72), rgba(37, 99, 235, 0.32));
                border-color: rgba(96, 165, 250, 0.6);
            }
            .gr-kpi-label {
                color: #93c5fd;
                font-size: 12.5px;
                font-weight: 700;
                margin-bottom: 5px;
            }
            .gr-kpi-value {
                color: #f8fafc;
                font-size: clamp(19px, 2.3vw, 24px);
                font-weight: 900;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                unicode-bidi: isolate;
                text-align: left;
                overflow-wrap: anywhere;
            }
            .gr-kpi-sub {
                color: #cbd5e1;
                font-size: 11.5px;
                font-weight: 600;
                margin-top: 4px;
            }
            .gr-bank-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(min(100%, 290px), 1fr));
                gap: 12px;
                margin: 8px 0 14px 0;
                direction: rtl;
            }
            .gr-bank-card {
                background: linear-gradient(160deg, #101b33 0%, #0b1220 100%);
                border: 1px solid rgba(59, 130, 246, 0.28);
                border-radius: 14px;
                padding: 14px 16px;
                text-align: right;
            }
            .gr-bank-top {
                display: flex;
                justify-content: space-between;
                align-items: center;
                gap: 8px;
                margin-bottom: 10px;
            }
            .gr-bank-name {
                color: #eff6ff;
                font-size: 15.5px;
                font-weight: 800;
            }
            .gr-pill {
                background: rgba(37, 99, 235, 0.25);
                border: 1px solid rgba(96, 165, 250, 0.4);
                color: #dbeafe;
                border-radius: 999px;
                padding: 2px 10px;
                font-size: 11.5px;
                font-weight: 700;
                white-space: nowrap;
            }
            .gr-bank-rem {
                color: #f8fafc;
                font-size: 21px;
                font-weight: 900;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                unicode-bidi: isolate;
                text-align: left;
                margin-bottom: 8px;
            }
            .gr-progress-track {
                width: 100%;
                height: 8px;
                background: rgba(148, 163, 184, 0.16);
                border-radius: 999px;
                overflow: hidden;
                margin-bottom: 8px;
            }
            .gr-progress-fill {
                height: 100%;
                background: linear-gradient(90deg, #1d4ed8, #60a5fa);
                border-radius: 999px;
            }
            .gr-bank-meta {
                display: flex;
                justify-content: space-between;
                flex-wrap: wrap;
                gap: 6px;
                color: #9fb2d9;
                font-size: 12px;
                font-weight: 600;
            }
            .gr-alert-banner {
                border-radius: 12px;
                padding: 10px 14px;
                margin: 8px 0 10px 0;
                border: 1px solid rgba(245, 158, 11, 0.45);
                background: rgba(245, 158, 11, 0.12);
                color: #fef3c7;
                font-size: 13px;
                font-weight: 700;
                direction: rtl;
                text-align: right;
            }
            .gr-alert-banner.is-ok {
                border-color: rgba(59, 130, 246, 0.35);
                background: rgba(30, 58, 138, 0.22);
                color: #dbeafe;
            }
            .gr-split-bar {
                display: flex;
                height: 10px;
                border-radius: 999px;
                overflow: hidden;
                background: rgba(148, 163, 184, 0.15);
                margin: 8px 0;
            }
            .gr-split-cash { background: #2563eb; }
            .gr-split-fac { background: #38bdf8; }
            .gr-cur-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(min(100%, 340px), 1fr));
                gap: 14px;
                margin: 10px 0 16px 0;
                direction: rtl;
            }
            .gr-cur-card {
                background: linear-gradient(150deg, #0f1c36 0%, #0a1222 100%);
                border: 1px solid rgba(59, 130, 246, 0.42);
                border-radius: 16px;
                padding: 16px 18px;
                text-align: right;
                box-shadow: 0 8px 24px rgba(2, 6, 23, 0.34);
            }
            .gr-cur-head {
                display: flex;
                justify-content: space-between;
                align-items: center;
                gap: 8px;
                margin-bottom: 6px;
            }
            .gr-cur-title {
                color: #93c5fd;
                font-size: 13px;
                font-weight: 800;
            }
            .gr-cur-main {
                color: #ffffff;
                font-size: clamp(22px, 2.8vw, 30px);
                font-weight: 900;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                unicode-bidi: isolate;
                text-align: left;
                margin-bottom: 10px;
                overflow-wrap: anywhere;
            }
            .gr-type-pair {
                display: grid;
                grid-template-columns: 1fr 1fr;
                gap: 8px;
                margin-bottom: 10px;
            }
            .gr-type-box {
                background: rgba(15, 26, 48, 0.85);
                border: 1px solid rgba(59, 130, 246, 0.22);
                border-radius: 10px;
                padding: 8px 10px;
            }
            .gr-type-box.is-cash { border-inline-start: 3px solid #2563eb; }
            .gr-type-box.is-fac { border-inline-start: 3px solid #38bdf8; }
            .gr-type-name {
                color: #93c5fd;
                font-size: 11.5px;
                font-weight: 800;
                margin-bottom: 3px;
            }
            .gr-type-val {
                color: #f8fafc;
                font-size: 14.5px;
                font-weight: 800;
                font-variant-numeric: tabular-nums;
                direction: ltr;
                unicode-bidi: isolate;
                text-align: left;
                overflow-wrap: anywhere;
            }
            .gr-type-cnt {
                color: #9fb2d9;
                font-size: 11px;
                font-weight: 600;
                margin-top: 2px;
            }
            .gr-cur-footer {
                display: flex;
                flex-wrap: wrap;
                justify-content: space-between;
                gap: 6px;
                color: #cbd5e1;
                font-size: 12px;
                font-weight: 600;
                border-top: 1px solid rgba(96, 165, 250, 0.16);
                padding-top: 8px;
                margin-top: 4px;
            }
            .gr-done-grid {
                display: grid;
                grid-template-columns: repeat(auto-fit, minmax(290px, 1fr));
                gap: 12px;
                margin: 10px 0 18px 0;
                direction: rtl;
            }
            .gr-done-card {
                background: linear-gradient(145deg, #0d1b34 0%, #091120 100%);
                border: 1px solid rgba(56, 189, 248, 0.35);
                border-top: 3px solid #2563eb;
                border-radius: 14px;
                padding: 14px 16px;
                box-shadow: 0 6px 18px rgba(3, 10, 24, 0.35);
                display: flex;
                flex-direction: column;
                gap: 10px;
            }
            .gr-done-top {
                display: flex;
                justify-content: space-between;
                align-items: center;
                gap: 8px;
            }
            .gr-done-title {
                font-size: 16px;
                font-weight: 800;
                color: #e0f2fe;
                font-variant-numeric: tabular-nums;
            }
            .gr-done-badge {
                background: rgba(37, 99, 235, 0.22);
                border: 1px solid rgba(96, 165, 250, 0.45);
                color: #bfdbfe;
                border-radius: 999px;
                padding: 3px 10px;
                font-size: 11.5px;
                font-weight: 700;
                white-space: nowrap;
            }
            .gr-done-company {
                font-size: 14px;
                font-weight: 700;
                color: #f1f5f9;
                line-height: 1.35;
            }
            .gr-done-project {
                font-size: 12.5px;
                font-weight: 500;
                color: #94a3b8;
                line-height: 1.35;
            }
            .gr-done-tags {
                display: flex;
                flex-wrap: wrap;
                gap: 6px;
            }
            .gr-done-tag {
                background: rgba(148, 163, 184, 0.12);
                border: 1px solid rgba(148, 163, 184, 0.24);
                color: #cbd5e1;
                border-radius: 8px;
                padding: 3px 8px;
                font-size: 11.5px;
                font-weight: 600;
            }
            .gr-done-nums {
                display: grid;
                grid-template-columns: repeat(3, minmax(0, 1fr));
                gap: 8px;
            }
            .gr-done-num-box {
                background: rgba(15, 23, 42, 0.65);
                border: 1px solid rgba(59, 130, 246, 0.2);
                border-radius: 10px;
                padding: 8px 9px;
                text-align: center;
            }
            .gr-done-num-box.is-zero {
                background: rgba(30, 58, 138, 0.32);
                border: 1px solid rgba(56, 189, 248, 0.48);
            }
            .gr-done-num-label {
                font-size: 11px;
                color: #93c5fd;
                font-weight: 600;
                margin-bottom: 3px;
            }
            .gr-done-num-val {
                font-size: 13.5px;
                font-weight: 800;
                color: #f8fafc;
                font-variant-numeric: tabular-nums;
                direction: ltr;
            }
            .gr-done-num-box.is-zero .gr-done-num-val {
                color: #38bdf8;
            }
            .gr-done-bar {
                height: 6px;
                border-radius: 999px;
                background: linear-gradient(90deg, #2563eb 0%, #38bdf8 100%);
                width: 100%;
            }
            .gr-done-link {
                display: inline-block;
                color: #93c5fd !important;
                text-decoration: none;
                font-size: 12.5px;
                font-weight: 700;
                border: 1px solid rgba(96, 165, 250, 0.35);
                background: rgba(37, 99, 235, 0.14);
                border-radius: 8px;
                padding: 5px 10px;
                text-align: center;
            }
            @media (max-width: 640px) {
                .gr-kpi-grid {
                    grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
                    gap: 8px !important;
                }
                .gr-kpi-card {
                    padding: 10px 11px !important;
                }
                .gr-kpi-value {
                    font-size: 16px !important;
                }
                .gr-cur-card {
                    padding: 12px 13px !important;
                }
                .gr-type-val {
                    font-size: 13px !important;
                }
                .gr-done-card {
                    padding: 12px 13px !important;
                }
                .gr-done-nums {
                    gap: 6px !important;
                }
                .gr-done-num-val {
                    font-size: 12.5px !important;
                }
            }
            </style>
            """
        ),
        unsafe_allow_html=True,
    )


def _fmt_money(val: float, currency_unit: str = "") -> str:
    txt = f"{val:,.2f}"
    return f"{txt} {currency_unit}".strip() if currency_unit else txt


def _format_table_for_display(df: pd.DataFrame, columns: list[str], rename_map: dict[str, str]) -> tuple[pd.DataFrame, dict[str, Any]]:
    work = df.copy()
    for col in columns:
        if col not in work.columns:
            work[col] = np.nan

    out = work.loc[:, columns].copy()
    for dcol in ("تاريخ إصدار الضمان", "تاريخ انتهاء الضمان"):
        if dcol in out.columns:
            out[dcol] = pd.to_datetime(out[dcol], errors="coerce").dt.strftime("%Y-%m-%d").fillna("")

    if "رابط نسخة الضمان" in out.columns:
        out["رابط نسخة الضمان"] = out["رابط نسخة الضمان"].apply(
            lambda v: str(v).strip()
            if pd.notna(v) and str(v).strip().lower().startswith(("http://", "https://"))
            else None
        )

    out = out.rename(columns=rename_map)
    col_cfg: dict[str, Any] = {}
    link_label = rename_map.get("رابط نسخة الضمان")
    if link_label and link_label in out.columns:
        col_cfg[link_label] = st.column_config.LinkColumn(label=link_label, display_text="🔗 فتح")
    return out, col_cfg


def _segmented_filter(
    label: str,
    options: list[str],
    *,
    key: str,
    format_func=None,
) -> str:
    last_key = f"{key}__last"
    last_val = st.session_state.get(last_key)
    if last_val not in options:
        last_val = options[0]
    if hasattr(st, "segmented_control"):
        kwargs: dict[str, Any] = {
            "options": options,
            "selection_mode": "single",
            "default": last_val,
            "key": key,
        }
        if format_func is not None:
            kwargs["format_func"] = format_func
        selected = st.segmented_control(label, **kwargs)
    else:
        idx = options.index(last_val)
        kwargs = {
            "options": options,
            "index": idx,
            "horizontal": True,
            "key": key,
        }
        if format_func is not None:
            kwargs["format_func"] = format_func
        selected = st.radio(label, **kwargs)
    resolved = selected if selected in options else last_val
    st.session_state[last_key] = resolved
    return resolved


def _render_currency_overview_cards(classified: dict[str, pd.DataFrame]) -> None:
    summaries = build_currency_type_summary(classified)
    if not summaries:
        st.info("لا توجد بيانات لخطابات الضمان.")
        return

    cards_html = []
    for item in summaries:
        cur = item["currency"]
        cash_rem = item["cash_cover_remaining"]
        fac_rem = item["facilities_remaining"]
        both = cash_rem + fac_rem
        cash_pct = (cash_rem / both * 100.0) if both > 0 else 50.0
        fac_pct = 100.0 - cash_pct

        cards_html.append(
            f'<div class="gr-cur-card">'
            f'<div class="gr-cur-head">'
            f'<span class="gr-cur-title">صافي الالتزام القائم ({html.escape(cur)})</span>'
            f'<span class="gr-pill">{html.escape(cur)} • {item["active_count"]:,} خطاب ساري</span>'
            f"</div>"
            f'<div class="gr-cur-main">{item["active_remaining"]:,.2f} {html.escape(cur)}</div>'
            f'<div class="gr-type-pair">'
            f'<div class="gr-type-box is-cash">'
            f'<div class="gr-type-name">Cash Cover ({cash_pct:.0f}%)</div>'
            f'<div class="gr-type-val">{cash_rem:,.2f}</div>'
            f'<div class="gr-type-cnt">{item["cash_cover_count"]:,} خطاب</div>'
            f"</div>"
            f'<div class="gr-type-box is-fac">'
            f'<div class="gr-type-name">تسهيلات ({fac_pct:.0f}%)</div>'
            f'<div class="gr-type-val">{fac_rem:,.2f}</div>'
            f'<div class="gr-type-cnt">{item["facilities_count"]:,} خطاب</div>'
            f"</div>"
            f"</div>"
            f'<div class="gr-split-bar">'
            f'<div class="gr-split-cash" style="width:{cash_pct:.1f}%"></div>'
            f'<div class="gr-split-fac" style="width:{fac_pct:.1f}%"></div>'
            f"</div>"
            f'<div class="gr-cur-footer">'
            f'<span>القيمة الأصلية: {item["active_value"]:,.0f}</span>'
            f'<span>تخفيض: {item["deduction_pct"]:.1f}%</span>'
            f'<span>تأمين ابتدائي/نهائي: {item["init_final_total"]:,.0f} ({item["init_final_count"]})</span>'
            f'<span>منتهية (≈ 0): {item["finished_count"]}</span>'
            f"</div>"
            f"</div>"
        )

    st.markdown(_flatten_html(f'<div class="gr-cur-grid">{"".join(cards_html)}</div>'), unsafe_allow_html=True)


def _render_bank_exposure_cards(active_df: pd.DataFrame) -> None:
    bank_summary = build_bank_summary(active_df)
    if bank_summary.empty:
        return

    st.markdown('<h3 class="hsec">🏦 توزيع خطابات الضمان على البنوك</h3>', unsafe_allow_html=True)
    cards_html = []
    for _, row in bank_summary.iterrows():
        pct = min(max(float(row["نسبة التخفيض"]), 0.0), 100.0)
        cur = str(row["العملة"])
        cards_html.append(
            f'<div class="gr-bank-card">'
            f'<div class="gr-bank-top">'
            f'<span class="gr-bank-name">{html.escape(str(row["البنك المصدر"]))}</span>'
            f'<span class="gr-pill">{html.escape(cur)} • {int(row["عدد الخطابات"]):,} خطاب</span>'
            f"</div>"
            f'<div class="gr-bank-rem">{float(row["صافي المتبقي"]):,.2f} {html.escape(cur)}</div>'
            f'<div class="gr-type-pair">'
            f'<div class="gr-type-box is-cash">'
            f'<div class="gr-type-name">Cash Cover</div>'
            f'<div class="gr-type-val">{float(row["Cash Cover"]):,.0f}</div>'
            f'<div class="gr-type-cnt">{int(row["عدد Cash Cover"]):,} خطاب</div>'
            f"</div>"
            f'<div class="gr-type-box is-fac">'
            f'<div class="gr-type-name">تسهيلات</div>'
            f'<div class="gr-type-val">{float(row["تسهيلات"]):,.0f}</div>'
            f'<div class="gr-type-cnt">{int(row["عدد تسهيلات"]):,} خطاب</div>'
            f"</div>"
            f"</div>"
            f'<div class="gr-progress-track"><div class="gr-progress-fill" style="width:{pct:.1f}%"></div></div>'
            f'<div class="gr-bank-meta">'
            f'<span>تخفيض: {pct:.1f}%</span>'
            f'<span>إجمالي القيمة: {float(row["إجمالي القيمة"]):,.0f}</span>'
            f"</div>"
            f"</div>"
        )
    st.markdown(_flatten_html(f'<div class="gr-bank-grid">{"".join(cards_html)}</div>'), unsafe_allow_html=True)


def build_finished_letter_cards_html(finished_summary_df: pd.DataFrame) -> str:
    """Render clean visual HTML cards for finished guarantee letters (remaining balance = 0 or near-zero)."""
    if finished_summary_df is None or finished_summary_df.empty:
        return ""

    cards_html: list[str] = []
    for _, row in finished_summary_df.iterrows():
        letter_no = html.escape(str(row.get("رقم الخطاب") or "-"))
        company = html.escape(str(row.get("اسم الشركة") or "-"))
        project = html.escape(str(row.get("اسم المشروع") or "-"))
        bank = html.escape(str(row.get("البنك المصدر") or "غير محدد"))
        gtype = html.escape(str(row.get("نوع الضمان") or "cash cover"))
        currency = html.escape(str(row.get("العملة") or "-"))

        total_val_raw = pd.to_numeric(row.get("قيمة الخطاب"), errors="coerce")
        ded_val_raw = pd.to_numeric(row.get("قيمة التخفيضات"), errors="coerce")
        rem_val_raw = pd.to_numeric(row.get("المتبقي"), errors="coerce")

        total_val = 0.0 if pd.isna(total_val_raw) else float(total_val_raw)
        ded_val = 0.0 if pd.isna(ded_val_raw) else float(ded_val_raw)
        remaining = 0.0 if pd.isna(rem_val_raw) else float(rem_val_raw)

        if abs(remaining) < 0.01:
            badge_text = "✅ مكتمل • المتبقي 0"
            rem_text = "0.00"
        else:
            badge_text = "✅ مكتمل • متبقي ≈ 0"
            rem_text = f"{remaining:,.2f} (≈ 0)"

        raw_url = str(row.get("نسخة الضمان") or "").strip()
        link_html = ""
        if raw_url.lower().startswith(("http://", "https://")):
            safe_url = html.escape(raw_url, quote=True)
            link_html = f'<a class="gr-done-link" href="{safe_url}" target="_blank" rel="noopener noreferrer">🔗 فتح نسخة الضمان</a>'

        cards_html.append(
            f"""
            <div class="gr-done-card">
                <div class="gr-done-top">
                    <div class="gr-done-title">خطاب #{letter_no}</div>
                    <div class="gr-done-badge">{badge_text}</div>
                </div>
                <div>
                    <div class="gr-done-company">🏢 {company}</div>
                    <div class="gr-done-project">📁 {project}</div>
                </div>
                <div class="gr-done-tags">
                    <span class="gr-done-tag">🏦 {bank}</span>
                    <span class="gr-done-tag">{gtype}</span>
                    <span class="gr-done-tag">{currency}</span>
                </div>
                <div class="gr-done-nums">
                    <div class="gr-done-num-box">
                        <div class="gr-done-num-label">قيمة الخطاب</div>
                        <div class="gr-done-num-val">{total_val:,.2f}</div>
                    </div>
                    <div class="gr-done-num-box">
                        <div class="gr-done-num-label">التخفيضات</div>
                        <div class="gr-done-num-val">{ded_val:,.2f}</div>
                    </div>
                    <div class="gr-done-num-box is-zero">
                        <div class="gr-done-num-label">المتبقي</div>
                        <div class="gr-done-num-val">{rem_text}</div>
                    </div>
                </div>
                <div class="gr-done-bar"></div>
                {link_html}
            </div>
            """
        )

    return _flatten_html(f'<div class="gr-done-grid">{"".join(cards_html)}</div>')


def _render_finished_cards_section(finished_df: pd.DataFrame) -> None:
    if finished_df is None or finished_df.empty:
        return
    summary_df = build_letter_summary_dataframe(finished_df)
    if summary_df.empty:
        return

    st.markdown(
        f'<h3 class="hsec">✅ خطابات الضمان المنتهية (المتبقي = 0) — عرض سريع بالبطاقات ({len(summary_df)})</h3>',
        unsafe_allow_html=True,
    )
    st.markdown(build_finished_letter_cards_html(summary_df.head(6)), unsafe_allow_html=True)
    if len(summary_df) > 6:
        remaining_count = len(summary_df) - 6
        with st.expander(f"عرض باقي الخطابات المنتهية ({remaining_count} خطاب إضافي)", expanded=False):
            st.markdown(build_finished_letter_cards_html(summary_df.iloc[6:]), unsafe_allow_html=True)


def _render_letters_explorer(classified: dict[str, pd.DataFrame]) -> None:
    st.markdown('<h3 class="hsec">📋 تفاصيل الخطابات حسب البنك ونوع الضمان</h3>', unsafe_allow_html=True)

    status_labels = {
        "active": "📜 السارية (متبقي > 0)",
        "init_final": "🛡️ تأمين ابتدائي ونهائي",
        "finished": "✅ المنتهية (متبقي ≈ 0)",
    }
    selected_status = _segmented_filter(
        "حالة الخطابات",
        list(status_labels.keys()),
        key="gr_status_pill",
        format_func=lambda k: status_labels[k],
    )

    if selected_status in ("active", "finished"):
        source_df = classified["active_letters"] if selected_status == "active" else classified["finished_letters"]
        if source_df.empty:
            msg = "لا توجد خطابات سارية حاليًا." if selected_status == "active" else "لا توجد خطابات منتهية (متبقي ≈ 0)."
            st.info(msg)
            return

        gtype_choice = _segmented_filter(
            "نوع الضمان",
            ["الكل", "Cash Cover", "تسهيلات"],
            key=f"gr_{selected_status}_gtype_pill",
        )

        c1, c2, c3 = st.columns([1.1, 1.1, 1.4], gap="small")
        with c1:
            banks = sorted({str(b) for b in source_df["البنك المصدر"].dropna().unique()})
            bank_choice = st.selectbox("البنك المصدر", options=["الكل", *banks], key=f"gr_{selected_status}_bank")
        with c2:
            view_options = (
                ["بطاقات واضحة (الأوضح)", "ملخص لكل خطاب (جدول)", "تفاصيل الحركات (جدول)"]
                if selected_status == "finished"
                else ["ملخص لكل خطاب", "تفاصيل الحركات"]
            )
            view_mode = st.selectbox(
                "طريقة العرض",
                options=view_options,
                key=f"gr_{selected_status}_view",
            )
        with c3:
            search_q = st.text_input("بحث سريع (الشركة / المشروع / رقم الخطاب)", key=f"gr_{selected_status}_search")

        work = source_df.copy()
        if gtype_choice == "Cash Cover":
            work = work[work["نوع الضمان"] == "cash cover"]
        elif gtype_choice == "تسهيلات":
            work = work[work["نوع الضمان"] == "تسهيلات"]
        if bank_choice != "الكل":
            work = work[work["البنك المصدر"] == bank_choice]
        if search_q and search_q.strip():
            q = search_q.strip()
            mask = (
                work["companyname"].astype(str).str.contains(q, case=False, na=False, regex=False)
                | work["اسم المشروع"].astype(str).str.contains(q, case=False, na=False, regex=False)
                | work["رقم خطاب الضمان"].astype(str).str.contains(q, case=False, na=False, regex=False)
            )
            work = work[mask]

        if work.empty:
            st.info("لا توجد خطابات مطابقة لنتيجة البحث.")
            return

        if view_mode == "بطاقات واضحة (الأوضح)":
            summary_df = build_letter_summary_dataframe(work)
            st.markdown(build_finished_letter_cards_html(summary_df), unsafe_allow_html=True)
        elif view_mode in ("ملخص لكل خطاب", "ملخص لكل خطاب (جدول)"):
            summary_df = build_letter_summary_dataframe(work)
            col_cfg = {"نسخة الضمان": st.column_config.LinkColumn(label="نسخة الضمان", display_text="🔗 فتح")}
            render_selectable_dataframe(
                summary_df,
                key=f"gr_{selected_status}_summary_tbl",
                column_config=col_cfg,
                hide_index=True,
            )
        else:
            work["الجهه المسند اليها"] = work["اسم المشروع"].fillna(work["companyname"]).fillna("-")
            detail_cols = [
                "companyname",
                "الجهه المسند اليها",
                "رقم خطاب الضمان",
                "البنك المصدر",
                "نوع الضمان",
                "قيمة خطاب الضمان الحالية",
                "قيمه ما تم تخفيضه في خطاب ضمان",
                "المتبقي",
                "الغرض من اصدار خطاب ضمان",
                "عملة خطاب الضمان",
                "رابط نسخة الضمان",
            ]
            rename_map = {**HEADERS_S2, "نوع الضمان": "نوع الضمان"}
            disp, col_cfg = _format_table_for_display(work, detail_cols, rename_map)
            render_selectable_dataframe(
                disp,
                key=f"gr_{selected_status}_detail_tbl",
                column_config=col_cfg,
                hide_index=True,
            )
    else:
        init_df = classified["init_final"]
        if init_df.empty:
            st.info("لا توجد خطابات تأمين ابتدائي أو نهائي.")
            return

        c1, c2, c3 = st.columns([1.1, 1.1, 1.4], gap="small")
        with c1:
            banks = sorted({str(b) for b in init_df["البنك المصدر"].dropna().unique()})
            bank_choice = st.selectbox("البنك المصدر", options=["الكل", *banks], key="gr_init_bank")
        with c2:
            purpose_choice = st.selectbox("الغرض", options=["الكل", *PURPOSES_INIT_FINAL], key="gr_init_purpose")
        with c3:
            search_q = st.text_input("بحث سريع (الشركة / المشروع / رقم الخطاب)", key="gr_init_search")

        work = init_df.copy()
        if bank_choice != "الكل":
            work = work[work["البنك المصدر"] == bank_choice]
        if purpose_choice != "الكل":
            work = work[work["الغرض من اصدار خطاب ضمان"].astype(str).str.strip() == purpose_choice]
        if search_q and search_q.strip():
            q = search_q.strip()
            work = work[
                work["companyname"].astype(str).str.contains(q, case=False, na=False, regex=False)
                | work["اسم المشروع"].astype(str).str.contains(q, case=False, na=False, regex=False)
                | work["رقم خطاب الضمان"].astype(str).str.contains(q, case=False, na=False, regex=False)
            ]

        if work.empty:
            st.info("لا توجد خطابات تأمين مطابقة.")
            return

        init_cols = [
            "companyname",
            "اسم المشروع",
            "رقم خطاب الضمان",
            "البنك المصدر",
            "قيمة خطاب الضمان الحالية",
            "الغرض من اصدار خطاب ضمان",
            "عملة خطاب الضمان",
            "رابط نسخة الضمان",
        ]
        disp, col_cfg = _format_table_for_display(work, init_cols, HEADERS_S1)
        render_selectable_dataframe(disp, key="gr_init_final_tbl", column_config=col_cfg, hide_index=True)


def _render_guarantee_type_editor(conn: Client, df_filtered: pd.DataFrame) -> None:
    db_rows = df_filtered[df_filtered["guaranteeid"].notna()].copy()
    if db_rows.empty:
        return

    with st.expander("⚙️ تعديل نوع الضمان (Cash Cover / تسهيلات) في قاعدة البيانات", expanded=False):
        options = []
        for _, row in db_rows.iterrows():
            gid = int(row["guaranteeid"])
            label = f"#{gid} | {row.get('رقم خطاب الضمان') or '-'} | {row.get('companyname') or '-'} ({row.get('نوع الضمان')})"
            options.append((gid, label, str(row.get("نوع الضمان") or "cash cover")))

        c1, c2, c3 = st.columns([2, 1, 0.9], gap="small")
        with c1:
            selected = st.selectbox(
                "اختر خطاب الضمان",
                options=options,
                format_func=lambda item: item[1],
                key="gr_edit_row_select",
            )
        with c2:
            cur_idx = 0 if selected[2] == "cash cover" else 1
            new_type = st.selectbox(
                "النوع الجديد",
                options=list(VALID_GUARANTEE_TYPES),
                index=cur_idx,
                format_func=lambda t: GTYPE_ABBR.get(t, t),
                key="gr_edit_type_select",
            )
        with c3:
            st.markdown('<div class="desktop-spacer" style="height:26px"></div>', unsafe_allow_html=True)
            if st.button("حفظ التعديل", key="gr_save_type_btn", type="primary", use_container_width=True):
                try:
                    update_guarantee_type(conn, selected[0], new_type)
                    st.success("تم تحديث نوع الضمان بنجاح.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"تعذر حفظ التعديل: {exc}")


def render_guarantee_letters_report(
    conn: Optional[Client],
    *,
    date_from: Optional[date] = DEFAULT_START_DATE,
    date_to: Optional[date] = DEFAULT_END_DATE,
    currency: Optional[str] = None,
) -> None:
    """Render the dedicated Guarantee Letters report focused on Banks and Guarantee Types."""
    _inject_guarantees_css()

    if conn is None:
        st.error("تعذر الاتصال بقاعدة البيانات.")
        return

    try:
        raw_df = fetch_guarantees_raw(conn)
    except Exception as exc:
        st.error(f"تعذر تحميل بيانات خطابات الضمان: {exc}")
        return

    df_all_filtered = prepare_guarantees_dataframe(
        raw_df,
        date_from=date_from,
        date_to=date_to,
        include_custom_records=True,
    )
    if df_all_filtered.empty:
        st.info("لا توجد خطابات ضمان.")
        return

    excel_bytes = build_guarantee_letters_excel_bytes(df_all_filtered)
    h_col1, h_col2 = st.columns([2.2, 1.1], gap="small")
    with h_col1:
        st.markdown("<h2 style='text-align:right; margin:0;'>🛡️ خطابات الضمان — البنوك ونوع الضمان</h2>", unsafe_allow_html=True)
    with h_col2:
        if excel_bytes:
            st.download_button(
                label="📥 تنزيل Excel (خطابات الضمان)",
                data=excel_bytes,
                file_name=LETTERS_EXCEL_FILE_NAME,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="guarantee_letters_excel_dl",
                use_container_width=True,
            )

    classified = classify_guarantees(df_all_filtered, currency=currency)
    _render_currency_overview_cards(classified)
    _render_bank_exposure_cards(classified["active_letters"])
    _render_finished_cards_section(classified["finished_letters"])
    _render_letters_explorer(classified)

    df_view_scope = (
        df_all_filtered[df_all_filtered["عملة خطاب الضمان"] == currency].copy()
        if currency
        else df_all_filtered
    )
    _render_guarantee_type_editor(conn, df_view_scope)


def render_guarantee_checks_report(
    conn: Optional[Client],
    *,
    date_from: Optional[date] = DEFAULT_START_DATE,
    date_to: Optional[date] = DEFAULT_END_DATE,
) -> None:
    """Render the dedicated Guarantee Checks report (شيكات الضمان)."""
    _inject_guarantees_css()

    if conn is None:
        st.error("تعذر الاتصال بقاعدة البيانات.")
        return

    try:
        raw_df = fetch_guarantees_raw(conn)
    except Exception as exc:
        st.error(f"تعذر تحميل بيانات شيكات الضمان: {exc}")
        return

    df_all_filtered = prepare_guarantees_dataframe(
        raw_df,
        date_from=date_from,
        date_to=date_to,
        include_custom_records=True,
    )
    if df_all_filtered.empty:
        st.info("لا توجد شيكات ضمان ضمن الفترة المحددة.")
        return

    checks_df = classify_guarantees(df_all_filtered, currency="EGP")["checks"]
    excel_bytes = build_guarantee_checks_excel_bytes(df_all_filtered)

    h_col1, h_col2 = st.columns([2.2, 1.1], gap="small")
    with h_col1:
        st.markdown("<h2 style='text-align:right; margin:0;'>🏦 تقرير شيكات الضمان</h2>", unsafe_allow_html=True)
    with h_col2:
        if excel_bytes:
            st.download_button(
                label="📥 تنزيل Excel (شيكات الضمان)",
                data=excel_bytes,
                file_name=CHECKS_EXCEL_FILE_NAME,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="guarantee_checks_excel_dl",
                use_container_width=True,
            )

    if checks_df.empty:
        st.info("لا توجد شيكات ضمان ضمن الفترة المحددة.")
        return

    yr_series = pd.to_datetime(checks_df["تاريخ إصدار الضمان"], errors="coerce").dt.year
    yr_cards: list[tuple[str, str, str, bool]] = [
        (
            "الإجمالي الكلي لشيكات الضمان",
            f"{float(checks_df['قيمة خطاب الضمان الحالية'].sum()):,.2f} EGP",
            f"{len(checks_df):,} شيك ضمان",
            True,
        )
    ]
    for yr in (2024, 2025, 2026):
        sub = checks_df[yr_series == yr]
        yr_cards.append(
            (f"إجمالي عام {yr}", f"{float(sub['قيمة خطاب الضمان الحالية'].sum()):,.2f} EGP", f"{len(sub):,} شيك", False)
        )
    yr_html = "".join(
        f'<div class="gr-kpi-card{" is-primary" if is_pri else ""}">'
        f'<div class="gr-kpi-label">{html.escape(lbl)}</div>'
        f'<div class="gr-kpi-value">{html.escape(val)}</div>'
        f'<div class="gr-kpi-sub">{html.escape(sub)}</div>'
        f"</div>"
        for lbl, val, sub, is_pri in yr_cards
    )
    st.markdown(_flatten_html(f'<div class="gr-kpi-grid">{yr_html}</div>'), unsafe_allow_html=True)

    bank_summary = build_checks_bank_summary(checks_df)
    if not bank_summary.empty:
        bank_cards = []
        for _, row in bank_summary.iterrows():
            pct = min(max(float(row["النسبة %"]), 0.0), 100.0)
            bank_cards.append(
                f'<div class="gr-bank-card">'
                f'<div class="gr-bank-top">'
                f'<span class="gr-bank-name">{html.escape(str(row["البنك المصدر"]))}</span>'
                f'<span class="gr-pill">{int(row["عدد الشيكات"]):,} شيك • {pct:.1f}%</span>'
                f"</div>"
                f'<div class="gr-bank-rem">{float(row["الإجمالي"]):,.2f} EGP</div>'
                f'<div class="gr-progress-track"><div class="gr-progress-fill" style="width:{pct:.1f}%"></div></div>'
                f"</div>"
            )
        st.markdown(_flatten_html(f'<div class="gr-bank-grid">{"".join(bank_cards)}</div>'), unsafe_allow_html=True)

    work = checks_df.copy()
    work["اسم المشروع"] = work["الجهه المسند اليها"].where(
        work["الجهه المسند اليها"].notna() & (work["الجهه المسند اليها"].astype(str).str.strip() != ""),
        work["اسم المشروع"],
    )
    work["اسم المشروع"] = work["اسم المشروع"].fillna(work["companyname"]).fillna("-")

    c1, c2, c3 = st.columns([1, 0.9, 1.4], gap="small")
    with c1:
        banks = sorted({str(b) for b in work["البنك المصدر"].dropna().unique()})
        bank_choice = st.selectbox("البنك المصدر", options=["الكل", *banks], key="gr_checks_bank")
    with c2:
        years = sorted({int(y) for y in pd.to_datetime(work["تاريخ إصدار الضمان"], errors="coerce").dt.year.dropna().unique()})
        year_choice = st.selectbox("السنة", options=["الكل", *[str(y) for y in years]], key="gr_checks_year")
    with c3:
        search_q = st.text_input("بحث (الشركة / المشروع / رقم الشيك)", key="gr_checks_search")

    if bank_choice != "الكل":
        work = work[work["البنك المصدر"] == bank_choice]
    if year_choice != "الكل":
        work = work[pd.to_datetime(work["تاريخ إصدار الضمان"], errors="coerce").dt.year == int(year_choice)]
    if search_q and search_q.strip():
        q = search_q.strip()
        work = work[
            work["companyname"].astype(str).str.contains(q, case=False, na=False, regex=False)
            | work["اسم المشروع"].astype(str).str.contains(q, case=False, na=False, regex=False)
            | work["رقم خطاب الضمان"].astype(str).str.contains(q, case=False, na=False, regex=False)
        ]

    if work.empty:
        st.info("لا توجد شيكات ضمان مطابقة لنتيجة البحث.")
        return

    disp, col_cfg = _format_table_for_display(work, COLS_S3, HEADERS_S3)
    render_selectable_dataframe(disp, key="gr_checks_tbl", column_config=col_cfg, hide_index=True)


def render_guarantees_report(
    conn: Optional[Client],
    *,
    date_from: Optional[date] = DEFAULT_START_DATE,
    date_to: Optional[date] = DEFAULT_END_DATE,
    currency: Optional[str] = None,
) -> None:
    """Backward-compatible entry point delegating to render_guarantee_letters_report."""
    render_guarantee_letters_report(
        conn,
        date_from=date_from,
        date_to=date_to,
        currency=currency,
    )
