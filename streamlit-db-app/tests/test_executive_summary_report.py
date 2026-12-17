"""Unit and AppTest suite for the multi-level Executive Summary report (Projects, Companies, Factories)."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
import sys
from types import SimpleNamespace
import unittest

from openpyxl import load_workbook
import pandas as pd
from streamlit.testing.v1 import AppTest

PROJECT_SRC = Path(__file__).resolve().parents[1] / "src"
if str(PROJECT_SRC) not in sys.path:
    sys.path.insert(0, str(PROJECT_SRC))

from reports.executive_summary import (
    UNASSIGNED_FACTORY_LABEL,
    build_companies_summary_df,
    build_executive_summary_excel_bytes,
    build_factories_summary_df,
    build_factory_supplier_breakdown_df,
    build_monthly_summary_df,
    build_projects_summary_df,
    compute_executive_kpis,
    format_period_label,
)
from utils.money_format import EXCEL_MONEY_FORMAT

FORBIDDEN_COLUMNS: tuple[str, ...] = (
    "إجمالي التكاليف المباشرة",
    "نسبة التكاليف المباشرة %",
    "فجوة التحصيل عن الأعمال",
    "نسبة التحصيل %",
    "آخر تعديل",
    "أكبر مشروع",
    "نسبة التنفيذ المرجحة %",
)
FORBIDDEN_TEXTS: tuple[str, ...] = (
    *FORBIDDEN_COLUMNS,
    "مؤشرات وتنبيهات المشاريع التنفيذية",
    "نسبة التنفيذ المرجحة",
    "نسبة التحصيل",
    "رابط",
)


def _sample_executive_bundle() -> dict[str, pd.DataFrame]:
    return {
        "companies": pd.DataFrame(
            [
                {"companyid": 2, "companyname": "تطوير مصر", "factoryname": "بدر", "اخر تعديل": "2026-06-15"},
                {"companyid": 5, "companyname": "أوراسكوم", "factoryname": "التجمع", "اخر تعديل": "2026-07-01"},
                {"companyid": 9, "companyname": "شركة بدون مصنع", "factoryname": None, "اخر تعديل": "2026-03-10"},
            ]
        ),
        "contracts": pd.DataFrame(
            [
                {
                    "contractid": 201,
                    "companyid": 2,
                    "اسم المشروع": "CR 14 to 19",
                    "تاريخ التعاقد": "2025-02-15",
                    "قيمة التعاقد": 1000000.0,
                    "رابط نسخة العقد": "https://drive.google.com/file/d/c201/view",
                },
                {
                    "contractid": 202,
                    "companyid": 2,
                    "اسم المشروع": "فيلات بلوم",
                    "تاريخ التعاقد": "2026-01-10",
                    "قيمة التعاقد": 3000000.0,
                    "رابط نسخة العقد": None,
                },
                {
                    "contractid": 501,
                    "companyid": 5,
                    "اسم المشروع": "البرج الأيقوني",
                    "تاريخ التعاقد": "2025-08-01",
                    "قيمة التعاقد": 2000000.0,
                    "رابط نسخة العقد": "https://drive.google.com/file/d/c501/view",
                },
                {
                    "contractid": 901,
                    "companyid": 9,
                    "اسم المشروع": "مشروع مستقل",
                    "تاريخ التعاقد": "2024-11-01",
                    "قيمة التعاقد": 500000.0,
                    "رابط نسخة العقد": None,
                },
            ]
        ),
        "contract_summary": pd.DataFrame(
            [
                {
                    "اسم المشروع": "CR 14 to 19",
                    "تاريخ التعاقد": "2025-02-15",
                    "قيمة التعاقد": 1000000.0,
                    "حجم الاعمال المنفذة": 800000.0,
                    "نسبة الاعمال المنفذة": 80.0,
                    "حجم الاعمال المنفذة 2026": 300000.0,
                    "نسبة الاعمال المنفذة 2026": 30.0,
                    "حجم الاعمال المنفذة الفعليه 2026": 450000.0,
                    "نسبة الاعمال المنفذة الفعليه 2026": 45.0,
                    "الدفعه المقدمه": 200000.0,
                    "التحصيلات": 600000.0,
                    "التحصيلات 2026": 250000.0,
                    "التحصيلات الفعليه 2026": 300000.0,
                    "مواد اوليه": 200000.0,
                    "مواد اوليه 2026": 80000.0,
                    "مقاولين باطن": 100000.0,
                    "مقاولين باطن 2026": 40000.0,
                    "مصروفات تامينات اجتماعية": 50000.0,
                    "مصروفات تامينات اجتماعية 2026": 20000.0,
                    "المستحق صرفه من تامينات اجتماعيه": 15000.0,
                    "المتبقي من دفعات المقدمه": 40000.0,
                    "المستحق صرفه": 200000.0,
                },
                {
                    "اسم المشروع": "فيلات بلوم",
                    "تاريخ التعاقد": "2026-01-10",
                    "قيمة التعاقد": 3000000.0,
                    "حجم الاعمال المنفذة": 1200000.0,
                    "نسبة الاعمال المنفذة": 40.0,
                    "حجم الاعمال المنفذة 2026": 1200000.0,
                    "نسبة الاعمال المنفذة 2026": 40.0,
                    "حجم الاعمال المنفذة الفعليه 2026": 1000000.0,
                    "نسبة الاعمال المنفذة الفعليه 2026": 33.33,
                    "الدفعه المقدمه": 500000.0,
                    "التحصيلات": 1000000.0,
                    "التحصيلات 2026": 1000000.0,
                    "التحصيلات الفعليه 2026": 900000.0,
                    "مواد اوليه": 300000.0,
                    "مواد اوليه 2026": 300000.0,
                    "مقاولين باطن": 200000.0,
                    "مقاولين باطن 2026": 200000.0,
                    "مصروفات تامينات اجتماعية": 80000.0,
                    "مصروفات تامينات اجتماعية 2026": 80000.0,
                    "المستحق صرفه من تامينات اجتماعيه": 10000.0,
                    "المتبقي من دفعات المقدمه": 120000.0,
                    "المستحق صرفه": 200000.0,
                },
                {
                    "اسم المشروع": "البرج الأيقوني",
                    "تاريخ التعاقد": "2025-08-01",
                    "قيمة التعاقد": 2000000.0,
                    "حجم الاعمال المنفذة": 1000000.0,
                    "نسبة الاعمال المنفذة": 50.0,
                    "حجم الاعمال المنفذة 2026": None,
                    "نسبة الاعمال المنفذة 2026": None,
                    "حجم الاعمال المنفذة الفعليه 2026": None,
                    "نسبة الاعمال المنفذة الفعليه 2026": None,
                    "الدفعه المقدمه": 300000.0,
                    "التحصيلات": 900000.0,
                    "التحصيلات 2026": None,
                    "التحصيلات الفعليه 2026": None,
                    "مواد اوليه": 400000.0,
                    "مواد اوليه 2026": None,
                    "مقاولين باطن": None,
                    "مقاولين باطن 2026": None,
                    "مصروفات تامينات اجتماعية": None,
                    "مصروفات تامينات اجتماعية 2026": None,
                    "المستحق صرفه من تامينات اجتماعيه": None,
                    "المتبقي من دفعات المقدمه": 50000.0,
                    "المستحق صرفه": 100000.0,
                },
                {
                    "اسم المشروع": "مشروع مستقل",
                    "تاريخ التعاقد": "2024-11-01",
                    "قيمة التعاقد": 500000.0,
                    "حجم الاعمال المنفذة": 250000.0,
                    "نسبة الاعمال المنفذة": 50.0,
                    "حجم الاعمال المنفذة 2026": None,
                    "نسبة الاعمال المنفذة 2026": None,
                    "حجم الاعمال المنفذة الفعليه 2026": None,
                    "نسبة الاعمال المنفذة الفعليه 2026": None,
                    "الدفعه المقدمه": None,
                    "التحصيلات": 200000.0,
                    "التحصيلات 2026": None,
                    "التحصيلات الفعليه 2026": None,
                    "مواد اوليه": None,
                    "مواد اوليه 2026": None,
                    "مقاولين باطن": None,
                    "مقاولين باطن 2026": None,
                    "مصروفات تامينات اجتماعية": None,
                    "مصروفات تامينات اجتماعية 2026": None,
                    "المستحق صرفه من تامينات اجتماعيه": None,
                    "المتبقي من دفعات المقدمه": None,
                    "المستحق صرفه": 50000.0,
                },
            ]
        ),
        "suppliers": pd.DataFrame(
            [
                {"supplierid": 1, "اسم المورد": "مورد ألومنيوم", "المواد الخام": "قطاعات ألومنيوم"},
                {"supplierid": 2, "اسم المورد": "مورد زجاج", "المواد الخام": "زجاج سيكوريت"},
                {"supplierid": 3, "اسم المورد": "شركة مقاولات", "المواد الخام": "مقاول باطن"},
            ]
        ),
        "supplier_costs": pd.DataFrame(
            [
                {"companyid": 2, "contractid": 201, "supplierid": 1, "من تاريخ": "2026-02-01", "الي تاريخ": "2026-02-28", "القيمة خلال الفترة": 120000.0},
                {"companyid": 2, "contractid": 201, "supplierid": 3, "من تاريخ": "2026-03-01", "الي تاريخ": "2026-03-31", "القيمة خلال الفترة": 70000.0},
                {"companyid": 2, "contractid": 202, "supplierid": 2, "من تاريخ": "2025-11-01", "الي تاريخ": "2025-11-30", "القيمة خلال الفترة": 80000.0},
                {"companyid": 9, "contractid": 901, "supplierid": 1, "من تاريخ": "2025-05-01", "الي تاريخ": "2025-05-31", "القيمة خلال الفترة": 30000.0},
            ]
        ),
        "invoices": pd.DataFrame(
            [
                {
                    "contractid": 201,
                    "تاريخ إصدار المستخلص": "2026-02-15",
                    "إجمالي المستخلص شامل الضريبة": 300000.0,
                    "قيمة المستخلص قبل الخصومات": 260000.0,
                    "خصم دفعة مقدمة": 30000.0,
                    "خصم دفعة مقدمة 2": 10000.0,
                    "تامينات اجتماعية": 15000.0,
                    "صافي المستحق بعد الخصومات": 200000.0,
                },
                {
                    "contractid": 201,
                    "تاريخ إصدار المستخلص": "2026-05-10",
                    "إجمالي المستخلص شامل الضريبة": 999000.0,
                    "قيمة المستخلص قبل الخصومات": 900000.0,
                    "خصم دفعة مقدمة": 0.0,
                    "خصم دفعة مقدمة 2": 0.0,
                    "تامينات اجتماعية": 5000.0,
                    "صافي المستحق بعد الخصومات": 500000.0,
                },
                {
                    "contractid": 501,
                    "تاريخ إصدار المستخلص": "2026-03-20",
                    "إجمالي المستخلص شامل الضريبة": 400000.0,
                    "قيمة المستخلص قبل الخصومات": 350000.0,
                    "خصم دفعة مقدمة": 0.0,
                    "خصم دفعة مقدمة 2": 0.0,
                    "تامينات اجتماعية": 12000.0,
                    "صافي المستحق بعد الخصومات": 300000.0,
                },
                {
                    "contractid": 901,
                    "تاريخ إصدار المستخلص": "2025-05-15",
                    "إجمالي المستخلص شامل الضريبة": 250000.0,
                    "صافي المستحق بعد الخصومات": 50000.0,
                },
            ]
        ),
        "checks": pd.DataFrame(
            [
                {
                    "companyid": 2,
                    "contractid": 201,
                    "تاريخ الشيك": "2026-01-10",
                    "تاريخ استلام شيك": "2026-01-12",
                    "قيمة الشيك": 100000.0,
                    "الغرض من إصدار الشيك": "دفعة مقدمة",
                },
                {
                    "companyid": 2,
                    "contractid": 201,
                    "تاريخ الشيك": "2026-03-01",
                    "تاريخ استلام شيك": "2026-03-05",
                    "قيمة الشيك": 50000.0,
                    "الغرض من إصدار الشيك": "سداد مستخلص",
                },
                {
                    "companyid": 2,
                    "contractid": 201,
                    "تاريخ الشيك": "2026-03-10",
                    "تاريخ استلام شيك": "2026-03-15",
                    "قيمة الشيك": 5000.0,
                    "الغرض من إصدار الشيك": "رد تامينات اجتماعيه",
                },
                {
                    "companyid": 5,
                    "contractid": 501,
                    "تاريخ الشيك": "2026-03-18",
                    "تاريخ استلام شيك": None,
                    "قيمة الشيك": 100000.0,
                    "الغرض من إصدار الشيك": "سداد مستخلص",
                },
            ]
        ),
        "guarantees": pd.DataFrame(
            [{"contractid": 201, "تاريخ إصدار الضمان": "2025-04-01", "رابط نسخة الضمان": "https://drive.google.com/file/d/gr201/view"}]
        ),
        "certificates": pd.DataFrame(
            [
                {"companyid": 2, "contractid": 201, "تاريخ الإصدار": "2026-02-20", "قيمة التأمين": 18000.0},
                {"companyid": 2, "contractid": 201, "تاريخ الإصدار": "2025-05-01", "قيمة التأمين": 9999.0},
            ]
        ),
    }


def _executive_summary_apptest_harness() -> None:
    from pathlib import Path
    import sys
    from types import SimpleNamespace

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from reports.executive_summary import render_executive_summary_report

    class FakeQuery:
        def __init__(self, data):
            self._data = data

        def select(self, *_args):
            return self

        def execute(self):
            return SimpleNamespace(data=self._data)

    class FakeSupabase:
        def table(self, name):
            if name == "company":
                return FakeQuery(
                    [
                        {"companyid": 2, "companyname": "تطوير مصر", "factoryname": "بدر", "اخر تعديل": "2026-06-15"},
                        {"companyid": 9, "companyname": "شركة بدون مصنع", "factoryname": None, "اخر تعديل": "2026-03-10"},
                    ]
                )
            if name == "contract":
                return FakeQuery(
                    [
                        {"contractid": 201, "companyid": 2, "اسم المشروع": "CR 14 to 19", "تاريخ التعاقد": "2025-02-15", "قيمة التعاقد": 1000000.0, "رابط نسخة العقد": "https://drive.google.com/file/d/c201/view"},
                        {"contractid": 901, "companyid": 9, "اسم المشروع": "مشروع مستقل", "تاريخ التعاقد": "2024-11-01", "قيمة التعاقد": 500000.0, "رابط نسخة العقد": None},
                    ]
                )
            if name == "v_contract_summary":
                return FakeQuery(
                    [
                        {
                            "اسم المشروع": "CR 14 to 19",
                            "تاريخ التعاقد": "2025-02-15",
                            "قيمة التعاقد": 1000000.0,
                            "حجم الاعمال المنفذة": 800000.0,
                            "نسبة الاعمال المنفذة": 80.0,
                            "التحصيلات": 600000.0,
                            "المستحق صرفه": 200000.0,
                            "مواد اوليه": 200000.0,
                            "مقاولين باطن": 100000.0,
                        },
                        {
                            "اسم المشروع": "مشروع مستقل",
                            "تاريخ التعاقد": "2024-11-01",
                            "قيمة التعاقد": 500000.0,
                            "حجم الاعمال المنفذة": 250000.0,
                            "نسبة الاعمال المنفذة": 50.0,
                            "التحصيلات": 200000.0,
                            "المستحق صرفه": 50000.0,
                            "مواد اوليه": None,
                            "مقاولين باطن": None,
                        },
                    ]
                )
            if name == "invoice":
                return FakeQuery(
                    [
                        {"companyid": 2, "contractid": 201, "تاريخ إصدار المستخلص": "2026-02-15", "إجمالي المستخلص شامل الضريبة": 300000.0, "تامينات اجتماعية": 15000.0, "صافي المستحق بعد الخصومات": 200000.0},
                        {"companyid": 9, "contractid": 901, "تاريخ إصدار المستخلص": "2026-03-10", "إجمالي المستخلص شامل الضريبة": 250000.0, "صافي المستحق بعد الخصومات": 180000.0},
                    ]
                )
            if name == "checks":
                return FakeQuery(
                    [
                        {"companyid": 2, "contractid": 201, "تاريخ الشيك": "2026-01-10", "تاريخ استلام شيك": "2026-01-12", "قيمة الشيك": 100000.0, "الغرض من إصدار الشيك": "دفعة مقدمة"},
                        {"companyid": 2, "contractid": 201, "تاريخ الشيك": "2026-03-01", "تاريخ استلام شيك": "2026-03-05", "قيمة الشيك": 50000.0, "الغرض من إصدار الشيك": "سداد مستخلص"},
                    ]
                )
            if name == "social_insurance_certificate":
                return FakeQuery(
                    [{"certificateid": 1, "companyid": 2, "contractid": 201, "تاريخ الإصدار": "2026-02-20", "قيمة التأمين": 18000.0}]
                )
            if name == "supplier":
                return FakeQuery([{"supplierid": 1, "اسم المورد": "مورد ألومنيوم", "المواد الخام": "قطاعات ألومنيوم"}])
            if name == "supplier_monthly_cost":
                return FakeQuery(
                    [{"companyid": 2, "contractid": 201, "supplierid": 1, "من تاريخ": "2026-02-01", "الي تاريخ": "2026-02-28", "القيمة خلال الفترة": 120000.0}]
                )
            return FakeQuery([])

    render_executive_summary_report(FakeSupabase())


class TestExecutiveSummaryReport(unittest.TestCase):
    def test_projects_companies_factories_weighted_ratios_and_null_preservation(self) -> None:
        raw = _sample_executive_bundle()
        projects_df = build_projects_summary_df(raw)
        self.assertEqual(len(projects_df), 4)

        # Unassigned factory is preserved under explicit label rather than dropped
        self.assertIn(UNASSIGNED_FACTORY_LABEL, projects_df["اسم المصنع"].tolist())

        # Check 2026 variances and absence of removed columns/links on CR 14 to 19
        cr_row = projects_df[projects_df["اسم المشروع"] == "CR 14 to 19"].iloc[0]
        self.assertAlmostEqual(float(cr_row["فارق الأعمال 2026 (فعلي - محاسبي)"]), 150000.0)
        self.assertAlmostEqual(float(cr_row["فارق التحصيلات 2026 (فعلي - محاسبي)"]), 50000.0)
        self.assertFalse(any("رابط" in str(c) for c in projects_df.columns))
        for forbidden in FORBIDDEN_COLUMNS:
            self.assertNotIn(forbidden, projects_df.columns)

        # Companies summary preserves weighted 2026 ratios without removed columns
        companies_df = build_companies_summary_df(projects_df).set_index("اسم الشركة")
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "قيمة التعاقد"]), 4000000.0)
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "حجم الاعمال المنفذة"]), 2000000.0)
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "نسبة الاعمال المنفذة 2026"]), 37.5)
        self.assertEqual(int(companies_df.loc["تطوير مصر", "عدد المشاريع"]), 2)
        self.assertFalse(any("رابط" in str(c) for c in companies_df.columns))
        for forbidden in FORBIDDEN_COLUMNS:
            self.assertNotIn(forbidden, companies_df.columns)

        # All-NULL money metrics stay NaN rather than false zeros
        self.assertTrue(pd.isna(companies_df.loc["أوراسكوم", "المستحق صرفه من تامينات اجتماعيه"]))
        self.assertTrue(pd.isna(companies_df.loc["شركة بدون مصنع", "مواد اوليه"]))

        # Supplier breakdown + Factories summary
        sup_df = build_factory_supplier_breakdown_df(raw)
        factories_df = build_factories_summary_df(projects_df, supplier_breakdown_df=sup_df).set_index("اسم المصنع")
        self.assertIn(UNASSIGNED_FACTORY_LABEL, factories_df.index)
        self.assertIn("قطاعات ألومنيوم", str(factories_df.loc["بدر", "أكبر بند موردين"]))
        self.assertAlmostEqual(float(factories_df.loc[UNASSIGNED_FACTORY_LABEL, "قيمة التعاقد"]), 500000.0)
        self.assertFalse(any("رابط" in str(c) for c in factories_df.columns))
        for forbidden in FORBIDDEN_COLUMNS:
            self.assertNotIn(forbidden, factories_df.columns)

        # 2026 activity filter narrows down to 2026-active projects only
        proj_2026 = build_projects_summary_df(raw, only_2026_active=True)
        self.assertEqual(set(proj_2026["اسم المشروع"]), {"CR 14 to 19", "فيلات بلوم"})

        # KPIs
        kpis = compute_executive_kpis(projects_df, companies_df.reset_index(), factories_df.reset_index())
        self.assertAlmostEqual(float(kpis["contract_value"]), 6500000.0)
        self.assertAlmostEqual(float(kpis["executed_value"]), 3250000.0)
        self.assertAlmostEqual(float(kpis["collections"]), 2700000.0)

    def test_executive_excel_export_sheets_rtl_numeric_pct_and_nulls(self) -> None:
        raw = _sample_executive_bundle()
        projects_df = build_projects_summary_df(raw)
        companies_df = build_companies_summary_df(projects_df)
        sup_df = build_factory_supplier_breakdown_df(raw)
        factories_df = build_factories_summary_df(projects_df, supplier_breakdown_df=sup_df)

        xlsx = build_executive_summary_excel_bytes(projects_df, companies_df, factories_df, supplier_breakdown_df=sup_df)
        self.assertGreater(len(xlsx), 0)

        wb = load_workbook(BytesIO(xlsx), data_only=False)
        for sheet in ("ملخص المشاريع", "ملخص الشركات", "ملخص المصانع", "موردين المصانع"):
            self.assertIn(sheet, wb.sheetnames)
            self.assertTrue(wb[sheet].sheet_view.rightToLeft)
            ws_headers = [wb[sheet].cell(4, ci).value for ci in range(1, wb[sheet].max_column + 1)]
            self.assertFalse(any(h and "رابط" in str(h) for h in ws_headers))
            for forbidden in FORBIDDEN_COLUMNS:
                self.assertNotIn(forbidden, ws_headers)

        ws_proj = wb["ملخص المشاريع"]
        p_hdr = {ws_proj.cell(4, ci).value: ci for ci in range(1, ws_proj.max_column + 1)}
        row_by_proj = {ws_proj.cell(ri, p_hdr["اسم المشروع"]).value: ri for ri in range(5, 9)}
        r_fay = row_by_proj["فيلات بلوم"]
        r_tower = row_by_proj["البرج الأيقوني"]
        self.assertAlmostEqual(float(ws_proj.cell(r_fay, p_hdr["قيمة التعاقد"]).value), 3000000.0)
        self.assertEqual(ws_proj.cell(r_fay, p_hdr["قيمة التعاقد"]).number_format, EXCEL_MONEY_FORMAT)
        # Percentage column not formatted as money & totals row (row 9) leaves percentage blank
        self.assertNotEqual(ws_proj.cell(r_fay, p_hdr["نسبة الاعمال المنفذة"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertEqual(ws_proj.cell(9, 1).value, "الإجمالي")
        self.assertIsNone(ws_proj.cell(9, p_hdr["نسبة الاعمال المنفذة"]).value)
        # NULL cell stays None (البرج الأيقوني has NULL مقاولين باطن)
        self.assertIsNone(ws_proj.cell(r_tower, p_hdr["مقاولين باطن"]).value)

        ws_fac = wb["ملخص المصانع"]
        f_hdr = {ws_fac.cell(4, ci).value: ci for ci in range(1, ws_fac.max_column + 1)}
        # Totals row at row 8
        self.assertEqual(ws_fac.cell(8, 1).value, "الإجمالي")
        self.assertAlmostEqual(float(ws_fac.cell(8, f_hdr["قيمة التعاقد"]).value), 6500000.0)
        self.assertIsNone(ws_fac.cell(8, f_hdr["نسبة الاعمال المنفذة 2026"]).value)

    def test_period_year_month_projects_companies_factories_and_monthly_rollup(self) -> None:
        raw = _sample_executive_bundle()
        s_ym, e_ym = (2026, 1), (2026, 3)

        p_df = build_projects_summary_df(raw, start_ym=s_ym, end_ym=e_ym, only_active_in_period=True)
        # Only CR 14 to 19 and البرج الأيقوني are active inside Jan-Mar 2026; فيلات بلوم / مشروع مستقل had no Q1 2026 tx
        self.assertEqual(set(p_df["اسم المشروع"]), {"CR 14 to 19", "البرج الأيقوني"})
        self.assertFalse(any("رابط" in str(c) for c in p_df.columns))
        for forbidden in FORBIDDEN_COLUMNS:
            self.assertNotIn(forbidden, p_df.columns)

        cr = p_df[p_df["اسم المشروع"] == "CR 14 to 19"].iloc[0]
        # تاريخ التعاقد formatted strictly YYYY-MM (no days!)
        self.assertEqual(cr["تاريخ التعاقد"], "2025-02")
        # May 2026 invoice (999k) is excluded; Feb 2026 invoice (300k) is included
        self.assertAlmostEqual(float(cr["حجم الاعمال المنفذة"]), 300000.0)
        self.assertAlmostEqual(float(cr["نسبة الاعمال المنفذة"]), 30.0)
        self.assertAlmostEqual(float(cr["الدفعه المقدمه"]), 100000.0)
        # Checks in Q1 2026: 100k + 50k + 5k = 155k
        self.assertAlmostEqual(float(cr["التحصيلات"]), 155000.0)
        # المستحق صرفه: 200k net due - 50k سداد مستخلص = 150k
        self.assertAlmostEqual(float(cr["المستحق صرفه"]), 150000.0)
        # المستحق صرفه من تامينات اجتماعيه (companyid=2): 15k invoice - 5k رد تامينات = 10k
        self.assertAlmostEqual(float(cr["المستحق صرفه من تامينات اجتماعيه"]), 10000.0)
        # المتبقي من دفعات المقدمه: 100k - (30k + 10k) = 60k
        self.assertAlmostEqual(float(cr["المتبقي من دفعات المقدمه"]), 60000.0)
        self.assertAlmostEqual(float(cr["مصروفات تامينات اجتماعية"]), 18000.0)
        self.assertAlmostEqual(float(cr["مواد اوليه"]), 120000.0)
        self.assertAlmostEqual(float(cr["مقاولين باطن"]), 70000.0)

        # Non-companyid=2 keeps NULL المستحق صرفه من تامينات اجتماعيه
        tower = p_df[p_df["اسم المشروع"] == "البرج الأيقوني"].iloc[0]
        self.assertTrue(pd.isna(tower["المستحق صرفه من تامينات اجتماعيه"]))
        self.assertAlmostEqual(float(tower["المستحق صرفه"]), 200000.0)

        # Reversed range auto-swaps cleanly
        p_swapped = build_projects_summary_df(raw, start_ym=e_ym, end_ym=s_ym, only_active_in_period=True)
        self.assertEqual(len(p_swapped), len(p_df))

        # Companies & Factories in period mode
        c_df = build_companies_summary_df(p_df)
        sup_df = build_factory_supplier_breakdown_df(raw, start_ym=s_ym, end_ym=e_ym)
        f_df = build_factories_summary_df(p_df, supplier_breakdown_df=sup_df)
        self.assertEqual(len(c_df), 2)
        self.assertEqual(len(f_df), 2)
        self.assertNotIn("قيمة 2026", sup_df.columns)

        # Monthly rollup
        m_df = build_monthly_summary_df(raw, start_ym=s_ym, end_ym=e_ym)
        self.assertEqual(m_df["السنة"].tolist(), [2026, 2026, 2026])
        self.assertEqual(m_df["الشهر"].tolist(), ["01 - يناير", "02 - فبراير", "03 - مارس"])
        m_feb = m_df[m_df["الشهر"] == "02 - فبراير"].iloc[0]
        self.assertAlmostEqual(float(m_feb["حجم الاعمال المنفذة"]), 300000.0)
        self.assertAlmostEqual(float(m_feb["مصروفات تامينات اجتماعية"]), 18000.0)
        self.assertAlmostEqual(float(m_feb["مواد اوليه"]), 120000.0)
        m_mar = m_df[m_df["الشهر"] == "03 - مارس"].iloc[0]
        self.assertAlmostEqual(float(m_mar["حجم الاعمال المنفذة"]), 400000.0)
        self.assertAlmostEqual(float(m_mar["مقاولين باطن"]), 70000.0)
        self.assertAlmostEqual(float(m_mar["المستحق صرفه من تامينات اجتماعيه"]), -5000.0)

        # Period label has no day digits
        p_lbl = format_period_label(s_ym, e_ym)
        self.assertEqual(p_lbl, "يناير 2026 ← مارس 2026 (3 شهور)")

        # Multi-sheet Excel includes الملخص الشهري with RTL and unsummed السنة
        xlsx = build_executive_summary_excel_bytes(
            p_df,
            c_df,
            f_df,
            supplier_breakdown_df=sup_df,
            monthly_df=m_df,
            period_label=p_lbl,
        )
        wb = load_workbook(BytesIO(xlsx), data_only=False)
        self.assertIn("الملخص الشهري", wb.sheetnames)
        ws_mon = wb["الملخص الشهري"]
        self.assertTrue(ws_mon.sheet_view.rightToLeft)
        m_hdr = {ws_mon.cell(4, ci).value: ci for ci in range(1, ws_mon.max_column + 1)}
        self.assertEqual(int(ws_mon.cell(5, m_hdr["السنة"]).value), 2026)
        self.assertAlmostEqual(float(ws_mon.cell(8, m_hdr["حجم الاعمال المنفذة"]).value), 700000.0)
        self.assertEqual(ws_mon.cell(8, m_hdr["حجم الاعمال المنفذة"]).number_format, EXCEL_MONEY_FORMAT)

    def test_render_executive_summary_levels_in_apptest(self) -> None:
        at = AppTest.from_function(_executive_summary_apptest_harness).run(timeout=25)
        self.assertFalse(at.exception, f"Executive summary initial AppTest raised: {at.exception}")
        # Never renders day-based date_input widgets
        self.assertEqual(len(at.date_input), 0)
        projects_md = " ".join(m.value for m in at.markdown)
        self.assertIn("الملخص التنفيذي الشامل", projects_md)
        self.assertIn("الفترة المختارة:", projects_md)
        for text in FORBIDDEN_TEXTS:
            self.assertNotIn(text, projects_md)

        def _find_level_widget(app_test):
            return (
                next((w for w in getattr(app_test, "button_group", []) if w.key == "ex_level_view"), None)
                or next((w for w in getattr(app_test, "segmented_control", []) if w.key == "ex_level_view"), None)
                or next((w for w in app_test.radio if w.key == "ex_level_view"), None)
            )

        def _select_level(app_test, val: str):
            w = _find_level_widget(app_test)
            self.assertIsNotNone(w)
            target = [val] if getattr(w, "type", "") == "button_group" else val
            return w.set_value(target).run(timeout=25)

        at = _select_level(at, "companies")
        self.assertFalse(at.exception, f"Companies level AppTest raised: {at.exception}")
        companies_md = " ".join(m.value for m in at.markdown)
        self.assertIn("بطاقات تركيز الشركات", companies_md)
        for text in FORBIDDEN_TEXTS:
            self.assertNotIn(text, companies_md)

        at = _select_level(at, "factories")
        self.assertFalse(at.exception, f"Factories level AppTest raised: {at.exception}")
        factories_md = " ".join(m.value for m in at.markdown)
        self.assertIn("لقطة عمليات المصانع", factories_md)
        self.assertIn(UNASSIGNED_FACTORY_LABEL, factories_md)
        for text in FORBIDDEN_TEXTS:
            self.assertNotIn(text, factories_md)

        at = _select_level(at, "monthly")
        self.assertFalse(at.exception, f"Monthly level AppTest raised: {at.exception}")
        monthly_md = " ".join(m.value for m in at.markdown)
        self.assertIn("الملخص الشهري خلال الفترة المختارة", monthly_md)
        for text in FORBIDDEN_TEXTS:
            self.assertNotIn(text, monthly_md)


if __name__ == "__main__":
    unittest.main()
