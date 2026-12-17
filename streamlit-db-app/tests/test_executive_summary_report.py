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
    build_projects_summary_df,
    compute_executive_kpis,
    compute_project_insight_flags,
)
from utils.money_format import EXCEL_MONEY_FORMAT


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
            ]
        ),
        "supplier_costs": pd.DataFrame(
            [
                {"companyid": 2, "contractid": 201, "supplierid": 1, "من تاريخ": "2026-02-01", "الي تاريخ": "2026-02-28", "القيمة خلال الفترة": 120000.0},
                {"companyid": 2, "contractid": 202, "supplierid": 2, "من تاريخ": "2025-11-01", "الي تاريخ": "2025-11-30", "القيمة خلال الفترة": 80000.0},
                {"companyid": 9, "contractid": 901, "supplierid": 1, "من تاريخ": "2025-05-01", "الي تاريخ": "2025-05-31", "القيمة خلال الفترة": 30000.0},
            ]
        ),
        "invoices": pd.DataFrame(
            [{"contractid": 201, "تاريخ إصدار المستخلص": "2026-03-01", "رابط نسخة المستخلص": "https://drive.google.com/file/d/inv201/view"}]
        ),
        "checks": pd.DataFrame(
            [{"contractid": 201, "تاريخ الشيك": "2026-03-15", "رابط نسخة الشيك": "https://drive.google.com/file/d/chk201/view"}]
        ),
        "guarantees": pd.DataFrame(
            [{"contractid": 201, "تاريخ إصدار الضمان": "2025-04-01", "رابط نسخة الضمان": "https://drive.google.com/file/d/gr201/view"}]
        ),
        "certificates": pd.DataFrame(
            [{"contractid": 201, "تاريخ الإصدار": "2025-05-01", "رابط شهادة تامينات": "https://drive.google.com/file/d/si201/view"}]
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
            return FakeQuery([])

    render_executive_summary_report(FakeSupabase())


class TestExecutiveSummaryReport(unittest.TestCase):
    def test_projects_companies_factories_weighted_ratios_and_null_preservation(self) -> None:
        raw = _sample_executive_bundle()
        projects_df = build_projects_summary_df(raw)
        self.assertEqual(len(projects_df), 4)

        # Unassigned factory is preserved under explicit label rather than dropped
        self.assertIn(UNASSIGNED_FACTORY_LABEL, projects_df["اسم المصنع"].tolist())

        # Check derived insights & direct cost calculations on CR 14 to 19
        cr_row = projects_df[projects_df["اسم المشروع"] == "CR 14 to 19"].iloc[0]
        self.assertAlmostEqual(float(cr_row["فجوة التحصيل عن الأعمال"]), 200000.0)
        self.assertAlmostEqual(float(cr_row["فارق الأعمال 2026 (فعلي - محاسبي)"]), 150000.0)
        self.assertAlmostEqual(float(cr_row["فارق التحصيلات 2026 (فعلي - محاسبي)"]), 50000.0)
        self.assertAlmostEqual(float(cr_row["إجمالي التكاليف المباشرة"]), 300000.0)
        self.assertAlmostEqual(float(cr_row["نسبة التكاليف المباشرة %"]), 37.5)
        self.assertEqual(cr_row["رابط نسخة العقد"], "https://drive.google.com/file/d/c201/view")
        self.assertEqual(cr_row["رابط نسخة المستخلص"], "https://drive.google.com/file/d/inv201/view")
        self.assertEqual(cr_row["رابط نسخة الشيك"], "https://drive.google.com/file/d/chk201/view")
        self.assertEqual(cr_row["رابط نسخة الضمان"], "https://drive.google.com/file/d/gr201/view")
        self.assertEqual(cr_row["رابط شهادة تامينات"], "https://drive.google.com/file/d/si201/view")

        # Companies summary uses weighted ratios (not 80% + 40% = 120%!)
        companies_df = build_companies_summary_df(projects_df).set_index("اسم الشركة")
        # تطوير مصر: contract=4,000,000; executed=2,000,000 -> weighted execution = 50.0%
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "قيمة التعاقد"]), 4000000.0)
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "حجم الاعمال المنفذة"]), 2000000.0)
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "نسبة التنفيذ المرجحة %"]), 50.0)
        self.assertAlmostEqual(float(companies_df.loc["تطوير مصر", "نسبة التحصيل %"]), 80.0)
        self.assertEqual(companies_df.loc["تطوير مصر", "أكبر مشروع"], "فيلات بلوم")
        self.assertEqual(companies_df.loc["تطوير مصر", "آخر تعديل"], "2026-06-15")
        self.assertEqual(int(companies_df.loc["تطوير مصر", "عدد المشاريع"]), 2)

        # All-NULL money metrics stay NaN rather than false zeros
        self.assertTrue(pd.isna(companies_df.loc["أوراسكوم", "المستحق صرفه من تامينات اجتماعيه"]))
        self.assertTrue(pd.isna(companies_df.loc["شركة بدون مصنع", "إجمالي التكاليف المباشرة"]))

        # Supplier breakdown + Factories summary
        sup_df = build_factory_supplier_breakdown_df(raw)
        factories_df = build_factories_summary_df(projects_df, supplier_breakdown_df=sup_df).set_index("اسم المصنع")
        self.assertIn(UNASSIGNED_FACTORY_LABEL, factories_df.index)
        self.assertIn("قطاعات ألومنيوم", str(factories_df.loc["بدر", "أكبر بند موردين"]))
        self.assertAlmostEqual(float(factories_df.loc[UNASSIGNED_FACTORY_LABEL, "قيمة التعاقد"]), 500000.0)

        # 2026 activity filter narrows down to 2026-active projects only
        proj_2026 = build_projects_summary_df(raw, only_2026_active=True)
        self.assertEqual(set(proj_2026["اسم المشروع"]), {"CR 14 to 19", "فيلات بلوم"})

        # KPIs & Insight flags
        kpis = compute_executive_kpis(projects_df, companies_df.reset_index(), factories_df.reset_index())
        self.assertAlmostEqual(float(kpis["contract_value"]), 6500000.0)
        self.assertAlmostEqual(float(kpis["executed_value"]), 3250000.0)
        self.assertAlmostEqual(float(kpis["execution_pct"]), 50.0)

        flags = compute_project_insight_flags(projects_df)
        self.assertGreaterEqual(len(flags), 3)

    def test_executive_excel_export_sheets_rtl_numeric_pct_links_and_nulls(self) -> None:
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

        ws_proj = wb["ملخص المشاريع"]
        p_hdr = {ws_proj.cell(4, ci).value: ci for ci in range(1, ws_proj.max_column + 1)}
        row_by_proj = {ws_proj.cell(ri, p_hdr["اسم المشروع"]).value: ri for ri in range(5, 9)}
        r_fay = row_by_proj["فيلات بلوم"]
        r_cr = row_by_proj["CR 14 to 19"]
        r_tower = row_by_proj["البرج الأيقوني"]
        self.assertAlmostEqual(float(ws_proj.cell(r_fay, p_hdr["قيمة التعاقد"]).value), 3000000.0)
        self.assertEqual(ws_proj.cell(r_fay, p_hdr["قيمة التعاقد"]).number_format, EXCEL_MONEY_FORMAT)
        # Percentage column not formatted as money & totals row (row 9) leaves percentage blank
        self.assertNotEqual(ws_proj.cell(r_fay, p_hdr["نسبة الاعمال المنفذة"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertEqual(ws_proj.cell(9, 1).value, "الإجمالي")
        self.assertIsNone(ws_proj.cell(9, p_hdr["نسبة الاعمال المنفذة"]).value)
        # NULL cell stays None (البرج الأيقوني has NULL مقاولين باطن)
        self.assertIsNone(ws_proj.cell(r_tower, p_hdr["مقاولين باطن"]).value)
        # Clickable hyperlinks on CR 14 to 19
        self.assertEqual(ws_proj.cell(r_cr, p_hdr["رابط نسخة العقد"]).hyperlink.target, "https://drive.google.com/file/d/c201/view")
        self.assertEqual(ws_proj.cell(r_cr, p_hdr["رابط نسخة المستخلص"]).hyperlink.target, "https://drive.google.com/file/d/inv201/view")
        self.assertEqual(ws_proj.cell(r_cr, p_hdr["رابط نسخة الشيك"]).hyperlink.target, "https://drive.google.com/file/d/chk201/view")
        self.assertEqual(ws_proj.cell(r_cr, p_hdr["رابط نسخة الضمان"]).hyperlink.target, "https://drive.google.com/file/d/gr201/view")
        self.assertEqual(ws_proj.cell(r_cr, p_hdr["رابط شهادة تامينات"]).hyperlink.target, "https://drive.google.com/file/d/si201/view")

        ws_fac = wb["ملخص المصانع"]
        f_hdr = {ws_fac.cell(4, ci).value: ci for ci in range(1, ws_fac.max_column + 1)}
        # Totals row at row 8
        self.assertEqual(ws_fac.cell(8, 1).value, "الإجمالي")
        self.assertAlmostEqual(float(ws_fac.cell(8, f_hdr["قيمة التعاقد"]).value), 6500000.0)
        self.assertIsNone(ws_fac.cell(8, f_hdr["نسبة التنفيذ المرجحة %"]).value)

    def test_render_executive_summary_levels_in_apptest(self) -> None:
        at = AppTest.from_function(_executive_summary_apptest_harness).run(timeout=25)
        self.assertFalse(at.exception, f"Executive summary initial AppTest raised: {at.exception}")
        self.assertIn("الملخص التنفيذي الشامل", " ".join(m.value for m in at.markdown))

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
        self.assertIn("بطاقات تركيز الشركات", " ".join(m.value for m in at.markdown))

        at = _select_level(at, "factories")
        self.assertFalse(at.exception, f"Factories level AppTest raised: {at.exception}")
        factories_md = " ".join(m.value for m in at.markdown)
        self.assertIn("لقطة عمليات المصانع", factories_md)
        self.assertIn(UNASSIGNED_FACTORY_LABEL, factories_md)


if __name__ == "__main__":
    unittest.main()
