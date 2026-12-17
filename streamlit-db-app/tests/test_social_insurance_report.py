"""Unit and AppTest suite for the Social Insurance report and factory header helper."""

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

from db.connection import fetch_company_factory_name
from reports.social_insurance import (
    build_certificates_detail_df,
    build_company_only_expenses_df,
    build_company_project_expenses_df,
    build_social_insurance_checks_df,
    build_social_insurance_excel_bytes,
    compute_social_insurance_kpis,
    is_social_insurance_check_purpose,
    prepare_social_insurance_datasets,
)
from utils.money_format import EXCEL_MONEY_FORMAT


def _sample_social_insurance_bundle() -> dict[str, pd.DataFrame]:
    return {
        "companies": pd.DataFrame(
            [
                {"companyid": 2, "companyname": "تطوير مصر", "factoryname": "بدر"},
                {"companyid": 5, "companyname": "أوراسكوم", "factoryname": "التجمع"},
            ]
        ),
        "contracts": pd.DataFrame(
            [
                {"contractid": 201, "companyid": 2, "اسم المشروع": "CR 14 to 19 بلوم فيلدز"},
                {"contractid": 202, "companyid": 2, "اسم المشروع": "فيلات بلوم"},
                {"contractid": 501, "companyid": 5, "اسم المشروع": "البرج الأيقوني"},
            ]
        ),
        "certificates": pd.DataFrame(
            [
                {
                    "id": 1,
                    "companyid": 2,
                    "contractid": 202,
                    "تاريخ الإصدار": "2026-03-10",
                    "رقم الملف": "F-202",
                    "اسم الشهادة": "شهادة فيلات",
                    "قيمة التأمين": 120000.0,
                    "رابط شهادة تامينات": None,
                },
                {
                    "id": 2,
                    "companyid": 2,
                    "contractid": 201,
                    "تاريخ الإصدار": "2025-02-15",
                    "رقم الملف": "F-201",
                    "اسم الشهادة": "شهادة CR",
                    "قيمة التأمين": 250000.5,
                    "رابط شهادة تامينات": "https://drive.google.com/file/d/si201/view",
                },
                {
                    "id": 3,
                    "companyid": 5,
                    "contractid": 501,
                    "تاريخ الإصدار": "2026-05-01",
                    "رقم الملف": "F-501",
                    "اسم الشهادة": "شهادة أوراسكوم",
                    "قيمة التأمين": None,
                    "رابط شهادة تامينات": "https://drive.google.com/file/d/si501/view",
                },
            ]
        ),
        "contract_summary": pd.DataFrame(
            [
                {
                    "اسم المشروع": "CR 14 to 19 بلوم فيلدز",
                    "مصروفات تامينات اجتماعية": 400000.0,
                    "مصروفات تامينات اجتماعية 2026": 150000.0,
                    "المستحق صرفه من تامينات اجتماعيه": 90000.0,
                },
                {
                    "اسم المشروع": "فيلات بلوم",
                    "مصروفات تامينات اجتماعية": 200000.0,
                    "مصروفات تامينات اجتماعية 2026": 100000.0,
                    "المستحق صرفه من تامينات اجتماعيه": None,
                },
                {
                    "اسم المشروع": "البرج الأيقوني",
                    "مصروفات تامينات اجتماعية": 300000.0,
                    "مصروفات تامينات اجتماعية 2026": 300000.0,
                    "المستحق صرفه من تامينات اجتماعيه": None,
                },
            ]
        ),
        "invoices": pd.DataFrame(
            [
                {
                    "companyid": 2,
                    "contractid": 201,
                    "تاريخ إصدار المستخلص": "2026-02-01",
                    "تامينات اجتماعية": 45000.0,
                },
                {
                    "companyid": 2,
                    "contractid": 202,
                    "تاريخ إصدار المستخلص": "2026-04-01",
                    "تامينات اجتماعية": 15000.0,
                },
                {
                    "companyid": 5,
                    "contractid": 501,
                    "تاريخ إصدار المستخلص": "2026-06-01",
                    "تامينات اجتماعية": None,
                },
            ]
        ),
        "checks": pd.DataFrame(
            [
                {
                    "companyid": 2,
                    "contractid": 201,
                    "رقم الشيك": "CHK-901",
                    "تاريخ الشيك": "2026-03-15",
                    "تاريخ استلام شيك": "2026-03-18",
                    "البنك": "NBE",
                    "قيمة الشيك": 30000.0,
                    "الغرض من إصدار الشيك": "رد تأمينات اجتماعية",
                },
                {
                    "companyid": 2,
                    "contractid": 201,
                    "رقم الشيك": "CHK-902",
                    "تاريخ الشيك": "2026-03-20",
                    "تاريخ استلام شيك": "2026-03-21",
                    "البنك": "NBE",
                    "قيمة الشيك": 999999.0,
                    "الغرض من إصدار الشيك": "سداد مستخلص",
                },
            ]
        ),
        "financial_flow": pd.DataFrame(),
    }


def _social_insurance_apptest_harness() -> None:
    from pathlib import Path
    import sys
    from types import SimpleNamespace

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from reports.social_insurance import render_social_insurance_report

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
                return FakeQuery([{"companyid": 2, "companyname": "تطوير مصر", "factoryname": "بدر"}])
            if name == "contract":
                return FakeQuery([{"contractid": 201, "companyid": 2, "اسم المشروع": "CR 14 to 19 بلوم فيلدز"}])
            if name == "social_insurance_certificate":
                return FakeQuery(
                    [
                        {
                            "companyid": 2,
                            "contractid": 201,
                            "تاريخ الإصدار": "2026-02-15",
                            "رقم الملف": "F-201",
                            "اسم الشهادة": "شهادة CR",
                            "قيمة التأمين": 250000.0,
                            "رابط شهادة تامينات": "https://drive.google.com/file/d/si201/view",
                        }
                    ]
                )
            if name == "v_contract_summary":
                return FakeQuery(
                    [
                        {
                            "اسم المشروع": "CR 14 to 19 بلوم فيلدز",
                            "مصروفات تامينات اجتماعية": 400000.0,
                            "مصروفات تامينات اجتماعية 2026": 150000.0,
                            "المستحق صرفه من تامينات اجتماعيه": 90000.0,
                        }
                    ]
                )
            return FakeQuery([])

    render_social_insurance_report(FakeSupabase())


class TestSocialInsuranceReport(unittest.TestCase):
    def test_fetch_company_factory_name_resolves_factory(self) -> None:
        class FakeQuery:
            def __init__(self, data):
                self._data = data

            def select(self, *_args):
                return self

            def eq(self, *_args):
                return self

            def limit(self, *_args):
                return self

            def execute(self):
                return SimpleNamespace(data=self._data)

        class FakeSupabase:
            def table(self, _name):
                return FakeQuery([{"factoryname": " بدر "}])

        self.assertEqual(fetch_company_factory_name(FakeSupabase(), "تطوير مصر"), "بدر")
        self.assertIsNone(fetch_company_factory_name(None, "تطوير مصر"))

    def test_datasets_aggregations_sorting_nulls_and_filters(self) -> None:
        self.assertTrue(is_social_insurance_check_purpose("رد تأمينات اجتماعية"))
        self.assertTrue(is_social_insurance_check_purpose("رد تامينات اجتماعيه"))
        self.assertFalse(is_social_insurance_check_purpose("سداد مستخلص"))

        raw = _sample_social_insurance_bundle()
        ds = prepare_social_insurance_datasets(raw)

        # Certificates sorted by المصنع -> الشركة -> المشروع -> تاريخ الإصدار
        cert_df = build_certificates_detail_df(ds)
        self.assertEqual(cert_df["اسم المصنع"].tolist(), ["التجمع", "بدر", "بدر"])
        self.assertEqual(cert_df["اسم الشركة"].tolist(), ["أوراسكوم", "تطوير مصر", "تطوير مصر"])
        self.assertEqual(cert_df["اسم المشروع"].tolist(), ["البرج الأيقوني", "CR 14 to 19 بلوم فيلدز", "فيلات بلوم"])
        self.assertTrue(pd.isna(cert_df.loc[0, "قيمة التأمين"]))

        # Per company & project table
        proj_df = build_company_project_expenses_df(ds)
        self.assertEqual(len(proj_df), 3)
        proj_map = proj_df.set_index("اسم المشروع")
        self.assertAlmostEqual(float(proj_map.loc["CR 14 to 19 بلوم فيلدز", "مصروفات تامينات اجتماعية"]), 400000.0)
        self.assertAlmostEqual(float(proj_map.loc["CR 14 to 19 بلوم فيلدز", "رد تامينات اجتماعيه (شيكات)"]), 30000.0)
        self.assertAlmostEqual(float(proj_map.loc["CR 14 to 19 بلوم فيلدز", "المستحق صرفه من تامينات اجتماعيه"]), 90000.0)
        # All-NULL metrics remain NaN rather than false 0
        self.assertTrue(pd.isna(proj_map.loc["البرج الأيقوني", "المستحق صرفه من تامينات اجتماعيه"]))
        self.assertTrue(pd.isna(proj_map.loc["البرج الأيقوني", "تامينات اجتماعية"]))

        # Company-only rollup sums projects per company and preserves NULL
        comp_df = build_company_only_expenses_df(proj_df).set_index("اسم الشركة")
        self.assertAlmostEqual(float(comp_df.loc["تطوير مصر", "قيمة التأمين"]), 370000.5)
        self.assertAlmostEqual(float(comp_df.loc["تطوير مصر", "مصروفات تامينات اجتماعية"]), 600000.0)
        self.assertAlmostEqual(float(comp_df.loc["تطوير مصر", "مصروفات تامينات اجتماعية 2026"]), 250000.0)
        self.assertAlmostEqual(float(comp_df.loc["تطوير مصر", "تامينات اجتماعية"]), 60000.0)
        self.assertAlmostEqual(float(comp_df.loc["تطوير مصر", "رد تامينات اجتماعيه (شيكات)"]), 30000.0)
        self.assertEqual(int(comp_df.loc["تطوير مصر", "عدد المشاريع"]), 2)
        self.assertTrue(pd.isna(comp_df.loc["أوراسكوم", "قيمة التأمين"]))

        # Checks exclude non-insurance checks ("سداد مستخلص")
        chk_df = build_social_insurance_checks_df(ds)
        self.assertEqual(chk_df["رقم الشيك"].tolist(), ["CHK-901"])

        # KPIs preserve totals accurately
        kpis = compute_social_insurance_kpis(proj_df, cert_df)
        self.assertEqual(kpis["certificates_count"], 3)
        self.assertAlmostEqual(kpis["certificate_value_total"], 370000.5)
        self.assertAlmostEqual(kpis["expenses_total"], 900000.0)
        self.assertAlmostEqual(kpis["expenses_2026_total"], 550000.0)

        # Filters: year=2026, search_query="F-201", only_with_link
        ds_2026 = prepare_social_insurance_datasets(raw, factory_name="بدر", year_filter=2026)
        self.assertEqual(build_certificates_detail_df(ds_2026)["رقم الملف"].tolist(), ["F-202"])

        ds_file = prepare_social_insurance_datasets(raw, search_query="F-201", only_with_link=True)
        self.assertEqual(build_certificates_detail_df(ds_file)["رقم الملف"].tolist(), ["F-201"])

        # Issue date sorting options
        cert_desc = build_certificates_detail_df(ds, sort_mode="date_desc")
        self.assertEqual(cert_desc["تاريخ الإصدار"].tolist(), ["2026-05-01", "2026-03-10", "2025-02-15"])
        cert_asc = build_certificates_detail_df(ds, sort_mode="date_asc")
        self.assertEqual(cert_asc["تاريخ الإصدار"].tolist(), ["2025-02-15", "2026-03-10", "2026-05-01"])

    def test_excel_export_is_rtl_numeric_with_links_and_nulls(self) -> None:
        ds = prepare_social_insurance_datasets(_sample_social_insurance_bundle())
        proj_df = build_company_project_expenses_df(ds)
        comp_df = build_company_only_expenses_df(proj_df)
        cert_df = build_certificates_detail_df(ds)
        chk_df = build_social_insurance_checks_df(ds)

        xlsx = build_social_insurance_excel_bytes(proj_df, comp_df, cert_df, checks_df=chk_df)
        self.assertGreater(len(xlsx), 0)

        wb = load_workbook(BytesIO(xlsx), data_only=False)
        for sheet in ("مصروفات كل شركة ومشروع", "مصروفات كل شركة", "كل شهادات التأمينات", "شيكات رد التأمينات"):
            self.assertIn(sheet, wb.sheetnames)
            self.assertTrue(wb[sheet].sheet_view.rightToLeft)

        ws_proj = wb["مصروفات كل شركة ومشروع"]
        proj_headers = {ws_proj.cell(4, ci).value: ci for ci in range(1, ws_proj.max_column + 1)}
        # Row 5 is البرج الأيقوني where المستحق صرفه is None
        self.assertIsNone(ws_proj.cell(5, proj_headers["المستحق صرفه من تامينات اجتماعيه"]).value)
        # Numeric expense cell uses Excel money format
        exp_cell = ws_proj.cell(5, proj_headers["مصروفات تامينات اجتماعية"])
        self.assertAlmostEqual(float(exp_cell.value), 300000.0)
        self.assertEqual(exp_cell.number_format, EXCEL_MONEY_FORMAT)
        # Totals row at row 8
        self.assertEqual(ws_proj.cell(8, 1).value, "الإجمالي")
        self.assertAlmostEqual(float(ws_proj.cell(8, proj_headers["مصروفات تامينات اجتماعية"]).value), 900000.0)

        ws_cert = wb["كل شهادات التأمينات"]
        cert_headers = {ws_cert.cell(4, ci).value: ci for ci in range(1, ws_cert.max_column + 1)}
        link_ci = cert_headers["رابط شهادة تامينات"]
        self.assertEqual(ws_cert.cell(5, link_ci).hyperlink.target, "https://drive.google.com/file/d/si501/view")
        self.assertIsNone(ws_cert.cell(5, cert_headers["قيمة التأمين"]).value)
        self.assertIsNone(ws_cert.cell(7, link_ci).value)

    def test_render_social_insurance_report_in_apptest(self) -> None:
        at = AppTest.from_function(_social_insurance_apptest_harness).run(timeout=25)
        self.assertFalse(at.exception, f"Social insurance AppTest raised: {at.exception}")
        rendered_md = " ".join(m.value for m in at.markdown)
        self.assertIn("تقرير التأمينات الاجتماعية", rendered_md)
        self.assertIn("كل بيانات شهادات التأمينات", rendered_md)
        self.assertIn("250,000.00", rendered_md)
        self.assertNotIn("مصروفات التأمينات — لكل شركة لوحدها", rendered_md)
        self.assertNotIn("مصروفات التأمينات — لكل شركة وكل مشروع", rendered_md)
        self.assertNotIn("مرتبة حسب المصنع والشركة والمشروع", rendered_md)
        self.assertNotIn("المستحق صرفه من تامينات اجتماعيه", rendered_md)
        self.assertNotIn("رد تامينات اجتماعيه (شيكات)", rendered_md)
        self.assertNotIn("خصم تأمينات بالمستخلصات", rendered_md)
        select_labels = [sb.label for sb in at.selectbox]
        self.assertIn("ترتيب الجدول", select_labels)


if __name__ == "__main__":
    unittest.main()
