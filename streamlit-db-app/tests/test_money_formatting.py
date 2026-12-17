"""Tests for numeric-preserving thousands comma formatting across UI, helpers, and Excel exports."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
import sys
import unittest

import numpy as np
from openpyxl import load_workbook
import pandas as pd
from streamlit.testing.v1 import AppTest

PROJECT_SRC = Path(__file__).resolve().parents[1] / "src"
if str(PROJECT_SRC) not in sys.path:
    sys.path.insert(0, str(PROJECT_SRC))

from utils.data_helpers import prepare_contract_values_dataframe, prepare_invoice_dataframe
from utils.money_format import (
    EXCEL_MONEY_FORMAT,
    build_money_column_config,
    coerce_money_columns,
    is_money_column,
    is_percentage_column,
    prepare_money_display_dataframe,
)
from reports.checks import _prepare_display_dataframe as _checks_prepare_df, _to_excel_bytes as _checks_excel_bytes
from reports.contract_values import _excel_bytes as _contract_values_excel_bytes
from reports.invoices import _to_excel_bytes as _invoice_excel_bytes


INVOICE_18_MONEY_COLUMNS = (
    "إجمالي المستخلص شامل الضريبة",
    "قيمة المستخلص قبل الخصومات",
    "ضريبة قيمة مضافة",
    "تأمين ابتدائي",
    "تأمين نهائي",
    "(ضريبة خصم % 1) خصم منبع",
    "دمغة هندسية",
    "خصم دفعة مقدمة",
    "خصم دفعة مقدمة 2",
    "خصومات موقع",
    "تامينات اجتماعية",
    "عمالة غير منتظمة",
    "استهلاك استشاري و مالي",
    "خصم تعاقدي",
    "دمغة اتحاد وتشيد",
    "ضرائب عامة",
    "اجمالي خصومات",
    "صافي المستحق بعد الخصومات",
)

ALL_REQUESTED_MONEY_COLUMNS = (
    # contract
    "قيمة التعاقد",
    "قيمه التعاقد شامله الضريبه",
    # checks
    "قيمة الشيك",
    # guarantee
    "قيمة خطاب الضمان الحالية",
    "قيمه ما تم تخفيضه في خطاب ضمان",
    # social_insurance_certificate
    "قيمة التأمين",
    # invoice
    *INVOICE_18_MONEY_COLUMNS,
    "(ضريبة خصم %1) خصم منبع",
    # supplier_monthly_cost
    "القيمة خلال الفترة",
    # v_financial_flow additions
    "المتبقي",
    "المستحق صرفه من تامينات اجتماعيه",
    # v_contract_summary
    "حجم الاعمال المنفذة",
    "الدفعه المقدمه",
    "التحصيلات",
    "المستحق صرفه",
    "المتبقي من دفعات المقدمه",
    "التحصيلات 2026",
    "حجم الاعمال المنفذة 2026",
    "حجم الاعمال المنفذة الفعليه 2026",
    "التحصيلات الفعليه 2026",
    "مصروفات تامينات اجتماعية",
    "مصروفات تامينات اجتماعية 2026",
    "مواد اوليه",
    "مواد اوليه 2026",
    "مقاولين باطن",
    "مقاولين باطن 2026",
)


def _selectable_money_apptest() -> None:
    from pathlib import Path
    import sys
    import pandas as pd

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from components.selectable_dataframe import render_selectable_dataframe

    df = pd.DataFrame(
        {
            "التاريخ": ["2026-01-10", "2026-02-15"],
            "إجمالي المستخلص شامل الضريبة": [1250000.5, None],
            "(ضريبة خصم % 1) خصم منبع": ["12,500.00", 5000],
            "قيمة الشيك": [300000.0, 450000.25],
            "قيمه التعاقد شامله الضريبه": ["1500000", "نعم"],
        }
    )
    render_selectable_dataframe(df, key="test_money_grid", hide_index=True)


class TestMoneyFormattingHelpers(unittest.TestCase):
    def test_requested_money_columns_and_exclusions(self) -> None:
        for col in ALL_REQUESTED_MONEY_COLUMNS:
            self.assertTrue(is_money_column(col), f"Expected money column: {col}")
            self.assertFalse(is_percentage_column(col), f"Money column misclassified as pct: {col}")

        non_money_or_pct = (
            "نسبة الاعمال المنفذة",
            "نسبة الاعمال المنفذة 2026",
            "نسبة الاعمال المنفذة الفعليه 2026",
            "نسبة التخفيض %",
            "رقم الشيك",
            "السنة_المالية_المحاسبية",
        )
        for col in non_money_or_pct:
            self.assertFalse(is_money_column(col), f"Expected non-money column: {col}")

        for pct_col in ("نسبة الاعمال المنفذة", "نسبة الاعمال المنفذة 2026", "نسبة الاعمال المنفذة الفعليه 2026", "نسبة التخفيض %"):
            self.assertTrue(is_percentage_column(pct_col), f"Expected percentage column: {pct_col}")

    def test_prepare_display_dataframe_and_column_config(self) -> None:
        df_numeric_mixed = pd.DataFrame(
            {
                "قيمة التعاقد": ["1250000", None, "250,000.75"],
                "قيمه التعاقد شامله الضريبه": ["1500000", None, "2,500,000.50"],
                "رقم الشيك": ["001234", "005678", None],
            }
        )
        disp = prepare_money_display_dataframe(df_numeric_mixed)
        self.assertTrue(pd.api.types.is_numeric_dtype(disp["قيمة التعاقد"]))
        self.assertTrue(pd.isna(disp.loc[1, "قيمة التعاقد"]))
        self.assertAlmostEqual(float(disp.loc[2, "قيمة التعاقد"]), 250000.75)

        self.assertTrue(pd.api.types.is_numeric_dtype(disp["قيمه التعاقد شامله الضريبه"]))
        self.assertTrue(pd.isna(disp.loc[1, "قيمه التعاقد شامله الضريبه"]))
        self.assertAlmostEqual(float(disp.loc[2, "قيمه التعاقد شامله الضريبه"]), 2500000.50)

        col_cfg = build_money_column_config(disp)
        self.assertEqual(col_cfg["قيمة التعاقد"]["type_config"]["format"], "localized")
        self.assertEqual(col_cfg["قيمه التعاقد شامله الضريبه"]["type_config"]["format"], "localized")
        self.assertNotIn("رقم الشيك", col_cfg)

        # Sorting stays strictly numeric rather than lexicographic
        sorted_vals = disp["قيمة التعاقد"].sort_values(na_position="last").tolist()
        self.assertEqual(sorted_vals[:2], [250000.75, 1250000.0])

        # Mixed text + numeric keeps flags and NULLs intact
        df_text_mixed = pd.DataFrame({"قيمه التعاقد شامله الضريبه": ["1500000", "نعم", "لا", None]})
        disp_mixed = prepare_money_display_dataframe(df_text_mixed)
        self.assertEqual(disp_mixed["قيمه التعاقد شامله الضريبه"].tolist(), ["1,500,000.00", "نعم", "لا", None])

    def test_contract_values_and_invoice_helpers_preserve_mixed_text_and_commas(self) -> None:
        raw_cv = pd.DataFrame(
            {
                "factoryname": ["بدر", "التجمع"],
                "companyname": ["شركة أ", "شركة ب"],
                "اسم المشروع": ["مشروع 1", "مشروع 2"],
                "تاريخ التعاقد": ["2026-01-15", "2026-02-20"],
                "قيمة التعاقد": ["1,200,000.50", "800000"],
                "قيمه التعاقد شامله الضريبه": ["نعم", "912000"],
                "رابط نسخة العقد": ["https://example.test/c1", None],
            }
        )
        prep_cv = prepare_contract_values_dataframe(raw_cv)
        self.assertAlmostEqual(float(prep_cv.loc[0, "قيمة التعاقد"]), 1200000.50)
        self.assertEqual(prep_cv["قيمه التعاقد شامله الضريبه"].tolist(), ["نعم", "912000"])

        inv_prep = prepare_invoice_dataframe(
            pd.DataFrame(
                {
                    "إجمالي المستخلص شامل الضريبة": ["1,500,000.25", None],
                    "(ضريبة خصم % 1) خصم منبع": ["15,000.00", 5000],
                }
            )
        )
        self.assertAlmostEqual(float(inv_prep.loc[0, "إجمالي المستخلص شامل الضريبة"]), 1500000.25)
        self.assertTrue(pd.isna(inv_prep.loc[1, "إجمالي المستخلص شامل الضريبة"]))
        self.assertAlmostEqual(float(inv_prep.loc[0, "(ضريبة خصم % 1) خصم منبع"]), 15000.0)


class TestExcelExportsMoneyFormatting(unittest.TestCase):
    def test_invoices_excel_numeric_commas_nulls_rtl_and_links(self) -> None:
        row_a = {col: 1000.5 + idx for idx, col in enumerate(INVOICE_18_MONEY_COLUMNS)}
        row_b = {col: None for col in INVOICE_18_MONEY_COLUMNS}
        row_b["إجمالي المستخلص شامل الضريبة"] = 2500000.0
        df = pd.DataFrame(
            [
                {"اسم الشركة": "شركة أ", "تاريخ إصدار المستخلص": "2026-01-10", **row_a, "رابط نسخة المستخلص": "https://example.test/inv1"},
                {"اسم الشركة": "شركة ب", "تاريخ إصدار المستخلص": "2026-02-10", **row_b, "رابط نسخة المستخلص": None},
            ]
        )
        xlsx = _invoice_excel_bytes(df, sheet_name="المستخلصات")
        wb = load_workbook(BytesIO(xlsx), data_only=False)
        ws = wb["المستخلصات"]
        self.assertTrue(ws.sheet_view.rightToLeft)

        headers = {ws.cell(1, ci).value: ci for ci in range(1, ws.max_column + 1)}
        for col in INVOICE_18_MONEY_COLUMNS:
            ci = headers[col]
            c2 = ws.cell(2, ci)
            self.assertIsInstance(c2.value, (int, float))
            self.assertEqual(c2.number_format, EXCEL_MONEY_FORMAT)
            if col != "إجمالي المستخلص شامل الضريبة":
                self.assertIsNone(ws.cell(3, ci).value)

        link_cell = ws.cell(2, headers["رابط نسخة المستخلص"])
        self.assertEqual(link_cell.hyperlink.target, "https://example.test/inv1")

    def test_contract_values_and_checks_excel_numeric_commas(self) -> None:
        summary_df = pd.DataFrame([{"اسم المصنع": "بدر", "قيمة العقود": 1250000.0}])
        details_df = pd.DataFrame(
            [
                {
                    "اسم المصنع": "بدر",
                    "اسم الشركة": "شركة أ",
                    "اسم المشروع": "مشروع 1",
                    "تاريخ التعاقد": "2026-01-10",
                    "قيمة التعاقد": 1250000.0,
                    "قيمه التعاقد شامله الضريبه": "1425000",
                    "رابط نسخة العقد": "https://example.test/c1",
                },
                {
                    "اسم المصنع": "التجمع",
                    "اسم الشركة": "شركة ب",
                    "اسم المشروع": "مشروع 2",
                    "تاريخ التعاقد": "2026-02-10",
                    "قيمة التعاقد": 500000.0,
                    "قيمه التعاقد شامله الضريبه": "نعم",
                    "رابط نسخة العقد": None,
                },
            ]
        )
        wb_cv = load_workbook(BytesIO(_contract_values_excel_bytes(summary_df, details_df)), data_only=False)
        ws_det = wb_det = wb_cv["تفاصيل العقود"]
        self.assertTrue(ws_det.sheet_view.rightToLeft)
        det_headers = {ws_det.cell(6, ci).value: ci for ci in range(1, ws_det.max_column + 1)}
        c_num = ws_det.cell(7, det_headers["قيمه التعاقد شامله الضريبه"])
        self.assertIsInstance(c_num.value, (int, float))
        self.assertAlmostEqual(float(c_num.value), 1425000.0)
        self.assertEqual(c_num.number_format, EXCEL_MONEY_FORMAT)
        self.assertEqual(ws_det.cell(8, det_headers["قيمه التعاقد شامله الضريبه"]).value, "نعم")
        self.assertEqual(wb_det.cell(7, det_headers["رابط نسخة العقد"]).hyperlink.target, "https://example.test/c1")

        # checks report with NULL check amount stays None (not 0)
        chk_src = pd.DataFrame(
            {
                "factoryname": ["بدر", "بدر"],
                "companyname": ["شركة أ", "شركة ب"],
                "اسم المشروع": ["عقد 1", "عقد 2"],
                "رقم الشيك": ["100", "101"],
                "تاريخ الشيك": ["2026-01-01", "2026-01-02"],
                "البنك": ["NBE", "CIB"],
                "قيمة الشيك": [950000.75, None],
                "رابط الشيك": ["https://example.test/chk1", None],
                "الغرض من إصدار الشيك": ["دفعة مقدمة", "سداد مستخلص"],
                "تاريخ استلام شيك": ["2026-01-03", "2026-01-04"],
                "السنة_المالية_المحاسبية": [2026, 2026],
            }
        )
        chk_disp = _checks_prepare_df(chk_src)
        wb_chk = load_workbook(BytesIO(_checks_excel_bytes(chk_disp)), data_only=False)
        ws_chk = wb_chk["الشيكات"]
        self.assertTrue(ws_chk.sheet_view.rightToLeft)
        chk_headers = {ws_chk.cell(6, ci).value: ci for ci in range(1, ws_chk.max_column + 1)}
        amt_ci = chk_headers["قيمة الشيك"]
        self.assertAlmostEqual(float(ws_chk.cell(7, amt_ci).value), 950000.75)
        self.assertEqual(ws_chk.cell(7, amt_ci).number_format, EXCEL_MONEY_FORMAT)
        self.assertIsNone(ws_chk.cell(8, amt_ci).value)

    def test_app_make_excel_bytes_and_summary_panel_formatting(self) -> None:
        import app  # Safe top-level import tested inside subprocess/unittest

        # v_financial_flow + v_contract_summary + contract + social_insurance + supplier_monthly_cost
        flow_df = pd.DataFrame(
            [
                {
                    "التاريخ": "2026-03-01",
                    "إجمالي المستخلص شامل الضريبة": 1500000.0,
                    "(ضريبة خصم % 1) خصم منبع": 15000.0,
                    "رقم الشيك": "900123",
                    "قيمة الشيك": 1000000.0,
                    "المتبقي": None,
                    "المستحق صرفه من تامينات اجتماعيه": 25000.5,
                    "رابط نسخة المستخلص": "https://example.test/flow1",
                }
            ]
        )
        xlsx_flow = app.make_excel_bytes(flow_df, sheet_name="دفتر_التدفق", title_line="تقرير", put_logo=False)
        wb_flow = load_workbook(BytesIO(xlsx_flow), data_only=False)
        ws_flow = wb_flow["دفتر_التدفق"]
        self.assertTrue(ws_flow.sheet_view.rightToLeft)
        hdr_map = {ws_flow.cell(3, ci).value: ci for ci in range(1, ws_flow.max_column + 1)}
        self.assertAlmostEqual(float(ws_flow.cell(4, hdr_map["إجمالي المستخلص شامل الضريبة"]).value), 1500000.0)
        self.assertEqual(ws_flow.cell(4, hdr_map["إجمالي المستخلص شامل الضريبة"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertAlmostEqual(float(ws_flow.cell(4, hdr_map["(ضريبة خصم % 1) خصم منبع"]).value), 15000.0)
        self.assertEqual(ws_flow.cell(4, hdr_map["(ضريبة خصم % 1) خصم منبع"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertIsNone(ws_flow.cell(4, hdr_map["المتبقي"]).value)
        self.assertEqual(ws_flow.cell(4, hdr_map["رابط نسخة المستخلص"]).hyperlink.target, "https://example.test/flow1")

        # Mixed contract tax column & social insurance & supplier cost
        contract_df = pd.DataFrame(
            [
                {"اسم المشروع": "م1", "قيمة التعاقد": 2000000.0, "قيمه التعاقد شامله الضريبه": "2280000"},
                {"اسم المشروع": "م2", "قيمة التعاقد": 500000.0, "قيمه التعاقد شامله الضريبه": "نعم"},
            ]
        )
        wb_c = load_workbook(BytesIO(app.make_excel_bytes(contract_df, "عقد", "عقد", put_logo=False)), data_only=False)
        ws_c = wb_c["عقد"]
        c_hdr = {ws_c.cell(3, ci).value: ci for ci in range(1, ws_c.max_column + 1)}
        self.assertAlmostEqual(float(ws_c.cell(4, c_hdr["قيمه التعاقد شامله الضريبه"]).value), 2280000.0)
        self.assertEqual(ws_c.cell(4, c_hdr["قيمه التعاقد شامله الضريبه"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertEqual(ws_c.cell(5, c_hdr["قيمه التعاقد شامله الضريبه"]).value, "نعم")

        # v_contract_summary: percentage columns excluded from money format & sum row
        vcs_df = pd.DataFrame(
            [
                {
                    "اسم المشروع": "مشروع التجربة",
                    "قيمة التعاقد": 10000000.0,
                    "حجم الاعمال المنفذة": 4500000.0,
                    "نسبة الاعمال المنفذة": 45,
                    "نسبة الاعمال المنفذة 2026": "22.5",
                    "نسبة الاعمال المنفذة الفعليه 2026": "30%",
                    "مصروفات تامينات اجتماعية": 120000.0,
                    "قيمة التأمين": 85000.0,
                    "القيمة خلال الفترة": 310000.25,
                }
            ]
        )
        wb_vcs = load_workbook(BytesIO(app.make_excel_bytes(vcs_df, "ملخص", "ملخص", put_logo=False)), data_only=False)
        ws_vcs = wb_vcs["ملخص"]
        v_hdr = {ws_vcs.cell(3, ci).value: ci for ci in range(1, ws_vcs.max_column + 1)}
        self.assertEqual(ws_vcs.cell(4, v_hdr["حجم الاعمال المنفذة"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertEqual(ws_vcs.cell(4, v_hdr["قيمة التأمين"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertEqual(ws_vcs.cell(4, v_hdr["القيمة خلال الفترة"]).number_format, EXCEL_MONEY_FORMAT)
        self.assertNotEqual(ws_vcs.cell(4, v_hdr["نسبة الاعمال المنفذة"]).number_format, EXCEL_MONEY_FORMAT)
        # Totals row (row 5) must leave percentage columns empty
        self.assertIsNone(ws_vcs.cell(5, v_hdr["نسبة الاعمال المنفذة"]).value)
        self.assertIsNone(ws_vcs.cell(5, v_hdr["نسبة الاعمال المنفذة 2026"]).value)

        pairs = dict(app._row_to_pairs_from_data(vcs_df.iloc[0]))
        self.assertEqual(pairs["قيمة التعاقد"], "10,000,000.00")
        self.assertEqual(pairs["حجم الاعمال المنفذة"], "4,500,000.00")
        self.assertEqual(pairs["نسبة الاعمال المنفذة"], "45%")
        self.assertEqual(pairs["نسبة الاعمال المنفذة 2026"], "22.5%")
        self.assertEqual(pairs["نسبة الاعمال المنفذة الفعليه 2026"], "30%")

    def test_selectable_dataframe_renders_with_money_column_config_in_apptest(self) -> None:
        at = AppTest.from_function(_selectable_money_apptest).run(timeout=25)
        self.assertFalse(at.exception, f"AppTest raised exception: {at.exception}")


if __name__ == "__main__":
    unittest.main()
