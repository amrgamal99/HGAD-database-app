"""Unit and AppTest suite for reports.guarantees."""

from __future__ import annotations

from datetime import date, timedelta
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

from reports.guarantees import (
    build_bank_summary,
    build_checks_bank_summary,
    build_currency_type_summary,
    build_expiry_alerts,
    build_guarantee_checks_excel_bytes,
    build_guarantee_letters_excel_bytes,
    build_guarantees_excel_bytes,
    build_letter_summary_dataframe,
    build_smart_title,
    classify_guarantees,
    fully_decode_url,
    is_init_final_purpose,
    prepare_guarantees_dataframe,
    split_by_letter_remainder,
)


def _sample_raw_df() -> pd.DataFrame:
    today = date.today()
    return pd.DataFrame(
        [
            # Init/Final EGP
            {
                "guaranteeid": 1,
                "companyid": 10,
                "contractid": 100,
                "companyname": "شركة البناء",
                "اسم المشروع": "مشروع 1",
                "رقم خطاب الضمان": "LG-INIT-1",
                "البنك المصدر": "CIB",
                "تاريخ إصدار الضمان": "2025-02-01",
                "تاريخ انتهاء الضمان": (today + timedelta(days=20)).isoformat(),
                "قيمة خطاب الضمان الحالية": 150000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 0.0,
                "الغرض من اصدار خطاب ضمان": "تامين نهائى",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/init1/view",
                "نوع الضمان": "cash cover",
            },
            # Active Advance Letter (NBE, تسهيلات)
            {
                "guaranteeid": 2,
                "companyid": 11,
                "contractid": 101,
                "companyname": "شركة النور",
                "اسم المشروع": "مشروع 2",
                "رقم خطاب الضمان": "LG-ACT-2",
                "البنك المصدر": "NBE ",
                "تاريخ إصدار الضمان": "2025-05-10",
                "تاريخ انتهاء الضمان": (today - timedelta(days=5)).isoformat(),
                "قيمة خطاب الضمان الحالية": 500000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 200000.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/act2/view",
                "نوع الضمان": "تسهيلات",
            },
            # Finished Letter (The United Bank, remainder == 3 <= 5)
            {
                "guaranteeid": 3,
                "companyid": 12,
                "contractid": 102,
                "companyname": "شركة الأمل",
                "اسم المشروع": "مشروع 3",
                "رقم خطاب الضمان": "LG-FIN-3",
                "البنك المصدر": "The United Bank",
                "تاريخ إصدار الضمان": "2024-11-15",
                "تاريخ انتهاء الضمان": (today + timedelta(days=150)).isoformat(),
                "قيمة خطاب الضمان الحالية": 300000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 299997.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": None,
                "نوع الضمان": None,
            },
            # Guarantee Check (KFH in BANK_ABC_GROUP, EGP)
            {
                "guaranteeid": 4,
                "companyid": 13,
                "contractid": 103,
                "companyname": "شركة السلام",
                "اسم المشروع": "مشروع 4",
                "رقم خطاب الضمان": "CHK-4",
                "البنك المصدر": "KFH",
                "تاريخ إصدار الضمان": "2025-08-01",
                "تاريخ انتهاء الضمان": None,
                "قيمة خطاب الضمان الحالية": 80000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 0.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/chk4/view",
                "نوع الضمان": "cash cover",
            },
            # Active USD Letter (>90 days expiry, should not trigger alert)
            {
                "guaranteeid": 5,
                "companyid": 14,
                "contractid": 104,
                "companyname": "Global Co",
                "اسم المشروع": "Project USD",
                "رقم خطاب الضمان": "LG-USD-5",
                "البنك المصدر": "QNB",
                "تاريخ إصدار الضمان": "2026-01-12",
                "تاريخ انتهاء الضمان": (today + timedelta(days=60)).isoformat(),
                "قيمة خطاب الضمان الحالية": 40000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 10000.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "USD",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/usd5/view",
                "نوع الضمان": "cash cover",
            },
        ]
    )


class TestGuaranteesLogic(unittest.TestCase):
    def test_fully_decode_url_preserves_http_and_fixes_file_urls(self) -> None:
        drive_url = "https://drive.google.com/file/d/1-QsUl5/view?usp=drive_link"
        self.assertEqual(fully_decode_url(drive_url), drive_url)
        self.assertEqual(
            fully_decode_url("file:///C:/my%20docs/guarantee%201.pdf#page=1"),
            r"C:\my docs\guarantee 1.pdf",
        )

    def test_build_smart_title_preserves_full_bank_name_and_deduplicates(self) -> None:
        used: set[str] = set()
        t1 = build_smart_title(["EGP", "Cash Cover", "ExtraLongLabel"], "The United Bank", used)
        t2 = build_smart_title(["EGP", "Cash Cover", "ExtraLongLabel"], "The United Bank", used)
        self.assertLessEqual(len(t1), 31)
        self.assertIn("The United Bank", t1)
        self.assertTrue(t2.endswith("~1"))
        self.assertNotEqual(t1, t2)

        t3 = build_smart_title(["EGP"], "Bank:A/B*C?[1]", used)
        for bad in r'\/?*[]:':
            self.assertNotIn(bad, t3)

    def test_split_by_letter_remainder(self) -> None:
        df = pd.DataFrame(
            {
                "رقم خطاب الضمان": ["L1", "L2", "L3", "L4"],
                "قيمة خطاب الضمان الحالية": [1000.0, 1000.0, 1000.0, 0.0],
                "قيمه ما تم تخفيضه في خطاب ضمان": [996.0, 0.0, 900.0, 0.0],
            }
        )
        active, finished = split_by_letter_remainder(df, tolerance=5.0)
        self.assertEqual(finished["رقم خطاب الضمان"].tolist(), ["L1", "L4"])
        self.assertEqual(active["رقم خطاب الضمان"].tolist(), ["L2", "L3"])

    def test_prepare_classify_bank_summary_and_expiry_alerts(self) -> None:
        df = prepare_guarantees_dataframe(
            _sample_raw_df(),
            date_from=date(2024, 1, 1),
            date_to=date(2027, 1, 1),
            include_custom_records=True,
        )
        # Custom record "215" dated 2023-12-01 is filtered out by 2024-01-01 start date; remaining 16 custom + 5 raw = 21
        self.assertEqual(len(df), 21)

        egp_cls = classify_guarantees(df, currency="EGP")
        self.assertEqual(len(egp_cls["init_final"]), 1)
        self.assertEqual(egp_cls["active_letters"]["رقم خطاب الضمان"].tolist(), ["LG-ACT-2"])
        self.assertEqual(egp_cls["finished_letters"]["رقم خطاب الضمان"].tolist(), ["LG-FIN-3"])
        # 16 custom EGP Bank ABC/Ahli records + 1 raw KFH record = 17 checks
        self.assertEqual(len(egp_cls["checks"]), 17)

        bank_sum = build_bank_summary(egp_cls["active_letters"])
        self.assertEqual(len(bank_sum), 1)
        self.assertEqual(bank_sum.loc[0, "البنك المصدر"], "NBE")
        self.assertAlmostEqual(bank_sum.loc[0, "صافي المتبقي"], 300000.0)
        self.assertAlmostEqual(bank_sum.loc[0, "تسهيلات"], 300000.0)
        self.assertEqual(int(bank_sum.loc[0, "عدد Cash Cover"]), 0)
        self.assertEqual(int(bank_sum.loc[0, "عدد تسهيلات"]), 1)

        all_cls = classify_guarantees(df, currency=None)
        cur_sum = build_currency_type_summary(all_cls)
        self.assertEqual([c["currency"] for c in cur_sum], ["EGP", "USD"])
        self.assertAlmostEqual(cur_sum[0]["facilities_remaining"], 300000.0)
        self.assertAlmostEqual(cur_sum[1]["cash_cover_remaining"], 30000.0)

        alerts = build_expiry_alerts(df)
        # Should include LG-ACT-2 (expired -5d), LG-INIT-1 (+20d), LG-USD-5 (+60d), exclude LG-FIN-3 (+150d & finished)
        self.assertEqual(alerts["رقم الخطاب"].tolist(), ["LG-ACT-2", "LG-INIT-1", "LG-USD-5"])
        self.assertEqual(alerts["الحالة"].tolist(), ["منتهي الصلاحية", "عاجل (خلال 30 يوم)", "قريب الانتهاء (31-90 يوم)"])

    def test_build_guarantees_excel_bytes_valid_rtl_and_formulas(self) -> None:
        df = prepare_guarantees_dataframe(
            _sample_raw_df(),
            date_from=date(2024, 1, 1),
            date_to=date(2027, 1, 1),
            include_custom_records=True,
        )
        xlsx = build_guarantees_excel_bytes(df)
        self.assertGreater(len(xlsx), 0)

        wb = load_workbook(BytesIO(xlsx), data_only=False)
        self.assertIn("EGP شيكات ضمان", wb.sheetnames)
        self.assertIn("EGP خطابات ضمان - منتهيه", wb.sheetnames)

        ws_checks = wb["EGP شيكات ضمان"]
        self.assertTrue(ws_checks.sheet_view.rightToLeft)
        formulas = [
            str(cell.value)
            for row in ws_checks.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        self.assertTrue(any(f.startswith("=SUM(") for f in formulas))
        self.assertTrue(any(f.startswith('=HYPERLINK("https://') for f in formulas))

    def test_split_excel_builders_and_letter_and_checks_summaries(self) -> None:
        df = prepare_guarantees_dataframe(
            _sample_raw_df(),
            date_from=date(2024, 1, 1),
            date_to=date(2027, 1, 1),
            include_custom_records=True,
        )
        letters_xlsx = build_guarantee_letters_excel_bytes(df)
        checks_xlsx = build_guarantee_checks_excel_bytes(df)
        self.assertGreater(len(letters_xlsx), 0)
        self.assertGreater(len(checks_xlsx), 0)

        wb_letters = load_workbook(BytesIO(letters_xlsx), data_only=False)
        wb_checks = load_workbook(BytesIO(checks_xlsx), data_only=False)
        self.assertNotIn("EGP شيكات ضمان", wb_letters.sheetnames)
        self.assertIn("EGP خطابات ضمان - منتهيه", wb_letters.sheetnames)
        self.assertEqual(wb_checks.sheetnames, ["EGP شيكات ضمان"])

        # Multi-row letter roll-up check
        multi_df = pd.DataFrame(
            [
                {
                    "guaranteeid": 1,
                    "companyname": "شركة أ",
                    "اسم المشروع": "مشروع أ",
                    "رقم خطاب الضمان": "L-MULTI",
                    "البنك المصدر": "NBE",
                    "تاريخ إصدار الضمان": "2025-01-10",
                    "تاريخ انتهاء الضمان": "2026-01-10",
                    "قيمة خطاب الضمان الحالية": 100000.0,
                    "قيمه ما تم تخفيضه في خطاب ضمان": 20000.0,
                    "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                    "عملة خطاب الضمان": "EGP",
                    "رابط نسخة الضمان": "https://drive.google.com/file/d/m1/view",
                    "نوع الضمان": "تسهيلات",
                },
                {
                    "guaranteeid": 2,
                    "companyname": "شركة أ",
                    "اسم المشروع": "مشروع أ",
                    "رقم خطاب الضمان": "L-MULTI",
                    "البنك المصدر": "NBE",
                    "تاريخ إصدار الضمان": "2025-03-10",
                    "تاريخ انتهاء الضمان": "2026-06-10",
                    "قيمة خطاب الضمان الحالية": 50000.0,
                    "قيمه ما تم تخفيضه في خطاب ضمان": 10000.0,
                    "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                    "عملة خطاب الضمان": "EGP",
                    "رابط نسخة الضمان": None,
                    "نوع الضمان": "تسهيلات",
                },
            ]
        )
        prepared_multi = prepare_guarantees_dataframe(multi_df, include_custom_records=False)
        summary = build_letter_summary_dataframe(prepared_multi)
        self.assertEqual(len(summary), 1)
        self.assertEqual(summary.loc[0, "رقم الخطاب"], "L-MULTI")
        self.assertAlmostEqual(summary.loc[0, "قيمة الخطاب"], 150000.0)
        self.assertAlmostEqual(summary.loc[0, "قيمة التخفيضات"], 30000.0)
        self.assertAlmostEqual(summary.loc[0, "المتبقي"], 120000.0)
        self.assertAlmostEqual(summary.loc[0, "نسبة التخفيض %"], 20.0)
        self.assertEqual(summary.loc[0, "عدد الحركات"], 2)
        self.assertNotIn("تاريخ الإصدار", summary.columns)
        self.assertNotIn("تاريخ الانتهاء", summary.columns)

        egp_checks = classify_guarantees(df, currency="EGP")["checks"]
        chk_bank_sum = build_checks_bank_summary(egp_checks)
        self.assertFalse(chk_bank_sum.empty)
        self.assertAlmostEqual(float(chk_bank_sum["النسبة %"].sum()), 100.0, places=2)

    def test_finished_letters_excluded_from_currency_and_bank_cards(self) -> None:
        base_active_rows = [
            {
                "guaranteeid": 1,
                "companyid": 1,
                "contractid": 10,
                "companyname": "شركة 1",
                "اسم المشروع": "مشروع 1",
                "رقم خطاب الضمان": "ACT-1",
                "البنك المصدر": "NBE",
                "تاريخ إصدار الضمان": "2025-02-01",
                "تاريخ انتهاء الضمان": "2026-08-01",
                "قيمة خطاب الضمان الحالية": 400000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 100000.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": None,
                "نوع الضمان": "cash cover",
            },
            {
                "guaranteeid": 2,
                "companyid": 2,
                "contractid": 20,
                "companyname": "شركة 2",
                "اسم المشروع": "مشروع 2",
                "رقم خطاب الضمان": "ACT-2",
                "البنك المصدر": "The United Bank",
                "تاريخ إصدار الضمان": "2025-03-01",
                "تاريخ انتهاء الضمان": "2026-09-01",
                "قيمة خطاب الضمان الحالية": 150000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 50000.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "USD",
                "رابط نسخة الضمان": None,
                "نوع الضمان": "تسهيلات",
            },
        ]
        finished_rows = [
            {
                "guaranteeid": 3,
                "companyid": 1,
                "contractid": 10,
                "companyname": "شركة منتهية 0",
                "اسم المشروع": "مشروع منتهي 0",
                "رقم خطاب الضمان": "ZERO-1",
                "البنك المصدر": "NBE",
                "تاريخ إصدار الضمان": "2025-04-01",
                "تاريخ انتهاء الضمان": "2026-10-01",
                "قيمة خطاب الضمان الحالية": 500000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 500000.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": None,
                "نوع الضمان": "cash cover",
            },
            {
                "guaranteeid": 4,
                "companyid": 2,
                "contractid": 20,
                "companyname": "شركة منتهية قريب",
                "اسم المشروع": "مشروع منتهي قريب",
                "رقم خطاب الضمان": "NEAR-2",
                "البنك المصدر": "The United Bank",
                "تاريخ إصدار الضمان": "2025-05-01",
                "تاريخ انتهاء الضمان": "2026-11-01",
                "قيمة خطاب الضمان الحالية": 200000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 199997.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": None,
                "نوع الضمان": "تسهيلات",
            },
            {
                "guaranteeid": 5,
                "companyid": 2,
                "contractid": 20,
                "companyname": "شركة بدون رقم",
                "اسم المشروع": "مشروع بدون رقم",
                "رقم خطاب الضمان": None,
                "البنك المصدر": "NBE",
                "تاريخ إصدار الضمان": "2025-06-01",
                "تاريخ انتهاء الضمان": "2026-12-01",
                "قيمة خطاب الضمان الحالية": 100000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 100000.0,
                "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                "عملة خطاب الضمان": "USD",
                "رابط نسخة الضمان": None,
                "نوع الضمان": "cash cover",
            },
        ]

        df_only_active = prepare_guarantees_dataframe(pd.DataFrame(base_active_rows), include_custom_records=False)
        df_with_finished = prepare_guarantees_dataframe(
            pd.DataFrame([*base_active_rows, *finished_rows]),
            include_custom_records=False,
        )

        cls_only = classify_guarantees(df_only_active)
        cls_with = classify_guarantees(df_with_finished)

        self.assertEqual(len(cls_only["finished_letters"]), 0)
        self.assertEqual(len(cls_with["finished_letters"]), 3)
        self.assertEqual(len(cls_with["active_letters"]), len(cls_only["active_letters"]))

        bank_only = build_bank_summary(cls_only["active_letters"])
        bank_with = build_bank_summary(cls_with["active_letters"])
        pd.testing.assert_frame_equal(bank_only, bank_with)

        cur_only = {item["currency"]: item for item in build_currency_type_summary(cls_only)}
        cur_with = {item["currency"]: item for item in build_currency_type_summary(cls_with)}
        self.assertEqual(set(cur_only.keys()), set(cur_with.keys()))
        active_keys = (
            "active_count",
            "active_value",
            "active_deduction",
            "active_remaining",
            "deduction_pct",
            "cash_cover_remaining",
            "cash_cover_count",
            "facilities_remaining",
            "facilities_count",
        )
        for cur_code in cur_only:
            for k in active_keys:
                self.assertEqual(cur_only[cur_code][k], cur_with[cur_code][k])
        self.assertEqual(cur_with["EGP"]["finished_count"], 2)
        self.assertEqual(cur_with["USD"]["finished_count"], 1)

    def test_init_final_deductions_and_cross_date_sibling_grouping(self) -> None:
        self.assertTrue(is_init_final_purpose("تامين نهائى"))
        self.assertTrue(is_init_final_purpose("تأمين نهائي"))
        self.assertTrue(is_init_final_purpose("تامين ابتدائي"))
        self.assertTrue(is_init_final_purpose("تخفيض تامين نهائى"))
        self.assertTrue(is_init_final_purpose("تخفيض تأمين ابتدائي"))
        self.assertFalse(is_init_final_purpose("دفعة مقدمة"))

        rows = [
            # Partial deduction on تامين نهائى (same window)
            {
                "guaranteeid": 101,
                "companyid": 1,
                "contractid": 10,
                "companyname": "شركة 1",
                "اسم المشروع": "مشروع 1",
                "رقم خطاب الضمان": "INIT-PARTIAL-1",
                "البنك المصدر": "NBE",
                "تاريخ إصدار الضمان": "2025-01-10",
                "تاريخ انتهاء الضمان": "2026-10-01",
                "قيمة خطاب الضمان الحالية": 100000.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 0.0,
                "الغرض من اصدار خطاب ضمان": "تامين نهائى",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/initp1/view",
                "نوع الضمان": "cash cover",
            },
            {
                "guaranteeid": 102,
                "companyid": 1,
                "contractid": 10,
                "companyname": "شركة 1",
                "اسم المشروع": "مشروع 1",
                "رقم خطاب الضمان": "INIT-PARTIAL-1",
                "البنك المصدر": "NBE",
                "تاريخ إصدار الضمان": "2025-06-15",
                "تاريخ انتهاء الضمان": "2026-10-01",
                "قيمة خطاب الضمان الحالية": 0.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 40000.0,
                "الغرض من اصدار خطاب ضمان": "تخفيض",
                "عملة خطاب الضمان": "EGP",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/initp1d/view",
                "نوع الضمان": "cash cover",
            },
            # Full deduction on pre-window تامين نهائى (2023 issuance + 2025 deduction)
            {
                "guaranteeid": 103,
                "companyid": 2,
                "contractid": 20,
                "companyname": "تطوير مصر",
                "اسم المشروع": "بلوم فيلدز DT2&3",
                "رقم خطاب الضمان": "ILGH00048389",
                "البنك المصدر": "The United Bank",
                "تاريخ إصدار الضمان": "2023-06-01",
                "تاريخ انتهاء الضمان": "2026-10-01",
                "قيمة خطاب الضمان الحالية": 6700.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 0.0,
                "الغرض من اصدار خطاب ضمان": "تامين نهائى",
                "عملة خطاب الضمان": "USD",
                "رابط نسخة الضمان": None,
                "نوع الضمان": "cash cover",
            },
            {
                "guaranteeid": 104,
                "companyid": 2,
                "contractid": 20,
                "companyname": "تطوير مصر",
                "اسم المشروع": "بلوم فيلدز DT2&3",
                "رقم خطاب الضمان": "ILGH00048389",
                "البنك المصدر": "The United Bank",
                "تاريخ إصدار الضمان": "2025-02-01",
                "تاريخ انتهاء الضمان": "2026-10-01",
                "قيمة خطاب الضمان الحالية": 0.0,
                "قيمه ما تم تخفيضه في خطاب ضمان": 6700.0,
                "الغرض من اصدار خطاب ضمان": None,
                "عملة خطاب الضمان": "USD",
                "رابط نسخة الضمان": "https://drive.google.com/file/d/ilgh/view",
                "نوع الضمان": "cash cover",
            },
        ]

        df_prep = prepare_guarantees_dataframe(
            pd.DataFrame(rows),
            date_from=date(2024, 1, 1),
            date_to=date(2027, 1, 1),
            include_custom_records=False,
        )
        # Pre-2024 issuance row (103) is preserved via sibling letter matching
        self.assertEqual(len(df_prep), 4)

        cls = classify_guarantees(df_prep)
        self.assertTrue(cls["active_letters"].empty)
        self.assertEqual(sorted(cls["init_final"]["guaranteeid"].tolist()), [101, 102])
        self.assertEqual(sorted(cls["finished_letters"]["guaranteeid"].tolist()), [103, 104])

        cur_map = {item["currency"]: item for item in build_currency_type_summary(cls)}
        self.assertAlmostEqual(cur_map["EGP"]["init_final_value"], 100000.0)
        self.assertAlmostEqual(cur_map["EGP"]["init_final_deduction"], 40000.0)
        self.assertAlmostEqual(cur_map["EGP"]["init_final_total"], 60000.0)
        self.assertEqual(cur_map["EGP"]["init_final_count"], 1)

        init_summary = build_letter_summary_dataframe(cls["init_final"])
        self.assertEqual(len(init_summary), 1)
        self.assertEqual(init_summary.loc[0, "رقم الخطاب"], "INIT-PARTIAL-1")
        self.assertAlmostEqual(init_summary.loc[0, "قيمة الخطاب"], 100000.0)
        self.assertAlmostEqual(init_summary.loc[0, "قيمة التخفيضات"], 40000.0)
        self.assertAlmostEqual(init_summary.loc[0, "المتبقي"], 60000.0)
        self.assertEqual(int(init_summary.loc[0, "عدد الحركات"]), 2)

        xlsx = build_guarantee_letters_excel_bytes(df_prep)
        wb = load_workbook(BytesIO(xlsx), data_only=False)
        init_sheets = [s for s in wb.sheetnames if "تأمين" in s]
        self.assertEqual(len(init_sheets), 1)
        ws = wb[init_sheets[0]]
        headers = [ws.cell(1, ci).value for ci in range(1, ws.max_column + 1)]
        self.assertIn("قيمة التخفيضات", headers)
        self.assertIn("المتبقي", headers)
        sheet_formulas = [
            str(cell.value)
            for row in ws.iter_rows()
            for cell in row
            if isinstance(cell.value, str) and cell.value.startswith("=")
        ]
        self.assertTrue(any(f.startswith("=SUM(") for f in sheet_formulas))


def _guarantees_apptest_harness(mode: str = "letters") -> None:
    from datetime import date
    from pathlib import Path
    import sys
    from types import SimpleNamespace

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from reports.guarantees import render_guarantee_checks_report, render_guarantee_letters_report

    class FakeQuery:
        def __init__(self, data):
            self._data = data

        def select(self, *_args):
            return self

        def execute(self):
            return SimpleNamespace(data=self._data)

    class FakeSupabase:
        def table(self, name):
            if name == "guarantee":
                return FakeQuery(
                    [
                        {
                            "guaranteeid": 10,
                            "companyid": 1,
                            "contractid": 100,
                            "رقم خطاب الضمان": "LG-900",
                            "البنك المصدر": "NBE",
                            "تاريخ إصدار الضمان": "2025-04-01",
                            "تاريخ انتهاء الضمان": "2026-12-30",
                            "قيمة خطاب الضمان الحالية": 250000.0,
                            "قيمه ما تم تخفيضه في خطاب ضمان": 50000.0,
                            "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                            "عملة خطاب الضمان": "EGP",
                            "رابط نسخة الضمان": "https://drive.google.com/file/d/abc/view",
                            "نوع الضمان": "cash cover",
                        },
                        {
                            "guaranteeid": 11,
                            "companyid": 1,
                            "contractid": 100,
                            "رقم خطاب الضمان": "LG-DONE-0",
                            "البنك المصدر": "NBE",
                            "تاريخ إصدار الضمان": "2025-05-01",
                            "تاريخ انتهاء الضمان": "2026-12-30",
                            "قيمة خطاب الضمان الحالية": 300000.0,
                            "قيمه ما تم تخفيضه في خطاب ضمان": 300000.0,
                            "الغرض من اصدار خطاب ضمان": "دفعة مقدمة",
                            "عملة خطاب الضمان": "EGP",
                            "رابط نسخة الضمان": "https://drive.google.com/file/d/done0/view",
                            "نوع الضمان": "cash cover",
                        },
                    ]
                )
            if name == "company":
                return FakeQuery([{"companyid": 1, "companyname": "شركة تجريبية"}])
            if name == "contract":
                return FakeQuery([{"contractid": 100, "اسم المشروع": "مشروع تجريبي"}])
            return FakeQuery([])

    if mode == "checks":
        render_guarantee_checks_report(
            FakeSupabase(),
            date_from=date(2024, 1, 1),
            date_to=date(2027, 1, 1),
        )
    else:
        render_guarantee_letters_report(FakeSupabase())


class TestGuaranteesReportAppTest(unittest.TestCase):
    def test_render_guarantee_letters_report_renders_without_exception(self) -> None:
        at = AppTest.from_function(_guarantees_apptest_harness, kwargs={"mode": "letters"}).run(timeout=25)
        self.assertFalse(at.exception, f"Letters AppTest raised: {at.exception}")
        self.assertEqual(len(at.tabs), 0)
        rendered_md = " ".join(m.value for m in at.markdown)
        self.assertNotIn("رادار انتهاء الصلاحية", rendered_md)
        self.assertNotIn("gr-done-card", rendered_md)
        self.assertNotIn("عرض سريع بالبطاقات", rendered_md)
        self.assertIn("200,000.00 EGP", rendered_md)
        self.assertNotIn("550,000", rendered_md)
        select_labels = [sb.label for sb in at.selectbox]
        self.assertNotIn("العملة", select_labels)

    def test_render_guarantee_checks_report_renders_without_exception(self) -> None:
        at = AppTest.from_function(_guarantees_apptest_harness, kwargs={"mode": "checks"}).run(timeout=25)
        self.assertFalse(at.exception, f"Checks AppTest raised: {at.exception}")
        self.assertEqual(len(at.tabs), 0)


if __name__ == "__main__":
    unittest.main()
