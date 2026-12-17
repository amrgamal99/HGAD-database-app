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
    build_expiry_alerts,
    build_guarantees_excel_bytes,
    build_smart_title,
    classify_guarantees,
    fully_decode_url,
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
                "رقم خطاب الضمان": ["L1", "L2", "L3"],
                "قيمة خطاب الضمان الحالية": [1000.0, 1000.0, 1000.0],
                "قيمه ما تم تخفيضه في خطاب ضمان": [996.0, 0.0, 900.0],
            }
        )
        active, finished = split_by_letter_remainder(df, tolerance=5.0)
        self.assertEqual(finished["رقم خطاب الضمان"].tolist(), ["L1"])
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


def _guarantees_apptest_harness() -> None:
    from datetime import date
    from pathlib import Path
    import sys
    from types import SimpleNamespace

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from reports.guarantees import render_guarantees_report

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
                        }
                    ]
                )
            if name == "company":
                return FakeQuery([{"companyid": 1, "companyname": "شركة تجريبية"}])
            if name == "contract":
                return FakeQuery([{"contractid": 100, "اسم المشروع": "مشروع تجريبي"}])
            return FakeQuery([])

    render_guarantees_report(
        FakeSupabase(),
        date_from=date(2024, 1, 1),
        date_to=date(2027, 1, 1),
        currency="EGP",
    )


class TestGuaranteesReportAppTest(unittest.TestCase):
    def test_render_guarantees_report_renders_without_exception(self) -> None:
        at = AppTest.from_function(_guarantees_apptest_harness).run(timeout=25)
        self.assertFalse(at.exception, f"Guarantees AppTest raised: {at.exception}")
        self.assertGreaterEqual(len(at.tabs), 5)


if __name__ == "__main__":
    unittest.main()
