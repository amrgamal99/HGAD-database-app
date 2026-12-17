"""Unit and Streamlit AppTest suite for components.selectable_dataframe."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
import sys
import unittest

import numpy as np
import pandas as pd
from streamlit.testing.v1 import AppTest

PROJECT_SRC = Path(__file__).resolve().parents[1] / "src"
if str(PROJECT_SRC) not in sys.path:
    sys.path.insert(0, str(PROJECT_SRC))

from components.selectable_dataframe import (
    SelectionStats,
    _build_css,
    build_inline_selection_bar_html,
    build_sticky_status_bar_html,
    compute_selection_stats,
    extract_selected_coordinates,
    format_metric_number,
    try_parse_number,
)


def _sample_checks_df() -> pd.DataFrame:
    return pd.DataFrame(
        {
            "رقم الشيك": ["947932759", "947932816", "947932829", "947932855", "949008292"],
            "تاريخ الشيك": ["2026-01-26", "2026-02-25", "2026-03-09", "2026-04-01", "2026-09-10"],
            "البنك": ["AAIB", "AAIB", "AAIB", "AAIB", "AAIB"],
            "قيمة الشيك": [986655.0, 2408236.55, 144574.09, 550279.06, 212978.0],
            "رابط الشيك": [
                "https://example.test/1",
                "https://example.test/2",
                "https://example.test/3",
                "https://example.test/4",
                "https://example.test/5",
            ],
            "الغرض من إصدار الشيك": [
                "سداد مستخلص",
                "سداد مستخلص",
                "رد تامينات اجتماعيه",
                "سداد مستخلص",
                "رد تامينات اجتماعيه",
            ],
            "تاريخ استلام شيك": ["2026-02-08", "2026-03-18", "2026-03-18", "2026-04-16", "2026-09-22"],
            "السنة_المالية_المحاسبية": [2026, 2026, 2026, 2026, 2026],
        }
    )


class TestSelectableDataframeAggregation(unittest.TestCase):
    def test_screenshot_three_cell_selection_sum_and_count(self) -> None:
        df = _sample_checks_df()
        selection = {
            "rows": [],
            "columns": [],
            "cells": [
                (2, "قيمة الشيك"),
                (3, "قيمة الشيك"),
                (4, "قيمة الشيك"),
            ],
        }
        stats = compute_selection_stats(df, selection)

        self.assertTrue(stats.has_selection)
        self.assertEqual(stats.count, 3)
        self.assertEqual(stats.numeric_count, 3)
        self.assertAlmostEqual(stats.total_sum, 907831.15, places=2)
        self.assertAlmostEqual(stats.average or 0.0, 907831.15 / 3.0, places=4)
        self.assertEqual(format_metric_number(stats.total_sum), "907,831.15")
        self.assertEqual(format_metric_number(stats.average, always_decimals=True), "302,610.38")

        inline_html = build_inline_selection_bar_html(stats)
        sticky_html = build_sticky_status_bar_html(stats, total_rows=len(df), total_cols=len(df.columns))
        for snippet in ("907,831.15", "302,610.38", "3"):
            self.assertIn(snippet, inline_html)
            self.assertIn(snippet, sticky_html)

    def test_mixed_types_urls_dates_booleans_and_currencies(self) -> None:
        self.assertIsNone(try_parse_number("https://drive.google.com/file/d/123/view"))
        self.assertIsNone(try_parse_number("http://example.test/123"))
        self.assertIsNone(try_parse_number("2026-03-09"))
        self.assertIsNone(try_parse_number(date(2026, 3, 9)))
        self.assertIsNone(try_parse_number(datetime(2026, 3, 9, 12, 0)))
        self.assertIsNone(try_parse_number(True))
        self.assertIsNone(try_parse_number(False))
        self.assertIsNone(try_parse_number(np.nan))

        self.assertEqual(try_parse_number("$1,250.50"), 1250.5)
        self.assertEqual(try_parse_number("($3,100.00)"), -3100.0)
        self.assertEqual(try_parse_number("1.250,50"), 1250.5)
        self.assertEqual(try_parse_number("١٬٢٥٠٫٥٠ ج.م"), 1250.5)

        df = pd.DataFrame(
            {
                "الوصف": ["بند 1", np.nan, "بند 3"],
                "القيمة": ["1,000.50 ج.م", "($200.50)", np.nan],
                "الرابط": ["https://example.test/100", "https://example.test/200", ""],
                "تاريخ": ["2026-04-01", "2026-04-02", "2026-04-03"],
                "معتمد": [True, False, True],
            }
        )
        # Select row 0 (5 cols) + column "القيمة" (3 rows) + cell (0, "القيمة") overlap
        # Unique coordinates = 5 + 3 - 1 = 7
        selection = {
            "selection": {
                "rows": [0],
                "columns": ["القيمة"],
                "cells": [(0, "القيمة")],
            }
        }
        coords = extract_selected_coordinates(df, selection)
        self.assertEqual(len(coords), 7)

        stats = compute_selection_stats(df, selection)
        self.assertEqual(stats.total_cells, 7)
        # Cell (2, "القيمة") is NaN -> 6 non-empty cells
        self.assertEqual(stats.count, 6)
        # Only 1000.50 and -200.50 are numeric (URL, date, bool, text ignored)
        self.assertEqual(stats.numeric_count, 2)
        self.assertAlmostEqual(stats.total_sum, 800.0, places=2)

    def test_filtered_dataframe_with_reset_index(self) -> None:
        df = _sample_checks_df()
        filtered = df.iloc[[2, 4]].reset_index(drop=True)
        stats = compute_selection_stats(
            filtered,
            {"cells": [(0, "قيمة الشيك"), (1, "قيمة الشيك")]},
        )
        self.assertEqual(stats.count, 2)
        self.assertEqual(stats.numeric_count, 2)
        self.assertAlmostEqual(stats.total_sum, 144574.09 + 212978.0, places=2)


def _fragment_harness() -> None:
    from pathlib import Path
    import sys
    import pandas as pd

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from components.selectable_dataframe import render_selectable_dataframe

    df = pd.DataFrame(
        {
            "رقم الشيك": ["947932829", "947932855", "949008292"],
            "قيمة الشيك": [144574.09, 550279.06, 212978.0],
        }
    )
    render_selectable_dataframe(df, key="test_checks_tbl", hide_index=True)


class TestSelectableDataframeFragmentAppTest(unittest.TestCase):
    def test_render_selectable_dataframe_fragment_and_toggle(self) -> None:
        css = _build_css()
        self.assertNotIn("#217346", css)
        self.assertNotIn("sel-sticky-bar", css)
        self.assertIn("#2563eb", css.lower()) if "#2563eb" in css.lower() else self.assertIn("37, 99, 235", css)

        at = AppTest.from_function(_fragment_harness).run(timeout=20)
        self.assertFalse(at.exception, f"Initial fragment render raised: {at.exception}")
        rendered_md = " ".join(m.value for m in at.markdown)
        self.assertNotIn("sel-sticky-bar", rendered_md)

        toggle = next(cb for cb in at.checkbox if cb.key == "test_checks_tbl_col_sel_toggle")
        self.assertTrue(toggle.value)
        toggle.uncheck().run(timeout=20)
        self.assertFalse(at.exception, f"Toggle rerun raised: {at.exception}")
        toggle = next(cb for cb in at.checkbox if cb.key == "test_checks_tbl_col_sel_toggle")
        self.assertFalse(toggle.value)


if __name__ == "__main__":
    unittest.main()
