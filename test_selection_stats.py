"""Unit and Streamlit AppTest suite for selection_stats.py and app.py."""

from __future__ import annotations

from datetime import date, datetime
from decimal import Decimal
import unittest

import numpy as np
import pandas as pd
from streamlit.testing.v1 import AppTest

from selection_stats import (
    SelectionStats,
    compute_selection_stats,
    extract_selected_coordinates,
    format_metric_number,
    is_non_empty,
    try_parse_number,
)


class TestParsingHelpers(unittest.TestCase):
    def test_is_non_empty(self) -> None:
        self.assertFalse(is_non_empty(None))
        self.assertFalse(is_non_empty(np.nan))
        self.assertFalse(is_non_empty(pd.NA))
        self.assertFalse(is_non_empty(pd.NaT))
        self.assertFalse(is_non_empty(""))
        self.assertFalse(is_non_empty("   \u200f "))

        self.assertTrue(is_non_empty(0))
        self.assertTrue(is_non_empty(False))
        self.assertTrue(is_non_empty("-"))
        self.assertTrue(is_non_empty("N/A"))

    def test_try_parse_number_numeric_and_currency_cases(self) -> None:
        self.assertEqual(try_parse_number(0), 0.0)
        self.assertEqual(try_parse_number(42), 42.0)
        self.assertEqual(try_parse_number(-15.75), -15.75)
        self.assertEqual(try_parse_number(Decimal("1234.50")), 1234.5)

        self.assertEqual(try_parse_number("$1,250.50"), 1250.5)
        self.assertEqual(try_parse_number("EGP 45,000"), 45000.0)
        self.assertEqual(try_parse_number("12,500.00 SAR"), 12500.0)
        self.assertEqual(try_parse_number("($3,100.00)"), -3100.0)
        self.assertEqual(try_parse_number("-€200.25"), -200.25)
        self.assertEqual(try_parse_number("1.250,50"), 1250.5)
        self.assertEqual(try_parse_number("12,50"), 12.5)

        # Arabic-Indic digits and Arabic currency codes
        self.assertEqual(try_parse_number("١٬٢٥٠٫٥٠"), 1250.5)
        self.assertEqual(try_parse_number("٥٠٠ ر.س"), 500.0)

        # Percentages
        self.assertAlmostEqual(try_parse_number("25%") or 0.0, 0.25)
        self.assertAlmostEqual(try_parse_number("78.5%") or 0.0, 0.785)

    def test_try_parse_number_rejects_non_numeric_and_edge_cases(self) -> None:
        for invalid in (
            None,
            True,
            False,
            np.bool_(True),
            np.nan,
            float("inf"),
            float("-inf"),
            date(2026, 4, 30),
            datetime(2026, 4, 30, 10, 0),
            pd.Timestamp("2026-04-30"),
            np.datetime64("2026-04-30"),
            "",
            "   ",
            "2026-04-30",
            "12/05/2026",
            "INV-1001",
            "+20 100 123 4567",
            "1,2.3",
            "1,2345",
            "Pending invoice",
        ):
            self.assertIsNone(try_parse_number(invalid), f"Expected None for {invalid!r}")


class TestComputeSelectionStats(unittest.TestCase):
    def setUp(self) -> None:
        self.df = pd.DataFrame(
            {
                "Item": ["Steel", "Glass", "Labor", np.nan],
                "Amount": ["$1,000.00", "($200.00)", 300, np.nan],
                "Note": ["OK", "", "Pending", "Check"],
            }
        )

    def test_empty_selection_and_empty_df(self) -> None:
        self.assertEqual(compute_selection_stats(self.df, None), SelectionStats())
        self.assertEqual(compute_selection_stats(self.df, {}), SelectionStats())
        empty_df = pd.DataFrame()
        self.assertEqual(compute_selection_stats(empty_df, {"rows": [0]}), SelectionStats())

    def test_multi_cell_mixed_types_and_nans(self) -> None:
        selection = {
            "rows": [],
            "columns": [],
            "cells": [
                (0, "Item"),
                (0, "Amount"),
                (1, "Amount"),
                (2, "Amount"),
                (3, "Amount"),
                (1, "Note"),
            ],
        }
        stats = compute_selection_stats(self.df, selection)
        self.assertTrue(stats.has_selection)
        self.assertEqual(stats.total_cells, 6)
        # Empty string in (1, "Note") and NaN in (3, "Amount") excluded from non-empty count
        self.assertEqual(stats.count, 4)
        self.assertEqual(stats.numeric_count, 3)
        self.assertAlmostEqual(stats.total_sum, 1100.0)
        self.assertAlmostEqual(stats.average or 0.0, 1100.0 / 3.0)
        self.assertAlmostEqual(stats.minimum or 0.0, -200.0)
        self.assertAlmostEqual(stats.maximum or 0.0, 1000.0)
        self.assertEqual(stats.selected_rows_count, 4)
        self.assertEqual(stats.selected_cols_count, 3)

    def test_row_and_column_selection_with_deduplication(self) -> None:
        # Row 0 (3 cells) + Column "Amount" (4 cells) + overlapping cell (0, "Amount")
        # Unique coordinates = 3 + 4 - 1 = 6 cells
        selection = {
            "selection": {
                "rows": [0],
                "columns": ["Amount"],
                "cells": [(0, "Amount")],
            }
        }
        coords = extract_selected_coordinates(self.df, selection)
        self.assertEqual(len(coords), 6)

        stats = compute_selection_stats(self.df, selection)
        self.assertEqual(stats.total_cells, 6)
        self.assertEqual(stats.count, 5)  # row 3 Amount is NaN
        self.assertEqual(stats.numeric_count, 3)
        self.assertAlmostEqual(stats.total_sum, 1100.0)

    def test_out_of_bounds_and_unknown_columns_ignored(self) -> None:
        selection = {
            "rows": [-1, 99],
            "columns": ["DoesNotExist"],
            "cells": [(99, "Amount"), (0, "DoesNotExist"), (2, "Amount")],
        }
        stats = compute_selection_stats(self.df, selection)
        self.assertEqual(stats.total_cells, 1)
        self.assertEqual(stats.count, 1)
        self.assertEqual(stats.numeric_count, 1)
        self.assertAlmostEqual(stats.total_sum, 300.0)

    def test_format_metric_number(self) -> None:
        self.assertEqual(format_metric_number(None), "—")
        self.assertEqual(format_metric_number(float("nan")), "—")
        self.assertEqual(format_metric_number(1234567.0), "1,234,567")
        self.assertEqual(format_metric_number(1234.5), "1,234.50")
        self.assertEqual(format_metric_number(1234.0, always_decimals=True), "1,234.00")


class TestStreamlitAppSmoke(unittest.TestCase):
    def test_app_boots_and_switches_sample_and_search(self) -> None:
        at = AppTest.from_file("app.py").run(timeout=20)
        self.assertFalse(at.exception, f"Initial run raised: {at.exception}")
        self.assertGreaterEqual(len(at.metric), 4)

        # Switch to Arabic RTL sample dataset
        sample_box = next(sb for sb in at.sidebar.selectbox if sb.key == "sample_dataset_choice")
        sample_box.select("المشاريع المالية (AR — RTL Sample)").run(timeout=20)
        self.assertFalse(at.exception, f"Dataset switch raised: {at.exception}")

        # Apply global search filter
        search_box = next(ti for ti in at.text_input if ti.key == "grid_global_search")
        search_box.set_value("أتريم").run(timeout=20)
        self.assertFalse(at.exception, f"Search rerun raised: {at.exception}")

        # Toggle selection mode to header-sort mode
        mode_radio = next(r for r in at.radio if r.key == "grid_selection_mode")
        mode_radio.set_value("Cells & Rows (Header Sort)").run(timeout=20)
        self.assertFalse(at.exception, f"Mode toggle raised: {at.exception}")


if __name__ == "__main__":
    unittest.main()
