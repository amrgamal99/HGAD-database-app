"""Unit and AppTest suite for the laptop-friendly top-bar UI & filter components."""

from __future__ import annotations

from pathlib import Path
import sys
import unittest
from unittest.mock import patch

import pandas as pd
from streamlit.testing.v1 import AppTest

PROJECT_SRC = Path(__file__).resolve().parents[1] / "src"
if str(PROJECT_SRC) not in sys.path:
    sys.path.insert(0, str(PROJECT_SRC))


def _filters_harness() -> None:
    from pathlib import Path
    import sys
    import pandas as pd

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    from components.filters import (
        create_column_search,
        create_factory_dropdown,
        create_financial_report_selector,
        create_primary_category_selector,
    )

    mode = create_primary_category_selector()
    create_factory_dropdown()
    if mode == "تقارير مالية":
        create_financial_report_selector()
    df = pd.DataFrame({"الشركة": ["أتريم", "داود النصر"], "القيمة": [100, 200]})
    create_column_search(df)


def _company_search_harness() -> None:
    from pathlib import Path
    import sys
    from unittest.mock import patch
    import pandas as pd
    import streamlit as st

    src_dir = Path(r"c:\Users\PC\Desktop\HGAD\Database project\HGAD-database-app-2\HGAD-database-app\streamlit-db-app\src")
    if str(src_dir) not in sys.path:
        sys.path.insert(0, str(src_dir))

    import components.filters as filters

    sample_companies = pd.DataFrame(
        {
            "اسم الشركة": ["الشركة الدولية ألومنيوم", "أتريم للتطوير", "شركة أتريم القابضة"],
            "آخر تعديل": ["2026-05-01", "2026-06-15", "2026-06-10"],
        }
    )
    query = st.text_input("query", value="", key="test_company_query")
    with patch.object(filters, "fetch_companies", return_value=sample_companies):
        selected = filters.create_company_dropdown(object(), factory_name=None, search_query=query)
    st.session_state["selected_company_result"] = selected


class TestTopBarUILayout(unittest.TestCase):
    def test_app_has_no_sidebar_or_tiny_8px_font(self) -> None:
        app_path = PROJECT_SRC / "app.py"
        src = app_path.read_text(encoding="utf-8")
        self.assertNotIn("with st.sidebar:", src)
        self.assertNotIn("font-size: 8px", src)
        self.assertNotIn('<div class="top-filter-card">', src)
        self.assertNotIn('<div class="card soft">', src)
        self.assertIn('initial_sidebar_state="collapsed"', src)
        self.assertIn("st.container(border=True)", src)

    def test_blue_theme_configs_exist(self) -> None:
        repo_root = PROJECT_SRC.parents[1]
        for cfg_path in (
            repo_root / ".streamlit" / "config.toml",
            PROJECT_SRC.parent / ".streamlit" / "config.toml",
        ):
            self.assertTrue(cfg_path.exists(), f"Missing theme config: {cfg_path}")
            cfg_text = cfg_path.read_text(encoding="utf-8")
            self.assertIn('primaryColor = "#2563eb"', cfg_text)
            self.assertIn('backgroundColor = "#0a0f1a"', cfg_text)

    def test_responsive_mobile_tablet_and_laptop_css(self) -> None:
        from components.selectable_dataframe import _build_css

        app_src = (PROJECT_SRC / "app.py").read_text(encoding="utf-8")
        self.assertIn("@media (max-width: 640px)", app_src)
        self.assertIn("@media (max-width: 1024px)", app_src)
        self.assertIn("font-size: 16px !important;", app_src)
        self.assertIn("min-height: 44px !important;", app_src)
        self.assertIn("desktop-spacer", app_src)

        sel_css = _build_css()
        self.assertIn("@media (max-width: 640px)", sel_css)
        self.assertIn("repeat(2, minmax(0, 1fr))", sel_css)

    def test_hot_reload_signatures_and_guards(self) -> None:
        import inspect
        import components.filters as filters_mod
        import reports.contract_values as contract_values_mod

        self.assertIn(
            "search_query",
            inspect.signature(filters_mod.create_company_dropdown).parameters,
        )
        self.assertIn(
            "show_date_filters",
            inspect.signature(contract_values_mod.render_contract_values_report).parameters,
        )
        self.assertIn("guarantee_letters", filters_mod.FINANCIAL_REPORT_KEYS)
        self.assertIn("guarantee_checks", filters_mod.FINANCIAL_REPORT_KEYS)
        self.assertIn("social_insurance", filters_mod.FINANCIAL_REPORT_KEYS)
        self.assertIn("executive_summary", filters_mod.FINANCIAL_REPORT_KEYS)
        app_src = (PROJECT_SRC / "app.py").read_text(encoding="utf-8")
        self.assertIn("importlib.reload(_money_mod)", app_src)
        self.assertIn("importlib.reload(_conn_mod)", app_src)
        self.assertIn("importlib.reload(_filters_mod)", app_src)
        self.assertIn("importlib.reload(_selectable_mod)", app_src)
        self.assertIn("importlib.reload(_contract_values_mod)", app_src)
        self.assertIn("importlib.reload(_guarantees_mod)", app_src)
        self.assertIn("importlib.reload(_social_insurance_mod)", app_src)
        self.assertIn("importlib.reload(_exec_summary_mod)", app_src)
        self.assertIn("<strong>المصنع:</strong>", app_src)

    def test_filter_controls_render_cleanly_in_apptest(self) -> None:
        at = AppTest.from_function(_filters_harness).run(timeout=20)
        self.assertFalse(at.exception, f"Filter harness raised: {at.exception}")

        # Switch segmented control / radio to تقارير مالية
        mode_widget = (
            next((w for w in getattr(at, "segmented_control", []) if w.key == "app_mode"), None)
            or next((w for w in at.radio if w.key == "app_mode"), None)
        )
        if mode_widget is not None:
            mode_widget.set_value("تقارير مالية").run(timeout=20)
            self.assertFalse(at.exception, f"Mode switch raised: {at.exception}")

    def test_company_substring_and_prefix_priority_and_empty_match(self) -> None:
        at = AppTest.from_function(_company_search_harness).run(timeout=20)
        self.assertFalse(at.exception, f"Initial company search raised: {at.exception}")

        # Substring match "أتريم" should match both "أتريم للتطوير" (prefix first!) and "شركة أتريم القابضة"
        q_input = next(ti for ti in at.text_input if ti.key == "test_company_query")
        q_input.set_value("أتريم").run(timeout=20)
        self.assertFalse(at.exception, f"Substring query raised: {at.exception}")
        self.assertEqual(at.session_state["selected_company_result"], "أتريم للتطوير")

        # Substring in middle of name "دولية" should still find "الشركة الدولية ألومنيوم"
        q_input = next(ti for ti in at.text_input if ti.key == "test_company_query")
        q_input.set_value("الدولية").run(timeout=20)
        self.assertFalse(at.exception, f"Middle substring query raised: {at.exception}")
        self.assertEqual(at.session_state["selected_company_result"], "الشركة الدولية ألومنيوم")

        # Non-matching query should return None without crashing
        q_input = next(ti for ti in at.text_input if ti.key == "test_company_query")
        q_input.set_value("غير_موجود_اطلاقا").run(timeout=20)
        self.assertFalse(at.exception, f"Empty match query raised: {at.exception}")
        self.assertIsNone(at.session_state["selected_company_result"])


if __name__ == "__main__":
    unittest.main()
