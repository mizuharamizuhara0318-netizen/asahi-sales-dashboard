# -*- coding: utf-8 -*-
"""
views/sales_analysis_view.py のダミーデータ単体テスト（Step 3-12b）
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

import pandas as pd

from views.sales_analysis_view import (
    SALES_ANALYSIS_VIEW_TYPES,
    build_sales_analysis_notebook_markdown,
    build_meeting_top_customers_summary_df,
    build_yoy_product_comparison_df,
    build_yoy_customer_comparison_df,
)


def _make_cur_and_ly_dfs():
    cur_df = pd.DataFrame([
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "A商事", "商品コード": "SKU-1", "商品名": "定番ライト", "数量": 10, "単価": 1000, "金額": 10000, "原価合計": 4000, "粗利額": 6000},
        {"年月": "2026年11月", "担当者": "小泉", "得意先名": "B電機", "商品コード": "SKU-NEW", "商品名": "新商品", "数量": 5, "単価": 2000, "金額": 10000, "原価合計": 5000, "粗利額": 5000},
    ])
    ly_df = pd.DataFrame([
        {"年月": "2025年11月", "担当者": "水原", "得意先名": "A商事", "商品コード": "SKU-1", "商品名": "定番ライト", "数量": 8, "単価": 1000, "金額": 8000, "原価合計": 3200, "粗利額": 4800},
        {"年月": "2025年11月", "担当者": "田中", "得意先名": "C工業", "商品コード": "SKU-GONE", "商品名": "旧品", "数量": 4, "単価": 1500, "金額": 6000, "原価合計": 3000, "粗利額": 3000},
    ])
    return cur_df, ly_df


class TestSalesAnalysisView(unittest.TestCase):
    def test_view_types_count(self):
        self.assertEqual(len(SALES_ANALYSIS_VIEW_TYPES), 8)

    def test_build_sales_analysis_notebook_markdown(self):
        cur_df, ly_df = _make_cur_and_ly_dfs()
        md = build_sales_analysis_notebook_markdown(
            "🏢 得意先別ランキング",
            "2026年11月（単月）",
            cur_df,
            ly_df,
            {"staff": "（すべて）", "cust": "（すべて）", "prod": "（すべて）", "exclude_sk": True},
            max_yayoi_str="2026/12/08",
        )
        self.assertIn("# 売上分析 確定データレポート（2026年11月（単月））", md)
        self.assertIn("¥20,000", md)
        self.assertIn("¥14,000", md)
        self.assertIn("SKU-NEW", md)
        self.assertIn("新規", md)

        md_empty = build_sales_analysis_notebook_markdown(
            "🏢 得意先別ランキング", "2026年11月", pd.DataFrame(), pd.DataFrame(), {}
        )
        self.assertIn("該当する売上データはありませんでした", md_empty)

    def test_build_yoy_product_comparison_df(self):
        cur_df, ly_df = _make_cur_and_ly_dfs()
        full_cp, show_cp, summ = build_yoy_product_comparison_df(
            cur_df, ly_df, {"SKU-GONE": "補完商品名"}, sort_mode="📉 増減額（ダウン順）", limit_val=2
        )
        self.assertEqual(len(full_cp), 3)
        self.assertEqual(len(show_cp), 2)
        # ダウン順1位は SKU-GONE (-6000)、商品名は code_to_name から補完
        self.assertEqual(full_cp.iloc[0]["商品コード"], "SKU-GONE")
        self.assertEqual(full_cp.iloc[0]["商品名"], "補完商品名")
        self.assertEqual(int(full_cp.iloc[0]["増減額"]), -6000)

        new_row = full_cp[full_cp["商品コード"] == "SKU-NEW"].iloc[0]
        self.assertEqual(new_row["前年比"], "新規")
        self.assertEqual(summ["tot_cy"], 20000)
        self.assertEqual(summ["tot_ly"], 14000)
        self.assertEqual(summ["tot_diff"], 6000)

        f_e, s_e, sum_e = build_yoy_product_comparison_df(pd.DataFrame(), pd.DataFrame(), {})
        self.assertTrue(f_e.empty and s_e.empty)
        self.assertEqual(sum_e["tot_yoy"], "-")

    def test_build_yoy_customer_comparison_df(self):
        cur_df, ly_df = _make_cur_and_ly_dfs()
        full_cc, show_cc, summ = build_yoy_customer_comparison_df(
            cur_df, ly_df, sort_mode="📈 増減額（アップ順）", limit_val="全件"
        )
        self.assertEqual(len(full_cc), 3)
        self.assertEqual(len(show_cc), 3)
        # アップ順1位は B電機 (+10,000 / 新規)
        self.assertEqual(full_cc.iloc[0]["得意先名"], "B電機")
        self.assertEqual(full_cc.iloc[0]["前年比"], "新規")
        # 前年のみの C工業は 担当者_前年(田中) で補完される
        c_row = full_cc[full_cc["得意先名"] == "C工業"].iloc[0]
        self.assertEqual(c_row["担当者"], "田中")
        self.assertEqual(int(c_row["増減額"]), -6000)
        self.assertEqual(summ["tot_diff"], 6000)

    def test_build_meeting_top_customers_summary_df(self):
        df = pd.DataFrame([
            {"年月": "2025年08月", "担当者": "水原", "得意先名": "A商事", "金額": 5000},
            {"年月": "2026年02月", "担当者": "水原", "得意先名": "A商事", "金額": 15000},
            {"年月": "2026年02月", "担当者": "水原", "得意先名": "スマイルキッズ株式会社", "金額": 999999},
            {"年月": "2025年02月", "担当者": "別担当", "得意先名": "A商事", "金額": 10000},
            {"年月": "2024年08月", "担当者": "別担当", "得意先名": "A商事", "金額": 5000},
        ])
        # 2026年02月 -> 期首は2025年07月（FY2025）、スマイルキッズ除外
        res, title = build_meeting_top_customers_summary_df(df, "2026年02月", sel_staff="水原", top_n=10)
        self.assertEqual(title, "2月度上位1社客先別売上実績")
        self.assertEqual(len(res), 2)  # A商事 + 合計
        self.assertEqual(res.iloc[0]["客先名"], "A商事")
        self.assertEqual(int(res.iloc[0]["売上実績"]), 15000)
        self.assertEqual(int(res.iloc[0]["前年実績"]), 10000)
        self.assertEqual(int(res.iloc[0]["今期累計実績"]), 20000)
        self.assertEqual(int(res.iloc[0]["前期累計実績"]), 15000)
        self.assertEqual(res.iloc[-1]["客先名"], "合計")
        self.assertEqual(res.iloc[-1]["前年比"], "150%")


if __name__ == "__main__":
    unittest.main()
