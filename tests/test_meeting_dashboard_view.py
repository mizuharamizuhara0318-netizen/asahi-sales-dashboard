# -*- coding: utf-8 -*-
"""
views/meeting_dashboard_view.py のダミーデータ単体テスト（Step 3-7）
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

import pandas as pd

from views.meeting_dashboard_view import (
    build_meeting_notebook_markdown,
    compute_meeting_core_pure,
    compute_meeting_topics_pure,
    build_mtg_top_cust_pure,
)


def _make_dummy_sales_df():
    return pd.DataFrame([
        # 当年（2026年11月・当期累計含む）
        {"年月": "2026年08月", "担当者": "水原", "得意先名": "A商事", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 5, "金額": 5000, "原価合計": 2500, "粗利額": 2500},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "A商事", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 10, "金額": 20000, "原価合計": 10000, "粗利額": 10000},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "A商事", "商品コード": "SKU-NEW", "商品名": "新商品X", "数量": 4, "金額": 12000, "原価合計": 6000, "粗利額": 6000},
        {"年月": "2026年11月", "担当者": "小泉", "得意先名": "B電機", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 2, "金額": 4000, "原価合計": 2000, "粗利額": 2000},
        # 前年（2025年11月・前期累計含む）
        {"年月": "2025年08月", "担当者": "水原", "得意先名": "A商事", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 4, "金額": 4000, "原価合計": 2000, "粗利額": 2000},
        {"年月": "2025年11月", "担当者": "別担当", "得意先名": "A商事", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 8, "金額": 16000, "原価合計": 8000, "粗利額": 8000},
        {"年月": "2025年11月", "担当者": "小泉", "得意先名": "B電機", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 10, "金額": 20000, "原価合計": 10000, "粗利額": 10000},
        {"年月": "2025年11月", "担当者": "水原", "得意先名": "C工業", "商品コード": "SKU-OLD", "商品名": "定番品", "数量": 5, "金額": 10000, "原価合計": 5000, "粗利額": 5000},
    ])


class TestMeetingDashboardView(unittest.TestCase):
    def test_compute_meeting_core_pure_all_and_staff(self):
        df = _make_dummy_sales_df()
        # 全社
        st_all, s_all, p_all, c_all, ly_all, ytd_all = compute_meeting_core_pure(
            df, "2026年11月", "2026年11月", "2025年11月", "2025年11月", "（すべて）", 2026, "2026年11月"
        )
        self.assertEqual(s_all, 36000)
        self.assertEqual(p_all, 18000)
        self.assertEqual(c_all, 2)
        self.assertEqual(ly_all, 46000)
        self.assertEqual(ytd_all, 41000)
        self.assertEqual(len(st_all), 2)

        # 水原単体（A商事は前年「別担当」だったが、当期水原担当の顧客プールで前年16,000円が計上される）
        st_m, s_m, p_m, c_m, ly_m, ytd_m = compute_meeting_core_pure(
            df, "2026年11月", "2026年11月", "2025年11月", "2025年11月", "水原", 2026, "2026年11月"
        )
        self.assertEqual(s_m, 32000)
        self.assertEqual(p_m, 16000)
        self.assertEqual(c_m, 1)
        self.assertEqual(ly_m, 16000)
        self.assertEqual(ytd_m, 37000)
        self.assertEqual(len(st_m), 1)

        # 空DF
        st_e, s_e, *_ = compute_meeting_core_pure(
            pd.DataFrame(), "2026年11月", "2026年11月", "2025年11月", "2025年11月", "（すべて）", 2026, "2026年11月"
        )
        self.assertTrue(st_e.empty)
        self.assertEqual(s_e, 0)

    def test_compute_meeting_topics_pure(self):
        df = _make_dummy_sales_df()
        first_seen = {
            "SKU-OLD": pd.Timestamp("2024-01-10"),
            "SKU-NEW": pd.Timestamp("2026-06-01"),
        }
        up_df, dn_df, np_df = compute_meeting_topics_pure(
            df,
            "2026年11月", "2026年11月",
            "2025年11月", "2025年11月",
            "（すべて）",
            "2025-12-01",
            cust_to_staff_map={"C工業": "水原"},
            first_seen_map=first_seen,
        )
        # アップ: A商事 (+16,000)
        self.assertEqual(len(up_df), 1)
        self.assertEqual(up_df.iloc[0]["得意先名"], "A商事")
        self.assertEqual(int(up_df.iloc[0]["増減額"]), 16000)

        # ダウン: B電機 (-16,000), C工業 (-10,000, 当年売上0なので担当者マップから補完)
        self.assertEqual(len(dn_df), 2)
        self.assertEqual(dn_df.iloc[0]["得意先名"], "B電機")
        c_row = dn_df[dn_df["得意先名"] == "C工業"].iloc[0]
        self.assertEqual(c_row["担当者"], "水原")

        # 新商品: SKU-NEW のみ
        self.assertEqual(len(np_df), 1)
        self.assertEqual(np_df.iloc[0]["商品コード"], "SKU-NEW")
        self.assertEqual(np_df.iloc[0]["初回売上日"], "2026/06/01")
        self.assertEqual(np_df.iloc[0]["粗利率"], "50.0%")

    def test_build_mtg_top_cust_pure_with_total_row(self):
        df = _make_dummy_sales_df()
        tc = build_mtg_top_cust_pure(
            df,
            m_tgt_ym="2026年11月",
            mt_ly_ym="2025年11月",
            mt_term_s="2026年07月",
            mt_ly_term_s="2025年07月",
            mt_ly_term_e="2025年11月",
            cur_m_staff="（すべて）",
            top_n=20,
        )
        # A商事, B電機 + 合計行 = 3行
        self.assertEqual(len(tc), 3)
        self.assertEqual(tc.iloc[0]["客先名"], "A商事")
        self.assertEqual(int(tc.iloc[0]["今期累計実績"]), 37000)
        self.assertEqual(int(tc.iloc[0]["前期累計実績"]), 20000)
        tot = tc.iloc[-1]
        self.assertEqual(tot["客先名"], "合計")
        self.assertEqual(int(tot["売上実績"]), 36000)
        self.assertEqual(int(tot["前年実績"]), 36000)
        self.assertEqual(tot["前年比"], "100%")

    def test_build_meeting_notebook_markdown(self):
        kpi = {
            "sales": 36000, "target": 30000, "ach_str": "120.0%",
            "backlog": 5000, "forecast": 41000, "fc_ach_str": "136.7%",
            "ytd_ach_str": "45.0%", "yoy_str": "105.0%", "yoy_diff": 2000,
            "profit": 18000, "margin_str": "50.0%", "cust_cnt": 2,
            "backlog_note": "テスト基準",
        }
        cards = [{
            "cust_name": "A商事", "cust_id": "1001",
            "cur_label": "2026年11月", "cur_total": 32000, "ly_total": 16000, "yoy_rate": "200%",
            "next_label": "12月進捗", "as_of_label": "12/10時点", "next_total": 5000, "prev_fy_total": 4000, "next_yoy_rate": "125%",
            "cur_rows": [{"sku": "SKU-NEW", "qty": 4, "amt": 12000}],
            "ly_rows": [{"sku": "SKU-OLD", "qty": 8, "amt": 16000}],
            "activity_text": "新商品の提案を実施",
            "plan_text": "来月追加導入予定",
        }]
        md = build_meeting_notebook_markdown(
            period_label="2026年11月（単月）",
            tgt_ym_label="2026年11月",
            staff_label="全社",
            kpi_dict=kpi,
            staff_df=pd.DataFrame([{"順位": 1, "担当者": "水原", "販売金額": 32000}]),
            top_cust_df=pd.DataFrame([{"順位": "1", "客先名": "A商事", "売上実績": 32000}]),
            up_cust_df=pd.DataFrame([{"得意先名": "A商事", "担当者": "水原", "当年売上": 32000, "前年売上": 16000, "増減額": 16000, "前年比": "200%"}]),
            down_cust_df=pd.DataFrame(),
            new_prod_df=pd.DataFrame([{"順位": 1, "商品コード": "SKU-NEW", "商品名": "新商品X", "初回売上日": "2026/06/01", "導入社数": 1, "数量": 4, "販売金額": 12000, "粗利額": 6000, "粗利率": "50.0%"}]),
            inv_alert_df=pd.DataFrame(),
            shortage_cnt=1,
            reorder_cnt=2,
            cards_data=cards,
            max_yayoi_str="2026/12/08",
        )
        self.assertIn("# 営業会議アーカイブ（2026年11月 ／ 対象：全社）", md)
        self.assertIn("¥36,000", md)
        self.assertIn("確保割れ 1品番 ／ 要発注 2品番", md)
        self.assertIn("A商事（ID: 1001）", md)
        self.assertIn("新商品の提案を実施", md)
        self.assertIn("来月追加導入予定", md)


if __name__ == "__main__":
    unittest.main()
