# -*- coding: utf-8 -*-
"""
Phase 1（UI仕上げ・商談モード・軽量ログ3種・0件復旧・表ハイライト/データバー・詳細フィルタバッジ）
100%ダミーデータ専用 自動テスト（実データ・認証情報不使用）
"""
import unittest
import pandas as pd

from core.phase1_helpers import (
    append_feedback_entry,
    append_zero_hit_query_to_usage_dict,
    compute_column_max_positive,
    count_active_sales_detail_filters,
    evaluate_table_cell_visuals,
    find_zero_hit_recovery_candidates,
    format_sales_detail_expander_label,
    is_client_safe_supported_view,
    mask_df_for_client_safe_mode,
    mask_kpis_for_client_safe_mode,
    record_page_view_to_usage_dict,
    should_record_zero_hit_query,
    toggle_feedback_status,
)


class TestPhase1Helpers(unittest.TestCase):
    def test_client_safe_supported_views(self):
        self.assertTrue(is_client_safe_supported_view("🤖 AI営業アシスタント（チャット抽出）"))
        self.assertTrue(is_client_safe_supported_view("📦 商品別売上ランキング"))
        self.assertTrue(is_client_safe_supported_view("📦 発注検討表"))
        self.assertFalse(is_client_safe_supported_view("🧮 簡易見積＆利益シミュレーター"))
        self.assertFalse(is_client_safe_supported_view("📖 使い方・操作マニュアル"))

    def test_mask_df_and_kpis_for_client_safe_mode(self):
        df = pd.DataFrame([
            {"順位": 1, "得意先名": "ダミー商事", "商品コード": "DMY-01", "販売金額": 100000, "単価原価": 300, "原価合計": 30000, "粗利額": 70000, "粗利率": "70.0%"},
            {"順位": 2, "得意先名": "テスト販売", "商品コード": "DMY-02", "販売金額": 50000, "単価原価": 200, "原価合計": 20000, "粗利額": 30000, "粗利率": "60.0%"},
        ])
        masked = mask_df_for_client_safe_mode(df)
        self.assertIn("販売金額", masked.columns)
        self.assertNotIn("原価合計", masked.columns)
        self.assertNotIn("単価原価", masked.columns)
        self.assertNotIn("粗利額", masked.columns)
        self.assertNotIn("粗利率", masked.columns)

        masked_cust = mask_df_for_client_safe_mode(df, mask_other_customers=True, allowed_customer="ダミー商事")
        self.assertEqual(masked_cust.loc[0, "得意先名"], "ダミー商事")
        self.assertEqual(masked_cust.loc[1, "得意先名"], "他社（商談モード非表示）")

        kpis = [
            {"label": "売上合計", "value": "¥150,000"},
            {"label": "粗利合計", "value": "¥100,000"},
            {"label": "平均粗利率", "value": "66.7%"},
            {"label": "販売数量", "value": "300個"},
        ]
        safe_kpis = mask_kpis_for_client_safe_mode(kpis)
        self.assertEqual([k["label"] for k in safe_kpis], ["売上合計", "販売数量"])

    def test_zero_hit_query_filter_rules(self):
        self.assertTrue(should_record_zero_hit_query("だんぼーるすとっかー"))
        self.assertTrue(should_record_zero_hit_query("ABO-9999"))
        self.assertFalse(should_record_zero_hit_query(""))
        self.assertFalse(should_record_zero_hit_query("あ" * 31))
        self.assertFalse(should_record_zero_hit_query("03-1234-5678"))
        self.assertFalse(should_record_zero_hit_query("09012345678"))
        self.assertFalse(should_record_zero_hit_query("〒123-4567"))
        self.assertFalse(should_record_zero_hit_query("123-4567"))

    def test_usage_stats_and_zero_hit_logging(self):
        d = {}
        d = record_page_view_to_usage_dict(d, "📦 商品別売上ランキング", "2026-12-25", is_mobile=False)
        d = record_page_view_to_usage_dict(d, "📦 商品別売上ランキング", "2026-12-25", is_mobile=True)
        self.assertEqual(d["daily"]["2026-12-25"]["📦 商品別売上ランキング"], 2)
        self.assertEqual(d["totals"]["📦 商品別売上ランキング"], 2)
        self.assertEqual(d["pc_totals"]["📦 商品別売上ランキング"], 1)
        self.assertEqual(d["mobile_totals"]["📦 商品別売上ランキング"], 1)

        d, ok1 = append_zero_hit_query_to_usage_dict(d, "テスト不明商品", "2026-12-25 11:00", is_mobile=True)
        self.assertTrue(ok1)
        d, ok2 = append_zero_hit_query_to_usage_dict(d, "テスト不明商品", "2026-12-25 11:05", is_mobile=True)
        self.assertTrue(ok2)
        self.assertEqual(len(d["zero_hit_queries"]), 1)
        self.assertEqual(d["zero_hit_queries"][0]["count"], 2)

        d, ok_ng = append_zero_hit_query_to_usage_dict(d, "06-9999-8888", "2026-12-25 11:10", is_mobile=False)
        self.assertFalse(ok_ng)
        self.assertEqual(len(d["zero_hit_queries"]), 1)

    def test_feedback_append_and_toggle(self):
        items = append_feedback_entry(
            [],
            "検索バーを広げたい",
            staff="テスト担当",
            view_name="📦 商品別売上ランキング",
            ts_str="2026-12-25 12:00",
            is_mobile=False,
        )
        self.assertEqual(len(items), 1)
        self.assertEqual(items[0]["status"], "open")
        eid = items[0]["id"]
        items2 = toggle_feedback_status(items, eid)
        self.assertEqual(items2[0]["status"], "done")
        items3 = toggle_feedback_status(items2, eid)
        self.assertEqual(items3[0]["status"], "open")

    def test_zero_hit_recovery_candidates_sku_and_customer_kana(self):
        cands = find_zero_hit_recovery_candidates(
            "わきさんぎょう",
            all_customers=["株式会社和気産業", "ダミー電器株式会社"],
            cust_kana_alias_map={"ワキサンギョウ": "株式会社和気産業", "ダミーデンキ": "ダミー電器株式会社"},
            sku_title_map={"DMY-01": "防災ライト", "DMY-02": "防災トイレ"},
            max_items=3,
        )
        self.assertTrue(len(cands) >= 1)
        self.assertEqual(cands[0]["kind"], "customer")
        self.assertEqual(cands[0]["value"], "株式会社和気産業")

        cands_sku = find_zero_hit_recovery_candidates(
            "DMY-01 500個ある？",
            all_customers=["株式会社和気産業"],
            cust_kana_alias_map={},
            sku_title_map={"DMY-01PK": "防災ライト ピンク", "DMY-01BK": "防災ライト ブラック", "ZZZ-99": "無関係品"},
            max_items=3,
            is_inventory_context=True,
        )
        self.assertTrue(any(c["kind"] == "sku" and c["value"].startswith("DMY-01") for c in cands_sku))

    def test_table_cell_visuals_highlight_databar_and_copy(self):
        # 前年比70%未満 → 淡い赤
        v_yoy = evaluate_table_cell_visuals("前年比", "65.0%", "65.0%")
        self.assertIn("#fee2e2", v_yoy["bg_css"])

        # 粗利率15% → 淡い橙、8% → 淡い赤
        v_m15 = evaluate_table_cell_visuals("粗利率", "15.0%", "15.0%")
        self.assertIn("#ffedd5", v_m15["bg_css"])
        v_m8 = evaluate_table_cell_visuals("粗利率", "8.0%", "8.0%")
        self.assertIn("#fee2e2", v_m8["bg_css"])

        # 在庫月数0.6 → 淡い赤
        v_stk = evaluate_table_cell_visuals("在庫月数", 0.6, "0.6")
        self.assertIn("#fee2e2", v_stk["bg_css"])

        # 金額データバー
        df = pd.DataFrame([{"販売金額": 100000}, {"販売金額": 50000}])
        mx = compute_column_max_positive(df)
        v_bar = evaluate_table_cell_visuals("販売金額", 50000, "50,000", max_val_in_col=mx["販売金額"])
        self.assertAlmostEqual(v_bar["bar_pct"], 50.0, places=1)
        self.assertIn("linear-gradient", v_bar["bg_css"])

        # 1クリックコピー対象
        v_cp = evaluate_table_cell_visuals("商品コード", "DMY-100", "DMY-100")
        self.assertEqual(v_cp["copy_value"], "DMY-100")
        v_jan = evaluate_table_cell_visuals("JAN", "4962644000001", "4962644000001")
        self.assertEqual(v_jan["copy_value"], "4962644000001")

    def test_sales_detail_filter_badge(self):
        self.assertEqual(count_active_sales_detail_filters(), 0)
        self.assertIn("詳細条件（AND検索", format_sales_detail_expander_label(0))
        cnt = count_active_sales_detail_filters(search_cust="丸藤", limit_val=100, exclude_smilekids=True)
        self.assertEqual(cnt, 3)
        self.assertEqual(format_sales_detail_expander_label(cnt), "🔍 詳細条件（3件適用中）")


if __name__ == "__main__":
    unittest.main()
