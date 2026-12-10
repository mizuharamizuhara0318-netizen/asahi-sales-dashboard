# -*- coding: utf-8 -*-
"""
views/ai_assistant_view.py のダミーデータ単体テスト
※実データCSV/Parquet・認証情報・外部API通信は一切使用しない
"""
import re
import unicodedata
import unittest

import pandas as pd

from views.ai_assistant_view import (
    parse_sales_query,
    execute_customer_price_query,
    execute_product_sales_query,
    execute_customer_sales_query,
    execute_staff_summary_query,
    execute_inventory_query,
)


def _dummy_norm_comp(s):
    return re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", str(s or "")))


def _make_dummy_df():
    return pd.DataFrame([
        {"年月": "2026年08月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "ABO-08PK", "商品名": "防災ライトピンク", "数量": 10, "金額": 10000, "粗利額": 5000},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "ABO-08PK", "商品名": "防災ライトピンク", "数量": 20, "金額": 20000, "粗利額": 10000},
        {"年月": "2026年11月", "担当者": "小泉", "得意先名": "B電機株式会社", "商品コード": "ABO-08BL", "商品名": "防災ライトブルー", "数量": 15, "金額": 15000, "粗利額": 7500},
        {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "ABO-08PK", "商品名": "防災ライトピンク", "数量": 30, "金額": 30000, "粗利額": 15000},
    ])


class TestAIAssistantView(unittest.TestCase):
    def test_parse_sales_query_intents_and_periods(self):
        common = dict(
            all_customers=["株式会社テスト商事", "B電機株式会社"],
            all_skus=["ABO-08PK", "ABO-08BL", "ABA-507WH"],
            all_staffs=["水原", "小泉"],
            valid_ym=["2025年11月", "2026年08月", "2026年11月"],
            latest_ym="2026年11月",
            fiscal_year=2026,
            active_bookmark_staff="水原",
        )
        # 1) 商品シリーズ売上
        p1 = parse_sales_query("ABO-08 の今年度の全体販売金額を出して", **common)
        self.assertEqual(p1["intent"], "product_sales")
        self.assertEqual(p1["s_ym"], "2026年07月")
        self.assertEqual(p1["e_ym"], "2026年11月")
        self.assertEqual(len(p1["prefix_skus"]), 1)
        self.assertEqual(p1["prefix_skus"][0][1], ["ABO-08BL", "ABO-08PK"])

        # 2) 値上げ用・社別価格登録＋10%値上げ試算
        p2 = parse_sales_query("テスト商事に10%値上げをするから現状の価格登録データを出して", **common)
        self.assertEqual(p2["intent"], "customer_price")
        self.assertEqual(p2["customers"][0], "株式会社テスト商事")
        self.assertEqual(p2["raise_pct"], 10.0)

        # 3) 自分の今月達成率
        p3 = parse_sales_query("自分の今月の達成率と落ちている得意先を教えて", **common)
        self.assertEqual(p3["intent"], "staff_summary")
        self.assertEqual(p3["staff"], "水原")
        self.assertEqual(p3["s_ym"], "2026年11月")

        # 4) 在庫確認
        p4 = parse_sales_query("ABA-507WHの在庫と確保数を教えて", **common)
        self.assertEqual(p4["intent"], "inventory")
        self.assertEqual(p4["exact_skus"], ["ABA-507WH"])

    def test_execute_customer_price_query_with_raise_simulation(self):
        df = _make_dummy_df()
        res = execute_customer_price_query(
            "株式会社テスト商事",
            df,
            "2026年01月",
            "2026年12月",
            "直近12ヶ月",
            member_cust_sku_map={("株式会社テスト商事", "ABO-08PK"): 800, ("株式会社テスト商事", "ABA-507WH"): 500},
            est_cust_rank_map={"株式会社テスト商事": "1.1倍"},
            rank_price_master_map={},
            member_default_min_map={"ABO-08PK": 750, "ABA-507WH": 450},
            cost_master_dict={"ABO-08PK": 400, "ABA-507WH": 250},
            jan_master_dict={"ABO-08PK": "4962644000001"},
            jan_title_dict={"ABO-08PK": "防災ライトピンク", "ABA-507WH": "ホワイトライト"},
            norm_comp_fn=_dummy_norm_comp,
            raise_pct=10.0,
        )
        out_df = res["df"]
        self.assertEqual(len(out_df), 2)
        # 売上がある ABO-08PK が1行目、10%値上げで 800 -> 880、年間増収試算 = 80 * 30 = 2400
        r0 = out_df.iloc[0]
        self.assertEqual(r0["商品コード"], "ABO-08PK")
        self.assertEqual(int(r0["現状登録単価"]), 800)
        self.assertEqual(int(r0["期間販売数"]), 30)
        self.assertEqual(int(r0["試算単価(+10%)"]), 880)
        self.assertEqual(int(r0["年間増収試算"]), 2400)
        self.assertIn("商品価格改定のお願い", res["draft_text"])
        self.assertIn("株式会社テスト商事", res["notebook_md"])

    def test_execute_product_customer_staff_and_inventory_queries(self):
        df = _make_dummy_df()
        # 商品シリーズ全体売上（ABO-08PK + ABO-08BL = 10000+20000+15000 = 45000）
        res_p = execute_product_sales_query(
            [], [("ABO-08", ["ABO-08BL", "ABO-08PK"])], df,
            "2026年07月", "2026年11月", "2025年07月", "2025年11月", "当期累計",
        )
        self.assertIn("¥45,000", res_p["summary_md"])
        self.assertEqual(len(res_p["df"]), 2)

        # 得意先売上分析（テスト商事：2026年11月 ¥20,000 vs 前年 ¥30,000 -> -10,000）
        res_c = execute_customer_sales_query(
            "株式会社テスト商事", df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            est_cust_rank_map={"株式会社テスト商事": "1.1倍"},
            norm_comp_fn=_dummy_norm_comp,
        )
        self.assertIn("¥20,000", res_c["summary_md"])
        self.assertEqual(int(res_c["df"].iloc[0]["増減額"]), -10000)

        # 担当者サマリー（水原：2026年11月 売上20,000 / 目標25,000 -> 80.0%）
        res_s = execute_staff_summary_query(
            "水原", df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            staff_target_master={"水原": {"monthly": {11: 25000}, "annual": 300000}},
            valid_ym=["2026年11月"],
        )
        self.assertIn("80.0%", res_s["summary_md"])
        self.assertEqual(int(res_s["df"].iloc[0]["増減額"]), -10000)

        # 在庫照会
        res_i = execute_inventory_query(
            ["ABA-507WH"], [],
            logi_inv_map={"ABA-507WH": {"good_qty": 10, "aoyama_good": 10, "nagoya_good": 0, "uninspected_qty": 0, "incoming_qty": 0}},
            yayoi_kakuho_map={"ABA-507WH": 15},
            hacchu_master_map={"ABA-507WH": {"order_point": 20}},
            jan_title_dict={"ABA-507WH": "ホワイトライト"},
        )
        self.assertEqual(len(res_i["df"]), 1)
        self.assertEqual(res_i["df"].iloc[0]["判定"], "🚨 確保割れ")
        self.assertEqual(int(res_i["df"].iloc[0]["有効フリー在庫"]), -5)


if __name__ == "__main__":
    unittest.main()
