# -*- coding: utf-8 -*-
"""
iPhone 音声入力の話し言葉補正（normalize_voice_sales_query）および
チャットからの発注状況・在庫検索ルーティングのダミー単体テスト
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

from views.ai_query_parser import (
    normalize_voice_sales_query,
    parse_sales_query,
)


class TestMobileVoiceQuery(unittest.TestCase):
    def test_normalize_voice_sku_and_kanji_qty(self):
        self.assertEqual(
            normalize_voice_sales_query("えーと、エービーオー 2830 A 三百個いける？"),
            "ABO-2830A 300個いける?",
        )
        self.assertEqual(
            normalize_voice_sales_query("エービーオー ハイフン 08 ピーケーの在庫数を教えてください。"),
            "ABO-08PKの在庫数",
        )
        self.assertEqual(
            normalize_voice_sales_query("ADS 001 BK 五十個ある？"),
            "ADS-001BK 50個ある?",
        )
        self.assertEqual(
            normalize_voice_sales_query("エーケーエス 101 二百五十個確認したいです。"),
            "AKS-101 250個",
        )
        # ダッシュ読み・O/0混同・ひらがなゆれ
        self.assertEqual(
            normalize_voice_sales_query("エービーオー ダッシュ 08の在庫数"),
            "ABO-08の在庫数",
        )
        self.assertEqual(
            normalize_voice_sales_query("ABO-O8の在庫数"),
            "ABO-08の在庫数",
        )
        self.assertEqual(
            normalize_voice_sales_query("ABO-283Oの在庫"),
            "ABO-2830の在庫",
        )
        self.assertEqual(
            normalize_voice_sales_query("かくほざいこ"),
            "確保在庫",
        )
        # 誤爆防止：数字が続かない一般語・会社名ではカタカナ読みを勝手に書き換えない
        self.assertEqual(
            normalize_voice_sales_query("エービーオー商事の売上"),
            "エービーオー商事の売上",
        )

    def test_parse_voice_inventory_and_procurement_queries(self):
        skus = ["ABO-2830A", "ABO-08PK", "ADS-001BK", "ABO-1906"]
        # 音声入力での品番＋漢数字数量＋大口可否
        p1 = parse_sales_query(
            "えーと エービーオー 2830 A 三百個いける？",
            all_customers=["和気産業株式会社"],
            all_skus=skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p1["intent"], "inventory")
        self.assertIn("ABO-2830A", p1["exact_skus"])
        self.assertEqual(p1["req_qty"], 300)

        # 音声入力での発注状況確認
        p2 = parse_sales_query(
            "ABO 08 PK の発注状況を確認したいです。",
            all_customers=["和気産業株式会社"],
            all_skus=skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p2["intent"], "inventory")
        self.assertIn("ABO-08PK", p2["exact_skus"])

        # 要発注アラート一覧の音声質問
        p3 = parse_sales_query(
            "ようはっちゅうの商品ある？",
            all_customers=["和気産業株式会社"],
            all_skus=skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p3["intent"], "inventory")

        # ひらがな「かくほざいこ」→ kakuho_list
        p4 = parse_sales_query(
            "かくほざいこ",
            all_customers=["和気産業株式会社"],
            all_skus=skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p4["intent"], "kakuho_list")

        # 既存の通常テキスト検索が壊れていないことの確認
        p5 = parse_sales_query(
            "ABO-1906の在庫と確保数",
            all_customers=["和気産業株式会社"],
            all_skus=skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p5["intent"], "inventory")
        self.assertIn("ABO-1906", p5["exact_skus"])

        p6 = parse_sales_query(
            "確保割れ一覧",
            all_customers=["和気産業株式会社"],
            all_skus=skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p6["intent"], "inventory")


if __name__ == "__main__":
    unittest.main()
