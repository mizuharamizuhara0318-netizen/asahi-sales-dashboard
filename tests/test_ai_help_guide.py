# -*- coding: utf-8 -*-
"""
views/ai_help_guide.py および AIチャット操作ヘルプ意図ルーティングのダミー単体テスト
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

from views.ai_help_guide import (
    HELP_TOPIC_ORDER,
    build_help_guide_result,
    detect_help_guide_topic,
)
from views.ai_query_parser import parse_sales_query


class TestAiHelpGuide(unittest.TestCase):
    def test_detect_help_guide_topics(self):
        cases = [
            ("見積もりの詳しい操作方法教えて", "quote_new"),
            ("新規見積作成・シミュレーターのやり方", "quote_new"),
            ("99999って出たときどうすればいい？", "quote_new"),
            ("簡易見積全般の使い方を教えて", "quote_overview"),
            ("加盟店価格登録用CSV作成のやり方を教えて", "lot_csv"),
            ("言葉入力とコピペで価格変更CSVを一括作成する方法", "lot_chat"),
            ("保存済み見積一覧・スマレジ注文CSV出力のやり方", "saved_smaregi"),
            ("このチャットで何が検索できるか教えて", "chat_search_guide"),
            ("使い方教えて", "chat_search_guide"),
            ("在庫チャットの4つの箱の見方を教えて", "stock_chat"),
        ]
        for query, expected in cases:
            with self.subTest(query=query):
                self.assertEqual(detect_help_guide_topic(query), expected)

    def test_no_false_positive_on_real_sales_and_stock_queries(self):
        non_help_queries = [
            ("和気産業の売上が落ちてる理由と対策を教えて", "cause_diagnosis"),
            ("和気産業におすすめの提案メールを作って", "mail_draft"),
            ("今月なにを売ればいい？", "open_consult"),
            ("和気産業の単価いくら？", "customer_price"),
            ("ABO-2830A 500個いける？", "inventory"),
        ]
        for query, expected_intent in non_help_queries:
            with self.subTest(query=query):
                self.assertIsNone(detect_help_guide_topic(query))
                parsed = parse_sales_query(
                    query,
                    all_customers=["和気産業株式会社"],
                    all_skus=["ABO-2830A"],
                    all_staffs=["水原", "小泉"],
                    valid_ym=["2026年11月", "2026年12月"],
                    latest_ym="2026年12月",
                    fiscal_year=2026,
                    product_name_norms=["ぼうさいといれ"],
                )
                self.assertEqual(parsed["intent"], expected_intent)

    def test_parse_sales_query_routes_to_help_guide(self):
        parsed = parse_sales_query(
            "言葉入力とコピペで価格変更CSVを一括作成する方法を教えて",
            all_customers=["和気産業株式会社"],
            all_skus=["ABO-2830A"],
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(parsed["intent"], "help_guide")
        self.assertEqual(parsed["help_topic"], "lot_chat")

    def test_build_help_guide_result_all_topics(self):
        for tid, _ in HELP_TOPIC_ORDER:
            with self.subTest(topic_id=tid):
                res = build_help_guide_result(tid, raw_query="テスト質問")
                self.assertTrue(res["is_help_guide"])
                self.assertEqual(res["help_topic_id"], tid)
                self.assertTrue(res["title"])
                self.assertIn("STEP", res["help_flow_html"].upper() + "STEP")
                self.assertTrue(res["help_spec"].get("mockup_html"))
                self.assertTrue(res["help_spec"].get("sections"))


if __name__ == "__main__":
    unittest.main()
