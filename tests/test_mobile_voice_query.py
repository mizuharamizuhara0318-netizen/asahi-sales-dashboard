# -*- coding: utf-8 -*-
"""
iPhone 音声入力の話し言葉補正（normalize_voice_sales_query）および
チャットからの発注状況・在庫検索ルーティングのダミー単体テスト
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

import pandas as pd

from views.ai_query_parser import (
    build_customer_kana_alias_map,
    normalize_voice_sales_query,
    parse_sales_query,
)
from views.stock_chat_card import (
    _build_mobile_kakuho_cards_html,
    build_single_sku_kakuho_display_df,
    format_kakuho_kubun_label,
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

    def test_sku_separator_misrecognition_normalization(self):
        for raw, exp in [
            ("ABO,08の在庫数", "ABO-08の在庫数"),
            ("ABO、08の在庫数", "ABO-08の在庫数"),
            ("ABO，08", "ABO-08"),
            ("ABO・08", "ABO-08"),
            ("ABO.08", "ABO-08"),
            ("ABO 08", "ABO-08"),
            ("ABOの08", "ABO-08"),
            ("ABO,08 PK 300個いける？", "ABO-08PK 300個いける?"),
        ]:
            with self.subTest(raw=raw):
                self.assertEqual(normalize_voice_sales_query(raw), exp)
        # 一般英単語は品番化しない
        self.assertEqual(normalize_voice_sales_query("TOP 10の売上"), "TOP 10の売上")
        self.assertEqual(normalize_voice_sales_query("JAN 4962644664603"), "JAN 4962644664603")

    def test_customer_kana_alias_resolution(self):
        # 1) 主要得意先の読み別名辞書（マルキン／まるきん -> 丸金株式会社）
        p_mk = parse_sales_query(
            "マルキンの在庫数",
            all_customers=["丸金株式会社", "和気産業株式会社"],
            all_skus=["ABO-08PK"],
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertIn("丸金株式会社", p_mk["customers"])
        self.assertNotIn("マルキン", p_mk["unresolved_terms"])

        # 2) order_r 顧客マスタのカナ列からの自動解決
        dummy_cust_df = pd.DataFrame([
            {"加盟店名": "株式会社テスト商事", "加盟店名カナ": "カブシキガイシャ テストショウジ", "責任者姓カナ": "タナカ"},
        ])
        kana_map = build_customer_kana_alias_map(dummy_cust_df)
        self.assertIn("てすとしょうじ", kana_map)
        p_ts = parse_sales_query(
            "テストショウジの今年度の売上",
            all_customers=["株式会社テスト商事", "丸金株式会社"],
            all_skus=["ABO-08PK"],
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            cust_kana_alias_map=kana_map,
        )
        self.assertEqual(p_ts["intent"], "customer_sales")
        self.assertEqual(p_ts["customers"][0], "株式会社テスト商事")

    def test_single_sku_kakuho_modal_columns_and_mobile_cards(self):
        raw_df = pd.DataFrame([
            {
                "商品コード": "ABO-08PK",
                "商品名": "ダミー商品",
                "受注日": "2026/12/20",
                "受注番号": "1001",
                "得意先名": "丸金株式会社",
                "担当者": "水原",
                "倉庫": "青山",
                "確保残数": 50,
                "納入期日": "2026/12/28",
                "備考": "テスト備考",
            },
            {
                "商品コード": "ABO-08PK",
                "商品名": "ダミー商品",
                "受注日": "2026/12/21",
                "受注番号": "1002",
                "得意先名": "和気産業株式会社",
                "担当者": "小泉",
                "倉庫": "スマレジ在庫確保（1課）",
                "確保残数": 30,
                "納入期日": "",
                "備考": "",
            },
        ])
        disp = build_single_sku_kakuho_display_df(raw_df)
        self.assertEqual(list(disp.columns), ["得意先名", "確保残数", "担当者", "区分", "受注日"])
        self.assertEqual(disp.iloc[0]["区分"], "弥生")
        self.assertEqual(disp.iloc[1]["区分"], "スマレジ(1課)")
        self.assertEqual(format_kakuho_kubun_label("スマレジ在庫確保（2課）"), "スマレジ(2課)")
        mob_html = _build_mobile_kakuho_cards_html(disp, raw_df=raw_df)
        self.assertIn("丸金株式会社", mob_html)
        self.assertIn("50 個", mob_html)
        self.assertIn("スマレジ(1課)", mob_html)


if __name__ == "__main__":
    unittest.main()
