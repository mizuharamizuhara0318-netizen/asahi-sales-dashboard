# -*- coding: utf-8 -*-
"""
views/ai_assistant_view.py のダミーデータ単体テスト
※実データCSV/Parquet・認証情報・外部API通信は一切使用しない
"""
import io
import re
import unicodedata
import unittest

import openpyxl
import pandas as pd

from views.ai_assistant_view import (
    _norm_search_text,
    parse_sales_query,
    execute_customer_price_query,
    execute_product_sales_query,
    execute_customer_sales_query,
    execute_staff_summary_query,
    execute_inventory_query,
    generate_multisheet_excel_bytes,
)


def _dummy_norm_comp(s):
    return re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", str(s or "")))


def _make_dummy_df():
    return pd.DataFrame([
        # 防災ライト系
        {"年月": "2026年08月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "ABO-08PK", "商品名": "防災ライトピンク", "数量": 10, "金額": 10000, "粗利額": 5000},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "ABO-08PK", "商品名": "防災ライトピンク", "数量": 20, "金額": 20000, "粗利額": 10000},
        {"年月": "2026年11月", "担当者": "小泉", "得意先名": "B電機株式会社", "商品コード": "ABO-08BL", "商品名": "防災ライトブルー", "数量": 15, "金額": 15000, "粗利額": 7500},
        {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "ABO-08PK", "商品名": "防災ライトピンク", "数量": 30, "金額": 30000, "粗利額": 15000},
        # 緊急トイレ系（単価が安く数量が多い品番 vs 単価が高く金額が大きい品番で、売れ数順 vs 金額順を検証）
        {"年月": "2026年11月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 500, "金額": 250000, "粗利額": 125000},
        {"年月": "2026年11月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "ABO-200100", "商品名": "防臭・抗菌・消臭 緊急トイレ100回分", "数量": 100, "金額": 400000, "粗利額": 200000},
        {"年月": "2026年11月", "担当者": "松平", "得意先名": "株式会社くらしダミー", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 800, "金額": 400000, "粗利額": 200000},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "スマイルキッズ自社", "商品コード": "ABO-200100", "商品名": "防臭・抗菌・消臭 緊急トイレ100回分", "数量": 50, "金額": 200000, "粗利額": 100000},
        {"年月": "2025年11月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 200, "金額": 100000, "粗利額": 50000},
    ])


class TestAIAssistantView(unittest.TestCase):
    def test_parse_sales_query_intents_and_periods(self):
        p_norms = [
            _norm_search_text("ABO-08PK 防災ライトピンク"),
            _norm_search_text("ABO-20010 防臭・抗菌・消臭 緊急トイレ10回分"),
            _norm_search_text("HAS-01 ステンレスはさみ"),
        ]
        common = dict(
            all_customers=["株式会社テスト商事", "B電機株式会社", "株式会社ダミー総合防災", "株式会社ダミー産業"],
            all_skus=["ABO-08PK", "ABO-08BL", "ABA-507WH", "ABO-20010", "ABO-200100"],
            all_staffs=["水原", "小泉", "川村"],
            valid_ym=["2025年11月", "2026年08月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=p_norms,
            active_bookmark_staff="水原",
        )
        # 1) 商品シリーズ売上
        p1 = parse_sales_query("ABO-08 の今年度の全体販売金額を出して", **common)
        self.assertEqual(p1["intent"], "product_sales")
        self.assertEqual(p1["s_ym"], "2026年07月")
        self.assertEqual(p1["e_ym"], "2026年12月")
        self.assertEqual(len(p1["prefix_skus"]), 1)
        self.assertEqual(p1["prefix_skus"][0][1], ["ABO-08BL", "ABO-08PK"])
        self.assertEqual(p1["sort_by"], "sales")

        # 2) 日本語商品名キーワード（緊急トイレ）＋前月＋売れ数順＋商品別と会社別
        p_t = parse_sales_query("先月の緊急トイレの売れ数を商品別と会社別で出して", **common)
        self.assertEqual(p_t["intent"], "product_sales")
        self.assertEqual(p_t["product_keywords"], ["緊急トイレ"])
        self.assertEqual(p_t["customers"], [])
        self.assertEqual(p_t["s_ym"], "2026年11月")
        self.assertEqual(p_t["e_ym"], "2026年11月")
        self.assertEqual(p_t["sort_by"], "qty")
        self.assertEqual(p_t["axes"], ["product", "customer"])

        # 3) 商品名「防災」が会社名「株式会社ダミー総合防災」へ誤爆しないこと
        p_b = parse_sales_query("先月の防災の売上を出して", **common)
        self.assertEqual(p_b["intent"], "product_sales")
        self.assertEqual(p_b["customers"], [])
        self.assertEqual(p_b["product_keywords"], ["防災"])

        # 4) ひらがな助詞文字を含む商品名「はさみ」が途中で切れないこと
        p_h = parse_sales_query("先月のはさみの売上を出して", **common)
        self.assertEqual(p_h["intent"], "product_sales")
        self.assertEqual(p_h["product_keywords"], ["はさみ"])

        # 5) 値上げ用・社別価格登録＋10%値上げ試算
        p2 = parse_sales_query("テスト商事に10%値上げをするから現状の価格登録データを出して", **common)
        self.assertEqual(p2["intent"], "customer_price")
        self.assertEqual(p2["customers"][0], "株式会社テスト商事")
        self.assertEqual(p2["raise_pct"], 10.0)

        # 6) 自分の今月達成率＋落ちている得意先（diff_asc）
        p3 = parse_sales_query("自分の今月の達成率と落ちている得意先を教えて", **common)
        self.assertEqual(p3["intent"], "staff_summary")
        self.assertEqual(p3["staff"], "水原")
        self.assertEqual(p3["s_ym"], "2026年12月")
        self.assertEqual(p3["sort_by"], "diff_asc")

        # 7) 商品指定なしの全社売上（余計な商品キーワードを誤抽出しない）
        p_all = parse_sales_query("先月の売上を会社別で出して", **common)
        self.assertEqual(p_all["intent"], "company_overview")
        self.assertEqual(p_all["product_keywords"], [])
        self.assertEqual(p_all["sort_by"], "sales")
        self.assertEqual(p_all["axes"], ["customer"])

        # 8) 在庫確認
        p4 = parse_sales_query("ABA-507WHの在庫と確保数を教えて", **common)
        self.assertEqual(p4["intent"], "inventory")
        self.assertEqual(p4["exact_skus"], ["ABA-507WH"])

    def test_execute_product_sales_japanese_keyword_sort_and_tabs(self):
        df = _make_dummy_df()
        # 2026年11月の「緊急トイレ」:
        # ABO-20010: 数量 500+800=1300個 / 金額 250,000+400,000=650,000円
        # ABO-200100: 数量 100+50=150個 / 金額 400,000+200,000=600,000円
        # 合計: 1,450個 / 1,250,000円 / 3社・2品番（スマイルキッズ含め売上分析画面と一致）
        res = execute_product_sales_query(
            [], [], df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
            product_keywords=["緊急トイレ"],
            sort_by="qty",
            axes=["product", "customer"],
            exclude_smilekids=False,
        )
        self.assertIn("¥1,250,000", res["summary_md"])
        self.assertIn("1,450 個", res["summary_md"])
        self.assertIn("3 社・2 品番", res["summary_md"])
        self.assertEqual(len(res["tabs"]), 4)
        self.assertTrue(res["tabs"][0][0].startswith("📦 商品別"))
        self.assertTrue(res["tabs"][1][0].startswith("🏢 会社別"))
        self.assertTrue(res["tabs"][2][0].startswith("🔀 会社×商品クロス"))
        self.assertTrue(res["tabs"][3][0].startswith("📅 月別推移"))

        prod_df = res["tabs"][0][1]
        cust_df = res["tabs"][1][1]
        # 商品別：数量順で ABO-20010 (1300個) が1位
        self.assertEqual(prod_df.iloc[0]["商品コード"], "ABO-20010")
        self.assertEqual(int(prod_df.iloc[0]["数量"]), 1300)
        # 会社別：数量順で 株式会社くらしダミー (800個, ¥400,000) が 株式会社ダミー産業 (600個, ¥650,000) より上位
        self.assertEqual(cust_df.iloc[0]["得意先名"], "株式会社くらしダミー")
        self.assertEqual(int(cust_df.iloc[0]["数量"]), 800)
        self.assertEqual(cust_df.iloc[1]["得意先名"], "株式会社ダミー産業")
        self.assertEqual(int(cust_df.iloc[1]["数量"]), 600)

        # 会社×商品の複合絞り込み
        res_comb = execute_product_sales_query(
            [], [], df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
            product_keywords=["緊急トイレ"],
            customer_filter="株式会社ダミー産業",
            sort_by="sales",
        )
        self.assertIn("¥650,000", res_comb["summary_md"])
        self.assertIn("600 個", res_comb["summary_md"])
        # 金額順なら ABO-200100 (¥400,000) が1位
        self.assertEqual(res_comb["tabs"][0][1].iloc[0]["商品コード"], "ABO-200100")

    def test_generate_multisheet_excel_bytes(self):
        df = _make_dummy_df()
        res = execute_product_sales_query(
            [], [], df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
            product_keywords=["緊急トイレ"],
            sort_by="qty",
            axes=["product", "customer"],
        )
        sheets = [
            ("商品別", res["tabs"][0][1]),
            ("会社別", res["tabs"][1][1]),
            ("月別推移", res["tabs"][3][1]),
        ]
        xlsx_bytes = generate_multisheet_excel_bytes(sheets, summary_rows=res["summary_rows"])
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertEqual(wb.sheetnames, ["サマリー", "商品別", "会社別", "月別推移"])

        # 商品別シート（1列目が順位 -> 合計行は2列目に「合計」、数量合計=1450、販売金額合計=1250000）
        ws_p = wb["商品別"]
        last_r = ws_p.max_row
        self.assertEqual(ws_p.cell(last_r, 2).value, "合計")
        self.assertEqual(ws_p.cell(last_r, 4).value, 1450)
        self.assertEqual(ws_p.cell(last_r, 6).value, 1250000)
        self.assertEqual(ws_p.cell(2, 4).number_format, "#,##0")

        # 月別推移シート（1列目が年月 -> 合計行は1列目に「合計」、2列目に数量合計=1450）
        ws_m = wb["月別推移"]
        last_rm = ws_m.max_row
        self.assertEqual(ws_m.cell(last_rm, 1).value, "合計")
        self.assertEqual(ws_m.cell(last_rm, 2).value, 1450)
        self.assertEqual(ws_m.cell(last_rm, 3).value, 1250000)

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

        # 担当者サマリー：デフォルトは売れ順（売上金額高い順）
        res_s_sales = execute_staff_summary_query(
            "", df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            staff_target_master={"水原": {"monthly": {11: 25000}, "annual": 300000}},
            valid_ym=["2026年11月"],
            sort_by="sales",
        )
        self.assertEqual(res_s_sales["df"].iloc[0]["得意先名"], "株式会社ダミー産業")

        # 担当者サマリー：diff_asc（落ちている順）
        res_s_drop = execute_staff_summary_query(
            "", df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            staff_target_master={"水原": {"monthly": {11: 25000}, "annual": 300000}},
            valid_ym=["2026年11月"],
            sort_by="diff_asc",
        )
        self.assertEqual(res_s_drop["df"].iloc[0]["得意先名"], "株式会社テスト商事")
        self.assertEqual(int(res_s_drop["df"].iloc[0]["増減額"]), -10000)

        # 在庫照会（日本語キーワード対応も確認）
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
