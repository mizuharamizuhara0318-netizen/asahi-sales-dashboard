# -*- coding: utf-8 -*-
"""
core/chat_datagen.py のダミーデータ専用自動テスト
（実データCSV/Parquet・認証情報は一切使用しない）
"""
import io
import unittest

import openpyxl
import pandas as pd

from core.chat_datagen import (
    build_bulk_stock_check_df,
    build_buyer_proposal_list_df,
    build_clearance_special_price_df,
    build_price_change_preview_rows,
    fuzzy_match_skus_by_jp_name,
    generate_buyer_proposal_excel_bytes,
    generate_clearance_excel_bytes,
    lookup_historical_price_guides,
    parse_natural_order_or_price_text,
    search_skus_for_buyer_proposal,
)


class TestChatDatagen(unittest.TestCase):
    def setUp(self):
        self.all_skus = ["ABO-2830A", "ABO-2710A", "ABO-08PK", "ADC-312", "NEW-999", "OLD-777"]
        self.companies = ["（手動入力）", "株式会社ナスコム", "株式会社丸藤商事", "和気産業株式会社"]
        self.jan_map = {
            "ABO-2830A": "4962644990001",
            "ABO-2710A": "4962644990002",
            "ABO-08PK": "4962644990003",
            "ADC-312": "4962644990004",
            "NEW-999": "4962644990005",
            "OLD-777": "4962644990006",
        }
        self.title_map = {
            "ABO-2830A": "災害時の緊急トイレ30回分",
            "ABO-2710A": "抗菌消臭 緊急トイレ10回分",
            "ABO-08PK": "防犯ブザー ピンク",
            "ADC-312": "デジタル電池チェッカー",
            "NEW-999": "新商品テストライト",
            "OLD-777": "旧型不動ランタン",
        }
        self.cost_map = {
            "ABO-2830A": 900,
            "ABO-2710A": 300,
            "ABO-08PK": 250,
            "ADC-312": 400,
            "NEW-999": 500,
            "OLD-777": 600,
        }
        self.min_map = {
            "ABO-2830A": 1300,
            "ABO-2710A": 480,
            "ABO-08PK": 400,
            "ADC-312": 650,
            "NEW-999": 850,
            "OLD-777": 950,
        }
        self.std_map = {
            "ABO-2830A": 2500,
            "ABO-2710A": 1000,
            "ABO-08PK": 800,
            "ADC-312": 1500,
            "NEW-999": 1800,
            "OLD-777": 2000,
        }

    def test_parse_multiline_email_and_line_paste(self):
        raw = (
            "ナスコム様 いつもお世話になっております。お見積りお願いします。\n"
            "・ABO-2830A 100個\n"
            "・ABO-2710A × 50\n"
            "・08PK 30個 450円\n"
            "・デジタル電池チェッカー 20個\n"
            "・UNKNOWN-999 10個\n"
        )
        res = parse_natural_order_or_price_text(
            raw,
            all_skus=self.all_skus,
            company_candidates=self.companies,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
            mode="quote",
        )
        self.assertEqual(res["company"], "株式会社ナスコム")
        by_sku = {it["sku"]: it for it in res["items"]}
        self.assertEqual(by_sku["ABO-2830A"]["qty"], 100)
        self.assertEqual(by_sku["ABO-2710A"]["qty"], 50)
        self.assertEqual(by_sku["ABO-08PK"]["qty"], 30)
        self.assertEqual(by_sku["ABO-08PK"]["price"], 450)
        self.assertEqual(by_sku["ADC-312"]["qty"], 20)
        self.assertEqual(len(res["unresolved_lines"]), 1)
        self.assertIn("UNKNOWN-999", res["unresolved_lines"][0])

    def test_bulk_stock_check_4_levels_and_safe_reply(self):
        logi = {
            "ABO-2830A": {"good_qty": 200, "aoyama_good": 120, "nagoya_good": 80, "uninspected_qty": 0, "incoming_qty": 0},
            "ABO-2710A": {"good_qty": 30, "aoyama_good": 30, "nagoya_good": 0, "uninspected_qty": 40, "incoming_qty": 0},
            "ABO-08PK": {"good_qty": 10, "aoyama_good": 10, "nagoya_good": 0, "uninspected_qty": 0, "incoming_qty": 100},
            "ADC-312": {"good_qty": 5, "aoyama_good": 5, "nagoya_good": 0, "uninspected_qty": 0, "incoming_qty": 0},
        }
        yayoi = {"ABO-2830A": 50, "ABO-2710A": 10, "ABO-08PK": 0, "ADC-312": 0}
        hacchu = {"ABO-08PK": {"incoming_date": "12/25"}, "ADC-312": {"discontinued": "処分品"}}
        items = [
            {"sku": "ABO-2830A", "qty": 100},  # 200-50=150 >= 100 -> 即納OK
            {"sku": "ABO-2710A", "qty": 50},   # 30-10=20 < 50, +40=60 >= 50 -> 要検品確認
            {"sku": "ABO-08PK", "qty": 50},    # 10 < 50, +100=110 >= 50 -> 入荷待ち・分納
            {"sku": "ADC-312", "qty": 50},     # 5 < 50 -> 在庫不足
        ]
        df_stk, reply = build_bulk_stock_check_df(
            items, logi_inv_map=logi, yayoi_kakuho_map=yayoi, hacchu_master_map=hacchu, jan_title_dict=self.title_map
        )
        judges = dict(zip(df_stk["商品コード"], df_stk["判定"]))
        self.assertIn("即納OK", judges["ABO-2830A"])
        self.assertIn("要検品", judges["ABO-2710A"])
        self.assertIn("入荷待ち", judges["ABO-08PK"])
        self.assertIn("在庫不足", judges["ADC-312"])
        self.assertIn("12/25", reply)
        self.assertNotIn("原価", reply)
        self.assertNotIn("弥生", reply)

    def test_historical_99999_price_guides_priority(self):
        saved_est = [
            {
                "cust_comp": "株式会社ナスコム",
                "q_date": "2026/11/10",
                "q_no": "20261110-01",
                "items": [
                    {"商品コード": "ABO-2830A", "見積単価": 1450},
                    {"商品コード": "ABO-2710A", "見積単価": 99999},  # 99999は無視されるべき
                ],
            }
        ]
        df_sales = pd.DataFrame([
            {"年月": "2026年10月", "得意先名": "株式会社ナスコム", "商品コード": "ABO-2710A", "数量": 10, "金額": 5200},
            {"年月": "2026年11月", "得意先名": "株式会社丸藤商事", "商品コード": "ADC-312", "数量": 20, "金額": 14000},
        ])
        guides = lookup_historical_price_guides(
            "株式会社ナスコム",
            ["ABO-2830A", "ABO-2710A", "ADC-312"],
            saved_estimates=saved_est,
            df=df_sales,
            cost_master_dict=self.cost_map,
            member_default_min_map=self.min_map,
        )
        g_map = {g["商品コード"]: g for g in guides}
        self.assertEqual(g_map["ABO-2830A"]["推奨参考単価"], 1450)
        self.assertIn("同社過去見積", g_map["ABO-2830A"]["採用根拠"])
        self.assertEqual(g_map["ABO-2710A"]["推奨参考単価"], 520)
        self.assertIn("同社過去売上", g_map["ABO-2710A"]["採用根拠"])
        self.assertEqual(g_map["ADC-312"]["推奨参考単価"], 700)
        self.assertIn("全社過去平均", g_map["ADC-312"]["採用根拠"])

    def test_price_change_auto_nu_and_safety_warnings(self):
        lot_map = {("株式会社ナスコム", "ABO-2830A"): 1500}
        def _fake_det(sk, rk, cust):
            # ABO-08PK はランク価格1100あり、ABO-2710A はどこにも登録なし(99999)
            if sk == "ABO-08PK":
                return self.title_map[sk], self.jan_map[sk], 1100, 250, 400, "1.1倍"
            return self.title_map[sk], self.jan_map[sk], 99999, self.cost_map[sk], self.min_map[sk], "登録無し"

        parsed_items = [
            {"sku": "ABO-2830A", "price": 150},    # 既存ロット→更新(u), 原価900割れ＋-90%桁ミス警告！
            {"sku": "ABO-2710A", "price": 500},    # どこにも登録なし→現行単価99999・新規(n)・正常（99999で誤桁ミスしない！）
            {"sku": "ABO-08PK", "price": 11000},   # ランク1100あり→現行単価1100・新規(n)・+900%桁ミス警告！
        ]
        prev_df, lot_recs, warn_cnt = build_price_change_preview_rows(
            "株式会社ナスコム",
            parsed_items,
            member_cust_sku_map=lot_map,
            cost_master_dict=self.cost_map,
            member_default_min_map=self.min_map,
            jan_title_dict=self.title_map,
            resolve_sku_details_fn=_fake_det,
        )
        self.assertEqual(warn_cnt, 2)
        by_sk = {r["商品コード"]: r for r in lot_recs}
        self.assertEqual(by_sk["ABO-2830A"]["登録区分"], "更新 (u)")
        self.assertEqual(by_sk["ABO-2710A"]["登録区分"], "新規 (n)")
        self.assertEqual(by_sk["ABO-08PK"]["登録区分"], "新規 (n)")
        row_2830 = prev_df[prev_df["商品コード"] == "ABO-2830A"].iloc[0]
        self.assertIn("原価割れ", row_2830["安全チェック"])
        self.assertIn("桁ミス", row_2830["安全チェック"])
        row_2710 = prev_df[prev_df["商品コード"] == "ABO-2710A"].iloc[0]
        self.assertEqual(int(row_2710["現行単価"]), 99999)
        self.assertEqual(row_2710["安全チェック"], "✅ 正常")
        row_08pk = prev_df[prev_df["商品コード"] == "ABO-08PK"].iloc[0]
        self.assertEqual(int(row_08pk["現行単価"]), 1100)
        self.assertIn("桁ミス", row_08pk["安全チェック"])

    def test_clearance_stagnant_excludes_new_products_and_strips_cost_in_excel(self):
        max_dt = pd.Timestamp("2026-12-15")
        df_sales = pd.DataFrame([
            # OLD-777: 1年前に売上あり、直近90日ゼロ → 不動在庫として抽出されるべき
            {"日付_dt": pd.Timestamp("2025-11-01"), "得意先名": "株式会社ナスコム", "商品コード": "OLD-777", "数量": 50, "金額": 50000},
            # NEW-999: 100日前に初登場（180日以内＝新商品）→ 不動在庫から除外されるべき
            {"日付_dt": pd.Timestamp("2026-09-05"), "得意先名": "株式会社丸藤商事", "商品コード": "NEW-999", "数量": 5, "金額": 5000},
            # ABO-2830A: 先月売れているが処分品フラグあり → 処分品として抽出されるべき
            {"日付_dt": pd.Timestamp("2026-11-20"), "得意先名": "和気産業株式会社", "商品コード": "ABO-2830A", "数量": 10, "金額": 15000},
        ])
        logi = {
            "OLD-777": {"good_qty": 100, "uninspected_qty": 0},
            "NEW-999": {"good_qty": 80, "uninspected_qty": 0},
            "ABO-2830A": {"good_qty": 50, "uninspected_qty": 0},
        }
        hacchu = {"ABO-2830A": {"discontinued": "処分品"}}
        clr_df = build_clearance_special_price_df(
            df_sales,
            max_date=max_dt,
            logi_inv_map=logi,
            hacchu_master_map=hacchu,
            cost_master_dict=self.cost_map,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
            jan_std_price_dict=self.std_map,
            member_default_min_map=self.min_map,
            pricing_mode="margin",
            target_margin_pct=10.0,
        )
        skus_out = clr_df["商品コード"].tolist()
        self.assertIn("OLD-777", skus_out)
        self.assertIn("ABO-2830A", skus_out)
        self.assertNotIn("NEW-999", skus_out)
        # 在庫原価金額が大きい順（OLD-777: 100*600=60,000 > ABO-2830A: 50*900=45,000）
        self.assertEqual(skus_out[0], "OLD-777")
        # 利益率10%計算: ceil(600 / 0.9) = 667
        self.assertEqual(int(clr_df[clr_df["商品コード"] == "OLD-777"]["特価単価"].iloc[0]), 667)

        # 社外配布用Excelに原価・粗利・他社名が一切含まれないことを検証
        xlsx_bytes = generate_clearance_excel_bytes(clr_df, customer_name="テスト販売株式会社")
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        ws = wb.active
        all_cells_text = " ".join(
            str(cell.value) for row in ws.iter_rows() for cell in row if cell.value is not None
        )
        self.assertNotIn("原価", all_cells_text)
        self.assertNotIn("粗利", all_cells_text)
        self.assertNotIn("ナスコム", all_cells_text)
        self.assertIn("OLD-777", all_cells_text)

    def test_buyer_proposal_excel_cuts_internal_cost_and_margin(self):
        def _fake_resolve(sk, rank_sel, cust):
            return self.title_map[sk], self.jan_map[sk], self.min_map[sk], self.cost_map[sk], self.min_map[sk], "ロット単価"

        int_df, ext_df = build_buyer_proposal_list_df(
            "株式会社ナスコム",
            ["ABO-2830A", "ABO-2710A"],
            resolve_sku_details_fn=_fake_resolve,
            jan_std_price_dict=self.std_map,
            logi_inv_map={"ABO-2830A": {"good_qty": 50}, "ABO-2710A": {"good_qty": 0}},
        )
        self.assertIn("単価原価", int_df.columns)
        self.assertNotIn("単価原価", ext_df.columns)
        self.assertNotIn("粗利率", ext_df.columns)

        bp_bytes = generate_buyer_proposal_excel_bytes(ext_df, customer_name="株式会社ナスコム")
        wb = openpyxl.load_workbook(io.BytesIO(bp_bytes))
        ws = wb.active
        all_txt = " ".join(str(c.value) for r in ws.iter_rows() for c in r if c.value is not None)
        self.assertNotIn("原価", all_txt)
        self.assertNotIn("粗利", all_txt)
        self.assertIn("ABO-2830A", all_txt)
        self.assertIn("即納可", all_txt)

    def test_variant_color_choices_abo08_and_japanese_fuzzy_search(self):
        # 本番と同じく親コード "ABO-08" / "ADS-001" が JAN無しで all_skus に混ざっている状態でもカラー選択へ回ること！
        skus_var = ["ABO-08", "ABO-08PK", "ABO-08BL", "ABO-08YE", "ABO-080", "ADS-001", "ADS-001BK", "ADS-001WH", "AKS-101"]
        jans_var = {
            "ABO-08PK": "4962644111111", "ABO-08BL": "4962644111112", "ABO-08YE": "4962644111113",
            "ADS-001BK": "4962644222221", "ADS-001WH": "4962644222222", "AKS-101": "4962644333331",
        }
        titles_var = {
            "ABO-08PK": "防犯ブザー ピンク",
            "ABO-08BL": "防犯ブザー ブルー",
            "ABO-08YE": "防犯ブザー イエロー",
            "ABO-080": "別商品テスト",
            "ADS-001BK": "段ボールストッカー",
            "ADS-001WH": "段ボールストッカー",
            "AKS-101": "簡単取付 ドアレバー",
        }
        # 1) 親コード ADS-001 / ABO-08 がマスタに存在しても JAN無し＆子カラー2色以上 → 必ず variant_choices へ！
        res_v = parse_natural_order_or_price_text(
            "株式会社ナスコム様\nADS-001 100個\nABO-08 50個",
            all_skus=skus_var,
            company_candidates=self.companies,
            jan_master_dict=jans_var,
            jan_title_dict=titles_var,
            mode="quote",
        )
        self.assertEqual(res_v["company"], "株式会社ナスコム")
        self.assertEqual(res_v["items"], [])
        self.assertEqual(len(res_v["variant_choices"]), 2)
        by_b = {v["base_code"]: v for v in res_v["variant_choices"]}
        self.assertEqual(by_b["ABO-08"]["candidates"], ["ABO-08BL", "ABO-08PK", "ABO-08YE"])
        self.assertEqual(by_b["ABO-08"]["qty"], 50)
        self.assertEqual(by_b["ADS-001"]["candidates"], ["ADS-001BK", "ADS-001WH"])
        self.assertEqual(by_b["ADS-001"]["qty"], 100)

        # 2) 日本語商品名のあいまい検索（ダンボールストッカー・ぶざー・どあのぶればー）
        fz1 = [s for s, _ in fuzzy_match_skus_by_jp_name("ダンボールストッカー", titles_var)]
        self.assertEqual(set(fz1), {"ADS-001BK", "ADS-001WH"})
        fz2 = [s for s, _ in fuzzy_match_skus_by_jp_name("ぶざー", titles_var)]
        self.assertEqual(set(fz2), {"ABO-08PK", "ABO-08BL", "ABO-08YE"})
        fz3 = [s for s, _ in fuzzy_match_skus_by_jp_name("どあのぶればー", titles_var)]
        self.assertEqual(fz3, ["AKS-101"])

    def test_regression_audit_fixes_price_parse_edge_cases_and_bulk_rt_stock(self):
        # 1) カンマのみ(,円/,個)でValueErrorクラッシュせず、1200円→1000円の新単価(末尾)を取得すること
        raw_p = (
            "株式会社ナスコム test@1234.co.jp 12/25予定\n"
            "ABO-2830A 1200円から1000円に変更 ,円\n"
            "450円 08PK 30個\n"
        )
        r_p = parse_natural_order_or_price_text(
            raw_p, all_skus=self.all_skus, company_candidates=self.companies,
            jan_master_dict=self.jan_map, jan_title_dict=self.title_map, mode="price",
        )
        by_sk_p = {it["sku"]: it for it in r_p["items"]}
        self.assertEqual(by_sk_p["ABO-2830A"]["price"], 1000)
        self.assertEqual(by_sk_p["ABO-08PK"]["price"], 450)
        self.assertEqual(by_sk_p["ABO-08PK"]["qty"], 30)

        # 2) build_bulk_stock_check_df が B2B差引・鮮度Cロック・過去日ガードを反映すること
        logi = {"ABO-2830A": {"good_qty": 100, "avail_qty": 100, "has_avail_col": True, "aoyama_avail": 100, "nagoya_avail": 0}}
        df_c, _ = build_bulk_stock_check_df(
            [{"sku": "ABO-2830A", "qty": 50}],
            logi_inv_map=logi,
            b2b_rt_summary={"today_shipped_map": {"ABO-2830A": 20}, "unshipped_map": {}},
            freshness_info={"grade": "C", "lock_immediate_ok": True},
        )
        self.assertEqual(int(df_c.iloc[0]["即納可能数"]), 80)
        self.assertIn("鮮度C", df_c.iloc[0]["判定"])

        # 3) 単価未指定（price=None）の価格変更は警告カウントされること
        _, _, w_none = build_price_change_preview_rows(
            "株式会社ナスコム",
            [{"sku": "ABO-2830A", "price": None}],
            member_cust_sku_map={("株式会社ナスコム", "ABO-2830A"): 1500},
            cost_master_dict=self.cost_map,
            member_default_min_map=self.min_map,
            jan_title_dict=self.title_map,
        )
        self.assertEqual(w_none, 1)

        # 4) 特価単価0円の社外Excelは「要お見積り」出力＆8列タイトル結合が一致すること
        df_zero = pd.DataFrame([{
            "商品コード": "OLD-777", "商品名": "旧型", "JANコード": "4962644990006",
            "参考上代": 2000, "特価単価": 0, "有効在庫数": 10, "対象区分": "🔴 処分品",
        }])
        xb = generate_clearance_excel_bytes(df_zero, include_std_price=True)
        wb = openpyxl.load_workbook(io.BytesIO(xb))
        ws = wb.active
        self.assertIn("A1:H1", [str(rng) for rng in ws.merged_cells.ranges])
        vals_row5 = [ws.cell(row=5, column=c).value for c in range(1, 9)]
        self.assertIn("要お見積り", vals_row5)

    def test_buyer_proposal_multi_category_and_fuzzy_search(self):
        skus_bp = [
            "ADS-001", "ADS-001BK", "ADS-001WH",
            "ABO-2830A", "ABO-2710A", "ABO-999",
            "ABO-08", "ABO-08PK", "ADC-205",
            "AKS-101", "ADC-312",
        ]
        jans_bp = {
            "ADS-001BK": "4962644222221",
            "ADS-001WH": "4962644222222",
            "ABO-2830A": "4962644990001",
            "ABO-2710A": "4962644990002",
            "ABO-999": "4962644990099",
            "ABO-08PK": "4962644990003",
            "ADC-205": "4962644990205",
            "AKS-101": "4962644333331",
            "ADC-312": "4962644990004",
        }
        titles_bp = {
            "ADS-001BK": "段ボールストッカー ブラック",
            "ADS-001WH": "段ボールストッカー ホワイト",
            "ABO-2830A": "災害時の緊急トイレ30回分",
            "ABO-2710A": "簡易便座セット",
            "ABO-999": "非常用ウォーターバッグ",
            "ABO-08PK": "防犯ブザー ピンク",
            "ADC-205": "屋外用ダミーカメラ",
            "AKS-101": "簡単取付 ドアレバー",
            "ADC-312": "デジタル電池チェッカー",
        }
        raw_titles_bp = {
            "ABO-999": "【防災】非常用ウォーターバッグ",
        }

        # 1) 画像と同じ「ダンボールストッカー」→ 表記ゆれ「段ボールストッカー」2色がヒットし、JAN無し親ADS-001は混ざらないこと
        r_dan = search_skus_for_buyer_proposal(
            "ダンボールストッカー",
            all_skus=skus_bp,
            jan_title_dict=titles_bp,
            jan_master_dict=jans_bp,
        )
        self.assertEqual(set(r_dan["skus"]), {"ADS-001BK", "ADS-001WH"})
        self.assertNotIn("ADS-001", r_dan["skus"])

        # 2) 「防災　防犯　トイレ」複数カテゴリ（全角スペース区切り）で防災・防犯・トイレ全商品がまとめてOR抽出されること
        r_multi = search_skus_for_buyer_proposal(
            "防災　防犯　トイレ",
            all_skus=skus_bp,
            jan_title_dict=titles_bp,
            raw_prod_title_map=raw_titles_bp,
            jan_master_dict=jans_bp,
            combine_mode="or",
        )
        self.assertEqual(
            set(r_multi["skus"]),
            {"ABO-2830A", "ABO-2710A", "ABO-999", "ABO-08PK", "ADC-205"},
        )
        # 防災×トイレの両方に該当する ABO-2830A が最上位に来ること
        self.assertEqual(r_multi["skus"][0], "ABO-2830A")

        # 3) AND絞り込みモード（「防災 トイレ」）では両方該当する ABO-2830A のみに絞られること
        r_and = search_skus_for_buyer_proposal(
            "防災 トイレ",
            all_skus=skus_bp,
            jan_title_dict=titles_bp,
            raw_prod_title_map=raw_titles_bp,
            jan_master_dict=jans_bp,
            combine_mode="and",
        )
        self.assertEqual(r_and["skus"], ["ABO-2830A"])

        # 4) あいまい商品名＋親品番＋カテゴリの混在入力でも一括抽出できること
        r_mix = search_skus_for_buyer_proposal(
            "どあのぶればー ADS-001 電池",
            all_skus=skus_bp,
            jan_title_dict=titles_bp,
            jan_master_dict=jans_bp,
        )
        self.assertEqual(set(r_mix["skus"]), {"AKS-101", "ADS-001BK", "ADS-001WH", "ADC-312"})


if __name__ == "__main__":
    unittest.main()
