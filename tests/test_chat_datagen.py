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
    build_customer_master_entries,
    build_price_change_preview_rows,
    build_quote_copilot_response,
    evaluate_quote_stock_shortage,
    format_customer_candidate_label,
    fuzzy_match_skus_by_jp_name,
    generate_buyer_proposal_excel_bytes,
    generate_clearance_excel_bytes,
    lookup_historical_price_guides,
    parse_natural_order_or_price_text,
    resolve_company_candidates_from_text,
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

    def test_quote_copilot_stock_aggregation_no_data_and_margin_exclusions(self):
        # 1) 同一商品コード複数行合算（ABO-2830A: 50+60=110 vs 在庫100 -> 不足 -10）
        # 2) 在庫データに存在しない品番（NO-STK-001）-> 不足ではなく「要確認（在庫データなし）」
        # 3) ¥99,999（登録無し）と単価原価=0（原価未登録）は粗利改善で警告抽出し集計から完全除外
        quote_ctx = {
            "staff": "テスト担当",
            "cust_comp": "株式会社サンプル商事",
            "cust_person": "山田 様",
            "q_no": "20261216-01",
            "q_date": "2026-12-16",
            "q_exp_date": "2027-01-15",
            "q_payment": "銀行振込",
            "shipping_fee": 0,
            "items": [
                # ABO-2830A を2行に分割（50個 + 60個 = 計110個）
                {"商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 50, "見積単価": 1200, "単価原価": 900, "最低下代": 1300, "適用ランク": "ロット単価", "合計金額": 60000, "粗利額": 15000, "粗利率": "25.0%"},
                {"商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 60, "見積単価": 1200, "単価原価": 900, "最低下代": 1300, "適用ランク": "ロット単価", "合計金額": 72000, "粗利額": 18000, "粗利率": "25.0%"},
                # 充足品番（良好粗利）
                {"商品コード": "ABO-2710A", "商品名": "抗菌消臭 緊急トイレ10回分", "数量": 20, "見積単価": 600, "単価原価": 300, "最低下代": 480, "適用ランク": "1.2倍", "合計金額": 12000, "粗利額": 6000, "粗利率": "50.0%"},
                # 在庫マスタ未登録品番 かつ 価格未登録 ¥99,999
                {"商品コード": "NO-STK-001", "商品名": "特注テスト品", "数量": 10, "見積単価": 99999, "単価原価": 500, "最低下代": 0, "適用ランク": "登録無し", "合計金額": 999990, "粗利額": 994990, "粗利率": "99.5%"},
                # 原価未登録（単価原価=0）
                {"商品コード": "ABO-08PK", "商品名": "防犯ブザー ピンク", "数量": 10, "見積単価": 500, "単価原価": 0, "最低下代": 400, "適用ランク": "手動入力", "合計金額": 5000, "粗利額": 5000, "粗利率": "100.0%"},
            ],
            "totals": {"tot_qty": 150, "tot_sales": 1148990, "tax": 114899, "grand_total": 1263889, "tot_profit": 1038990, "tot_margin": 90.4},
        }
        logi_map = {
            "ABO-2830A": {"good_qty": 100, "avail_qty": 100, "has_avail_col": True, "aoyama_avail": 100, "nagoya_avail": 0, "uninspected_qty": 0, "incoming_qty": 0},
            "ABO-2710A": {"good_qty": 50, "avail_qty": 50, "has_avail_col": True, "aoyama_avail": 50, "nagoya_avail": 0, "uninspected_qty": 0, "incoming_qty": 0},
            "ABO-08PK": {"good_qty": 30, "avail_qty": 30, "has_avail_col": True, "aoyama_avail": 30, "nagoya_avail": 0, "uninspected_qty": 0, "incoming_qty": 0},
        }

        ev = evaluate_quote_stock_shortage(
            quote_ctx,
            logi_inv_map=logi_map,
            jan_title_dict=self.title_map,
        )
        by_sk = {r["sku"]: r for r in ev["rows"]}
        # 重複行合算チェック：50+60=110個 vs 在庫100個 -> 不足(-10)
        self.assertEqual(by_sk["ABO-2830A"]["line_count"], 2)
        self.assertEqual(by_sk["ABO-2830A"]["req_qty"], 110)
        self.assertEqual(by_sk["ABO-2830A"]["diff_qty"], -10)
        self.assertEqual(by_sk["ABO-2830A"]["judge_group"], "shortage")
        self.assertIn("不足", by_sk["ABO-2830A"]["judge_label"])
        # 充足チェック
        self.assertEqual(by_sk["ABO-2710A"]["judge_group"], "ok")
        self.assertEqual(by_sk["ABO-2710A"]["diff_qty"], 30)
        # 在庫データなし品番は不足ではなく「要確認（在庫データなし）」
        self.assertEqual(by_sk["NO-STK-001"]["status_code"], "NO_DATA")
        self.assertEqual(by_sk["NO-STK-001"]["judge_group"], "check")
        self.assertIn("要確認（在庫データなし）", by_sk["NO-STK-001"]["judge_label"])
        self.assertEqual(ev["summary"]["no_data_count"], 1)
        self.assertEqual(ev["summary"]["shortage_count"], 1)
        self.assertEqual(ev["summary"]["ok_count"], 2)

        # アクション1：📦 在庫・欠品チェック
        res_stk = build_quote_copilot_response("stock_check", quote_ctx, stock_eval=ev)
        self.assertFalse(res_stk["is_empty"])
        self.assertIn("2行合算", " ".join(res_stk["insights"]))
        self.assertIn("在庫データなし", " ".join(res_stk["insights"]))

        # アクション2：✉️ 見積案内メール作成（社外秘非混入＆¥99,999安全置換＆在庫突合反映）
        res_mail = build_quote_copilot_response("quote_mail", quote_ctx, stock_eval=ev)
        self.assertNotIn("原価", res_mail["draft_text"])
        self.assertNotIn("粗利", res_mail["draft_text"])
        self.assertNotIn("弥生", res_mail["draft_text"])
        self.assertNotIn("99,999", res_mail["draft_text"])
        self.assertIn("別途お見積り", res_mail["draft_text"])
        self.assertIn("ABO-2830A", res_mail["draft_text"])

        # アクション3：💰 粗利アップ改善案（¥99,999と原価0円は警告抽出し集計から除外）
        res_mgn = build_quote_copilot_response("margin_improve", quote_ctx, stock_eval=ev)
        self.assertEqual(res_mgn["valid_summary"]["valid_count"], 3)
        self.assertEqual(res_mgn["valid_summary"]["excluded_count"], 2)
        # 有効3行のみ合計：60,000 + 72,000 + 12,000 = 144,000（999,990や5,000は絶対に含まれない！）
        self.assertEqual(res_mgn["valid_summary"]["sales"], 144000)
        # 有効3行のみ粗利：15,000 + 18,000 + 6,000 = 39,000
        self.assertEqual(res_mgn["valid_summary"]["profit"], 39000)
        excl_skus = {r["商品コード"] for r in res_mgn["excluded_warning_rows"]}
        self.assertEqual(excl_skus, {"NO-STK-001", "ABO-08PK"})

        # アクション4：🗣️ 商談トーク・想定Q&A
        res_talk = build_quote_copilot_response("sales_talk", quote_ctx, stock_eval=ev)
        self.assertIn("想定Q&A", res_talk["draft_text"])
        self.assertIn("株式会社サンプル商事", res_talk["draft_text"])

        # 空明細時の安全ハンドリング（エラーにならず案内メッセージを返す）
        res_empty = build_quote_copilot_response("stock_check", {"items": []})
        self.assertTrue(res_empty["is_empty"])
        self.assertIn("先に見積明細を入力してください", res_empty["summary_md"])

    def test_company_partial_match_single_multi_and_unmatched(self):
        # 1) 1件一致：略称「アスクル」→ 括弧付きマスタ「アスクル株式会社（NB口座）」へ自動一致
        cands_single = ["（手動入力）", "アスクル株式会社（NB口座）", "株式会社ナスコム"]
        m1, h1 = resolve_company_candidates_from_text("アスクル\nABO-2830A 100個", cands_single)
        self.assertEqual(m1, ["アスクル株式会社（NB口座）"])
        self.assertEqual(h1, "")
        p1 = parse_natural_order_or_price_text(
            "アスクル\nABO-2830A 100個",
            all_skus=self.all_skus,
            company_candidates=cands_single,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        self.assertEqual(p1["company"], "アスクル株式会社（NB口座）")
        self.assertEqual(p1["company_matches"], ["アスクル株式会社（NB口座）"])

        # 法人格表記ゆれ・半角カナ・スペース吸収
        m_norm, _ = resolve_company_candidates_from_text("（株） ﾅｽｺﾑ 様\nABO-2830A 10個", cands_single)
        self.assertEqual(m_norm, ["株式会社ナスコム"])

        # 2) 複数件一致：口座が複数ある場合は全候補を返し、フル指定なら1社確定
        cands_multi = ["（手動入力）", "アスクル株式会社（NB口座）", "アスクル株式会社（PB口座）", "株式会社ナスコム"]
        m2, h2 = resolve_company_candidates_from_text("アスクル\nABO-2830A 100個", cands_multi)
        self.assertEqual(m2, ["アスクル株式会社（NB口座）", "アスクル株式会社（PB口座）"])
        self.assertEqual(h2, "")
        p2 = parse_natural_order_or_price_text(
            "アスクル\nABO-2830A 100個",
            all_skus=self.all_skus,
            company_candidates=cands_multi,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        self.assertEqual(p2["company"], "")
        self.assertEqual(len(p2["company_matches"]), 2)

        m2_exact, _ = resolve_company_candidates_from_text("アスクル株式会社（PB口座）\nABO-2830A 100個", cands_multi)
        self.assertEqual(m2_exact, ["アスクル株式会社（PB口座）"])

        # 3) 0件一致：マスタ未登録の社名は company_matches=[] かつ company_hint に仮社名を返す
        m3, h3 = resolve_company_candidates_from_text("未登録テスト商事株式会社様\nABO-2830A 10個", cands_multi)
        self.assertEqual(m3, [])
        self.assertEqual(h3, "未登録テスト商事株式会社")

        # 4) 末尾コード付き社名（例：アズワン株式会社-6636）に略称「アズワン」で1発一致すること
        cands_code = ["（手動入力）", "アズワン株式会社-6636", "株式会社ナスコム"]
        m4, h4 = resolve_company_candidates_from_text("アズワン ASH-10BL 860円", cands_code)
        self.assertEqual(m4, ["アズワン株式会社-6636"])
        self.assertEqual(h4, "")

    def test_askul_waki_marufuji_multi_branch_preserved_and_labeled(self):
        # 1) 「アスクル」検索で NB口座 / PB口座 の両方が候補に出ること（括弧なし本社行が混在しても落ちないこと）
        df_dummy_cust = pd.DataFrame(
            [
                # アスクル（NB / PB）
                ["アスクル株式会社（NB口座）", "", "東京都", "江東区豊洲3-2-3", "1210", "1.2倍", "アスクル株式会社（NB口座）"],
                ["アスクル株式会社（PB口座）", "", "東京都", "江東区豊洲3-2-3", "1211", "オープン価格", "アスクル株式会社（PB口座）"],
                # 和気産業：同一会社名＋別列支店名、およびインライン拠点表記の混在ダミーデータ
                ["和気産業株式会社", "大阪本館配送", "大阪府", "東大阪市南上小阪1-1", "128370", "1.1倍", "和気産業株式会社"],
                ["和気産業株式会社", "福岡店", "福岡県", "糟屋郡粕屋町江辻2-2", "128340", "1.1倍", "和気産業株式会社"],
                ["和気産業株式会社", "東京店", "埼玉県", "さいたま市桜区田島3-3", "128320", "1.15倍", "和気産業株式会社(旧メモ)"],
                # 丸藤：同一会社名（別列拠点なし・住所とコード違い）＋スペース付き拠点名
                ["株式会社 丸藤", "", "兵庫県", "神戸市灘区灘浜町1-1", "127400", "オープン価格", "株式会社 丸藤"],
                ["株式会社 丸藤　東日本", "", "千葉県", "野田市泉3-4", "127410", "オープン価格", "株式会社 丸藤　東日本"],
                ["株式会社 丸藤 九州営業グループ", "", "福岡県", "福岡市東区箱崎ふ頭5-6", "127430", "オープン価格", "株式会社 丸藤 九州営業グループ"],
                # さらに同一会社名で拠点列も空・住所とコードのみ異なるケース
                ["テスト多拠点商事株式会社", "", "大阪府", "大阪市北区梅田1-2-3", "9001", "1.1倍", ""],
                ["テスト多拠点商事株式会社", "", "愛知県", "名古屋市中区栄4-5-6", "9002", "1.2倍", ""],
            ],
            # 実マスタ同様に重複列名「加盟店名」が末尾にある構造も再現
            columns=["加盟店名", "支店名", "都道府県", "住所１", "加盟店コード", "加盟店ランク", "加盟店名"],
        )

        built = build_customer_master_entries(
            df_dummy_cust,
            normalize_rank_fn=lambda v, **kw: str(v).strip() if str(v).strip() in ("1.1倍", "1.15倍", "1.2倍") else "",
        )
        opts = built["cust_options"]
        lk = built["cust_lookup"]
        rkm = built["cust_rank_map"]

        # 全10行が1行も重複排除で潰れず（先頭の手動入力＋10件＝11件）保持されること
        self.assertEqual(len(opts), 11)

        # アスクル検索 → NB口座 / PB口座 の両方が返り、ラベルに口座名・住所・コードが入ること
        m_askul, h_askul = resolve_company_candidates_from_text("アスクル\nABO-2830A 50個", opts, cust_lookup=lk)
        self.assertEqual(m_askul, ["アスクル株式会社（NB口座）", "アスクル株式会社（PB口座）"])
        self.assertEqual(h_askul, "")
        lbl_nb = format_customer_candidate_label(m_askul[0], lk)
        lbl_pb = format_customer_candidate_label(m_askul[1], lk)
        self.assertIn("NB口座", lbl_nb)
        self.assertIn("1210", lbl_nb)
        self.assertIn("PB口座", lbl_pb)
        self.assertIn("1211", lbl_pb)

        # 和気産業検索 → 同一会社名3拠点すべてが潰れず返り、拠点名付きラベル＆拠点別ランクが保持されること
        m_waki, h_waki = resolve_company_candidates_from_text("和気産業\nABO-08 5個", opts, cust_lookup=lk)
        self.assertEqual(len(m_waki), 3)
        self.assertEqual(h_waki, "")
        waki_labels = [format_customer_candidate_label(k, lk) for k in m_waki]
        self.assertTrue(any("大阪本館配送" in l and "東大阪市" in l and "128370" in l for l in waki_labels))
        self.assertTrue(any("福岡店" in l and "粕屋町" in l and "128340" in l for l in waki_labels))
        self.assertTrue(any("東京店" in l and "さいたま市" in l and "128320" in l for l in waki_labels))
        # 東京店だけランク 1.15倍 が個別に引けること（重複列20列目の旧メモにも汚染されていないこと）
        tokyo_key = [k for k in m_waki if "東京店" in k][0]
        self.assertEqual(rkm[tokyo_key], "1.15倍")
        self.assertEqual(lk[tokyo_key]["_raw_comp_name"], "和気産業株式会社")

        # 丸藤検索 → 本社行「株式会社 丸藤」だけで優先度打ち切りにならず、全3拠点が返ること！
        m_maru, _ = resolve_company_candidates_from_text("丸藤\nABO-2830A 30個", opts, cust_lookup=lk)
        self.assertEqual(len(m_maru), 3)
        maru_labels = [format_customer_candidate_label(k, lk) for k in m_maru]
        self.assertTrue(any("神戸市" in l and "127400" in l for l in maru_labels))
        self.assertTrue(any("東日本" in l and "野田市" in l and "127410" in l for l in maru_labels))
        self.assertTrue(any("九州営業グループ" in l and "福岡市" in l and "127430" in l for l in maru_labels))

        # 丸藤の拠点を明示指定した場合（「丸藤 東日本」）は東日本1件に絞り込まれること
        m_maru_east, _ = resolve_company_candidates_from_text("丸藤 東日本\nABO-2830A 30個", opts, cust_lookup=lk)
        self.assertEqual(m_maru_east, ["株式会社 丸藤　東日本"])

        # 拠点列が空で同一社名・住所コード違いの2件も潰れず両方返ること
        m_multi, _ = resolve_company_candidates_from_text("テスト多拠点商事\nABO-2830A 10個", opts, cust_lookup=lk)
        self.assertEqual(len(m_multi), 2)

        # 誤爆防止ガード：法人格・地名・一般拠点語・短語のみで大量ヒットしないこと
        for noisy_txt in (
            "株式会社\nABO-2830A 10個",
            "東京 納品 お願いします\nABO-2830A 10個",
            "支店 倉庫 至急 見積\nABO-2830A 10個",
            "これ\nABO-2830A 10個",
        ):
            m_noise, h_noise = resolve_company_candidates_from_text(noisy_txt, opts, cust_lookup=lk)
            self.assertEqual(m_noise, [], f"Should not false-match for: {noisy_txt}")
            self.assertEqual(h_noise, "", f"Should not emit bogus hint for: {noisy_txt}")

        # 0件一致（敬称なし独立行）でも未一致案内用の company_hint が返ること
        m_unreg, h_unreg = resolve_company_candidates_from_text("未登録架空ワークス\nABO-08 5個", opts, cust_lookup=lk)
        self.assertEqual(m_unreg, [])
        self.assertEqual(h_unreg, "未登録架空ワークス")

    def test_price_change_parser_resolves_select_sheet_13_and_12_digit_jan(self):
        """selectシート相当のカラー展開SKU（13桁JAN・12桁JAN）を価格変更パーサー＆プレビューが漏れなく解決すること"""
        dummy_skus = ["TST-01YE", "TST-01BL", "TST-02A", "TST-02B"]
        dummy_jan = {
            "TST-01YE": "4900000111111",
            "TST-01BL": "4900000111112",
            "TST-02A": "012345678901",  # 12桁JAN（UPC等）
        }
        dummy_titles = {
            "TST-01YE": "テストバンド イエロー",
            "TST-01BL": "テストバンド ブルー",
            "TST-02A": "テストカバー A",
            "TST-02B": "テストカバー B",
        }
        raw_txt = "テスト商事株式会社\n4900000111111 320円\n012345678901\t450"
        parsed = parse_natural_order_or_price_text(
            raw_txt,
            all_skus=dummy_skus,
            company_candidates=["テスト商事株式会社"],
            jan_master_dict=dummy_jan,
            jan_title_dict=dummy_titles,
            mode="price",
        )
        self.assertEqual(parsed["company"], "テスト商事株式会社")
        self.assertEqual(parsed["unresolved_lines"], [])
        sku_prices = {it["sku"]: it["price"] for it in parsed["items"]}
        self.assertEqual(sku_prices.get("TST-01YE"), 320)
        self.assertEqual(sku_prices.get("TST-02A"), 450)

        prev_df, lot_recs, _ = build_price_change_preview_rows(
            "テスト商事株式会社",
            parsed["items"],
            member_cust_sku_map={("テスト商事株式会社", "TST-01YE"): 300},
            cost_master_dict={"TST-01YE": 100, "TST-02A": 150},
            member_default_min_map={"TST-01YE": 200, "TST-02A": 250},
            jan_title_dict=dummy_titles,
            jan_master_dict=dummy_jan,
        )
        jan_by_sku_df = dict(zip(prev_df["商品コード"], prev_df["JANコード"]))
        jan_by_sku_rec = {r["商品コード"]: r.get("JANコード") for r in lot_recs}
        self.assertEqual(jan_by_sku_df["TST-01YE"], "4900000111111")
        self.assertEqual(jan_by_sku_df["TST-02A"], "012345678901")
        self.assertEqual(jan_by_sku_rec["TST-01YE"], "4900000111111")
        self.assertEqual(jan_by_sku_rec["TST-02A"], "012345678901")


if __name__ == "__main__":
    unittest.main()
