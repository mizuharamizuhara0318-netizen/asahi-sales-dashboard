# -*- coding: utf-8 -*-
"""
views/ai_assistant_view.py および exports/assistant_pptx_export.py のダミーデータ単体テスト
※実データCSV/Parquet・認証情報・外部API通信は一切使用しない
"""
import io
import re
import unicodedata
import unittest

import openpyxl
import pandas as pd
from pptx import Presentation

from exports.assistant_pptx_export import generate_sales_assistant_pptx_bytes
from views.ai_ace_engines import (
    build_customer_ace_dossier,
    execute_cross_sell_basket_query,
    execute_price_dispersion_audit_query,
    execute_seasonal_preview_query,
    execute_trend_both_query,
)
from views.ai_deepdive_panel import (
    build_single_sku_dossier,
    build_multi_sku_comparison,
    build_multi_customer_comparison,
    match_proposals_for_sku,
)
from views.ai_assistant_view import (
    _norm_search_text,
    parse_sales_query,
    execute_customer_price_query,
    execute_product_sales_query,
    execute_customer_sales_query,
    execute_staff_summary_query,
    execute_inventory_query,
    execute_risk_recovery_query,
    execute_customer_proposal_query,
    execute_low_margin_audit_query,
    execute_metric_filter_query,
    execute_new_product_query,
    execute_trend_mover_query,
    execute_repeat_overdue_query,
    execute_morning_briefing_query,
    execute_proposal_docs_query,
    _resolve_target_customer_group,
    build_sales_document_kit,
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
        # 緊急トイレ系＋「防災」と「トイレ」の両方を含む1品番（これだけで止まらず緊急トイレ全品番を拾うこと！）
        {"年月": "2026年11月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 500, "金額": 250000, "粗利額": 125000},
        {"年月": "2026年11月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "ABO-200100", "商品名": "防臭・抗菌・消臭 緊急トイレ100回分", "数量": 100, "金額": 400000, "粗利額": 120000},
        {"年月": "2026年11月", "担当者": "松平", "得意先名": "株式会社くらしダミー", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 800, "金額": 400000, "粗利額": 200000},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "スマイルキッズ自社", "商品コード": "ABO-200100", "商品名": "防臭・抗菌・消臭 緊急トイレ100回分", "数量": 50, "金額": 200000, "粗利額": 60000},
        {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社MonotaROダミー", "商品コード": "ABO-7000", "商品名": "防災士が選んだ組立式簡易トイレ", "数量": 17, "金額": 25432, "粗利額": 16728},
        {"年月": "2025年11月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 200, "金額": 100000, "粗利額": 50000},
        # 無関係な高数量商品（防災トイレ検索で絶対に混ざってはいけない！）
        {"年月": "2026年11月", "担当者": "田中", "得意先名": "株式会社テスト商事", "商品コード": "CON-01", "商品名": "カクチョウコンセントカバー1連", "数量": 9999, "金額": 999900, "粗利額": 400000},
        {"年月": "2026年11月", "担当者": "田中", "得意先名": "株式会社テスト商事", "商品コード": "BAT-02", "商品名": "デジタル電池チェッカーⅡ", "数量": 8888, "金額": 888800, "粗利額": 350000},
        {"年月": "2026年11月", "担当者": "田中", "得意先名": "株式会社テスト商事", "商品コード": "TLT-99", "商品名": "トイレ用センサーライト", "数量": 300, "金額": 150000, "粗利額": 60000},
    ])


class TestAIAssistantView(unittest.TestCase):
    def test_parse_sales_query_intents_and_periods(self):
        p_norms = [
            _norm_search_text("ABO-08PK 防災ライトピンク"),
            _norm_search_text("ABO-20010 防臭・抗菌・消臭 緊急トイレ10回分"),
            _norm_search_text("HAS-01 ステンレスはさみ"),
            _norm_search_text("CON-01 カクチョウコンセントカバー1連"),
            _norm_search_text("TLT-99 トイレ用センサーライト"),
        ]
        common = dict(
            all_customers=["株式会社テスト商事", "B電機株式会社", "株式会社ダミー総合防災", "株式会社ダミー産業"],
            all_skus=["ABO-08PK", "ABO-08BL", "ABA-507WH", "ABO-20010", "ABO-200100", "CON-01", "TLT-99"],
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
        self.assertEqual(p1["prefix_skus"][0][1], ["ABO-08BL", "ABO-08PK"])

        # 2) 「防災トイレ」（カタログ表記「緊急トイレ」との言い換え複合語を自動解決！）
        p_bt = parse_sales_query("先月の防災トイレの売れ数を商品別と会社別で出して", **common)
        self.assertEqual(p_bt["intent"], "product_sales")
        self.assertEqual(p_bt["customers"], [])
        self.assertEqual(p_bt["s_ym"], "2026年11月")
        self.assertEqual(p_bt["sort_by"], "qty")
        self.assertEqual(p_bt["axes"], ["product", "customer"])
        self.assertTrue(len(p_bt["product_keywords"]) >= 2)
        self.assertTrue(len(p_bt["resolution_notes"]) >= 1)

        # 3) 「緊急トイレ」直接指定
        p_t = parse_sales_query("先月の緊急トイレの売れ数を商品別と会社別で出して", **common)
        self.assertEqual(p_t["intent"], "product_sales")
        self.assertEqual(p_t["product_keywords"], ["緊急トイレ"])
        self.assertEqual(p_t["sort_by"], "qty")

        # 4) 存在しない商品名「宇宙ロケット」は全社へ誤フォールバックせず not_found になること
        p_nf = parse_sales_query("先月の宇宙ロケットの売れ数を商品別と会社別で出して", **common)
        self.assertEqual(p_nf["intent"], "not_found")
        self.assertIn("宇宙ロケット", p_nf["unresolved_terms"])

        # 5) 商品名「防災」が会社名「株式会社ダミー総合防災」へ誤爆しないこと
        p_b = parse_sales_query("先月の防災の売上を出して", **common)
        self.assertEqual(p_b["intent"], "product_sales")
        self.assertEqual(p_b["customers"], [])
        self.assertEqual(p_b["product_keywords"], ["防災"])

        # 6) ひらがな助詞文字を含む商品名「はさみ」が途中で切れないこと
        p_h = parse_sales_query("先月のはさみの売上を出して", **common)
        self.assertEqual(p_h["intent"], "product_sales")
        self.assertEqual(p_h["product_keywords"], ["はさみ"])

        # 7) 値上げ用・社別価格登録＋10%値上げ試算
        p2 = parse_sales_query("テスト商事に10%値上げをするから現状の価格登録データを出して", **common)
        self.assertEqual(p2["intent"], "customer_price")
        self.assertEqual(p2["customers"][0], "株式会社テスト商事")
        self.assertEqual(p2["raise_pct"], 10.0)

        # 8) 自分の今月達成率＋落ちている得意先
        p3 = parse_sales_query("自分の今月の達成率と落ちている得意先を教えて", **common)
        self.assertEqual(p3["intent"], "staff_summary")
        self.assertEqual(p3["staff"], "水原")
        self.assertEqual(p3["sort_by"], "diff_asc")

        # 9) 商品指定なしの全社売上＋上位10件（裸の「10」を商品キーワード誤抽出しないこと！）
        p_all = parse_sales_query("先月の売上を会社別で上位10社出して", **common)
        self.assertEqual(p_all["intent"], "company_overview")
        self.assertEqual(p_all["product_keywords"], [])
        self.assertEqual(p_all["top_n"], 10)

        p_top10 = parse_sales_query("TOP10で出して", **common)
        self.assertEqual(p_top10["product_keywords"], [])
        self.assertEqual(p_top10["top_n"], 10)

    def test_bosai_toilet_excludes_unrelated_products_and_builds_insights_and_pptx(self):
        df = _make_dummy_df()
        p_norms = [_norm_search_text(f"{r['商品コード']} {r['商品名']}") for _, r in df.iterrows()]
        parsed = parse_sales_query(
            "先月の防災トイレの売れ数を商品別と会社別で出して",
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=df["担当者"].unique().tolist(),
            valid_ym=["2025年11月", "2026年08月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=p_norms,
        )
        self.assertEqual(parsed["intent"], "product_sales")

        res = execute_product_sales_query(
            parsed["exact_skus"], parsed["prefix_skus"], df,
            parsed["s_ym"], parsed["e_ym"], parsed["ly_s_ym"], parsed["ly_e_ym"], parsed["period_label"],
            product_keywords=parsed["product_keywords"],
            resolution_notes=parsed["resolution_notes"],
            alt_keywords=parsed["alt_keywords"],
            sort_by=parsed["sort_by"],
            axes=parsed["axes"],
            exclude_smilekids=False,
        )
        # 「防災士が選んだ組立式簡易トイレ」1品番で止まらず、緊急トイレ全品番（3品番・1,467個・¥1,275,432）を漏れなく拾う！
        # 一方で無関係商品（コンセントカバー・電池チェッカー・トイレ用センサーライト）は完全除外！
        self.assertIn("¥1,275,432", res["summary_md"])
        self.assertIn("1,467 個", res["summary_md"])
        self.assertIn("4 社・3 品番", res["summary_md"])
        prod_df = res["tabs"][0][1]
        self.assertEqual(set(prod_df["商品コード"].tolist()), {"ABO-20010", "ABO-200100", "ABO-7000"})
        # 売れ数順（数量多い順）
        self.assertEqual(prod_df.iloc[0]["商品コード"], "ABO-20010")
        cust_df = res["tabs"][1][1]
        self.assertEqual(cust_df.iloc[0]["得意先名"], "株式会社くらしダミー")

        # 営業所見・未導入横展開タブ・次の一手ボタンが自動生成されていること
        self.assertTrue(len(res["insights"]) >= 3)
        tab_names = [t[0] for t in res["tabs"]]
        self.assertTrue(any("未導入・横展開チャンス" in tn for tn in tab_names))
        self.assertTrue(len(res["next_actions"]) >= 4)

        # PowerPoint (.pptx) 生成検証
        pptx_bytes = generate_sales_assistant_pptx_bytes(res, query_text="先月の防災トイレの売れ数を商品別と会社別で出して", created_date="2026/12/10")
        prs = Presentation(io.BytesIO(pptx_bytes))
        self.assertGreaterEqual(len(prs.slides), 4)
        self.assertTrue(any(sh.has_chart for sh in prs.slides[1].shapes))
        self.assertTrue(any(sh.has_table for sh in prs.slides[1].shapes))
        self.assertTrue(any(sh.has_chart for sh in prs.slides[2].shapes))
        self.assertTrue(any(sh.has_table for sh in prs.slides[2].shapes))

        # グラフ付き多シートExcel (.xlsx) 生成検証
        xlsx_bytes = generate_multisheet_excel_bytes(
            [("商品別", prod_df), ("会社別", cust_df), ("月別推移", res["tabs"][-1][1])],
            summary_rows=res["summary_rows"],
            insights=res["insights"],
            sort_by="qty",
        )
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertEqual(wb.sheetnames, ["サマリー", "商品別", "会社別", "月別推移"])
        self.assertEqual(len(wb["商品別"]._charts), 1)
        self.assertEqual(len(wb["会社別"]._charts), 1)
        self.assertEqual(wb["商品別"].cell(wb["商品別"].max_row, 2).value, "合計")
        self.assertEqual(wb["商品別"].cell(wb["商品別"].max_row, 4).value, 1467)
        self.assertEqual(wb["月別推移"].cell(wb["月別推移"].max_row, 1).value, "合計")
        self.assertEqual(wb["月別推移"].cell(wb["月別推移"].max_row, 2).value, 1467)

    def test_multiturn_drilldown_conversation_flow(self):
        df = _make_dummy_df()
        p_norms = [_norm_search_text(f"{r['商品コード']} {r['商品名']}") for _, r in df.iterrows()]
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=df["担当者"].unique().tolist(),
            valid_ym=["2025年11月", "2026年08月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=p_norms,
        )
        # Turn 1: 防災トイレ全体
        p1 = parse_sales_query("先月の防災トイレの売れ数を商品別と会社別で出して", **common)
        r1 = execute_product_sales_query(
            p1["exact_skus"], p1["prefix_skus"], df,
            p1["s_ym"], p1["e_ym"], p1["ly_s_ym"], p1["ly_e_ym"], p1["period_label"],
            product_keywords=p1["product_keywords"], sort_by=p1["sort_by"], axes=p1["axes"],
        )
        prev_ctx = {"parsed": p1, "top_customers": r1["top_customers"], "top_skus": r1["top_skus"]}

        # Turn 2: 「その中から10回分だけ」→ 防災トイレ＋2026年11月を引き継ぎ、ABO-20010のみに絞り込み！
        p2 = parse_sales_query("その中から10回分だけにして", prev_context=prev_ctx, **common)
        self.assertTrue(p2["is_followup"])
        self.assertEqual(p2["intent"], "product_sales")
        self.assertEqual(p2["s_ym"], "2026年11月")
        self.assertEqual(p2["sort_by"], "qty")
        r2 = execute_product_sales_query(
            p2["exact_skus"], p2["prefix_skus"], df,
            p2["s_ym"], p2["e_ym"], p2["ly_s_ym"], p2["ly_e_ym"], p2["period_label"],
            product_keywords=p2["product_keywords"], sort_by=p2["sort_by"], axes=p2["axes"],
        )
        self.assertEqual(set(r2["tabs"][0][1]["商品コード"].tolist()), {"ABO-20010"})
        self.assertIn("1,300 個", r2["summary_md"])

        # Turn 3: 「1位の会社を詳しく見せて」→ top_customers[0]（株式会社くらしダミー）へ自動解決＋防災トイレ維持！
        p3 = parse_sales_query("1位の会社を詳しく見せて", prev_context=prev_ctx, **common)
        self.assertTrue(p3["is_followup"])
        self.assertEqual(p3["customers"][0], "株式会社くらしダミー")
        self.assertEqual(p3["intent"], "product_sales")
        r3 = execute_product_sales_query(
            p3["exact_skus"], p3["prefix_skus"], df,
            p3["s_ym"], p3["e_ym"], p3["ly_s_ym"], p3["ly_e_ym"], p3["period_label"],
            product_keywords=p3["product_keywords"], customer_filter=p3["customers"][0], sort_by=p3["sort_by"],
        )
        self.assertIn("800 個", r3["summary_md"])

        # Turn 4: 「粗利率が低い順で上位2件にして」→ ABO-200100 (粗利率30.0%) が1位＆2件制限！
        p4 = parse_sales_query("粗利率が低い順で上位2件にして", prev_context=prev_ctx, **common)
        self.assertTrue(p4["is_followup"])
        self.assertEqual(p4["sort_by"], "margin_asc")
        self.assertEqual(p4["top_n"], 2)
        r4 = execute_product_sales_query(
            p4["exact_skus"], p4["prefix_skus"], df,
            p4["s_ym"], p4["e_ym"], p4["ly_s_ym"], p4["ly_e_ym"], p4["period_label"],
            product_keywords=p4["product_keywords"], sort_by=p4["sort_by"], top_n=p4["top_n"], axes=p4["axes"],
        )
        self.assertEqual(len(r4["tabs"][0][1]), 2)
        self.assertEqual(r4["tabs"][0][1].iloc[0]["商品コード"], "ABO-200100")

        # Turn 5: 「直近12ヶ月の推移で見せて」→ 防災トイレを維持したまま期間だけ直近12ヶ月へ切替！
        p5 = parse_sales_query("直近12ヶ月の推移で見せて", prev_context=prev_ctx, **common)
        self.assertTrue(p5["is_followup"])
        self.assertEqual(p5["intent"], "product_sales")
        self.assertIn("直近12ヶ月", p5["period_label"])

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
        r_pk = out_df[out_df["商品コード"] == "ABO-08PK"].iloc[0]
        self.assertEqual(int(r_pk["現状登録単価"]), 800)
        self.assertEqual(int(r_pk["期間販売数"]), 30)
        self.assertEqual(int(r_pk["試算単価(+10%)"]), 880)
        self.assertEqual(int(r_pk["年間増収試算"]), 2400)
        self.assertIn("商品価格改定のお願い", res["draft_text"])
        # 価格改定モードの PowerPoint も正常生成できること
        pptx_bytes = generate_sales_assistant_pptx_bytes(res, query_text="テスト商事に10%値上げ", created_date="2026/12/10")
        prs = Presentation(io.BytesIO(pptx_bytes))
        self.assertEqual(len(prs.slides), 2)

    def test_execute_customer_staff_and_inventory_queries(self):
        df = _make_dummy_df()
        res_c = execute_customer_sales_query(
            "株式会社ダミー産業", df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            est_cust_rank_map={"株式会社ダミー産業": "1.1倍"},
            norm_comp_fn=_dummy_norm_comp,
        )
        self.assertIn("¥650,000", res_c["summary_md"])
        self.assertTrue(len(res_c["insights"]) >= 1)

        res_s = execute_staff_summary_query(
            "川村", df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            staff_target_master={"川村": {"monthly": {11: 1000000}, "annual": 12000000}},
            valid_ym=["2026年11月"],
            sort_by="sales",
        )
        self.assertIn("65.0%", res_s["summary_md"])
        self.assertTrue(len(res_s["insights"]) >= 1)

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

    def test_problem_solving_engines_and_client_safe_proposal_pptx(self):
        df = _make_dummy_df()
        # 離脱リスク用の前年のみ購入ダミー行を追加
        df_ext = pd.concat([df, pd.DataFrame([
            {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社ご無沙汰商事", "商品コード": "ABO-20010", "商品名": "防臭・抗菌・消臭 緊急トイレ10回分", "数量": 400, "金額": 300000, "粗利額": 150000},
        ])], ignore_index=True)

        # 意図判定（3つの問題解決モード）
        common = dict(
            all_customers=df_ext["得意先名"].unique().tolist(),
            all_skus=df_ext["商品コード"].unique().tolist(),
            all_staffs=df_ext["担当者"].unique().tolist(),
            valid_ym=["2025年11月", "2026年08月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df_ext["商品名"].unique()],
        )
        self.assertEqual(parse_sales_query("先月のヤバい離脱リスク先を教えて", **common)["intent"], "risk_recovery")
        self.assertEqual(parse_sales_query("テスト商事に何を提案すればいい？", **common)["intent"], "customer_proposal")
        self.assertEqual(parse_sales_query("低粗利チェックをして値上げ対象を出して", **common)["intent"], "low_margin_audit")

        # 1) 離脱リスク＆挽回診断
        res_r = execute_risk_recovery_query(
            "", df_ext, "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
            staff_target_master={"水原": {"monthly": {11: 5000000}, "annual": 60000000}},
            valid_ym=["2026年11月"],
        )
        self.assertEqual(res_r["tabs"][0][1].iloc[0]["得意先名"], "株式会社ご無沙汰商事")
        self.assertIn("季節需要・在庫確保のご案内", res_r["draft_text"])

        # 2) 得意先別・未導入提案ネタ発掘（在庫切れの CON-01 は自動除外され、在庫ありの ABO-20010 が提案されること）
        res_p = execute_customer_proposal_query(
            "株式会社テスト商事", df_ext, "2026年01月", "2026年12月", "直近12ヶ月",
            logi_inv_map={"ABO-20010": {"good_qty": 500, "incoming_qty": 0}, "ABO-200100": {"good_qty": 0, "incoming_qty": 0}},
            yayoi_kakuho_map={"ABO-20010": 50},
            member_default_min_map={"ABO-20010": 480},
        )
        prop_skus = res_p["df"]["商品コード"].tolist()
        self.assertIn("ABO-20010", prop_skus)
        self.assertNotIn("ABO-200100", prop_skus)  # 在庫0品は自動除外！

        # 商談・提案書 PowerPoint (.pptx, mode='proposal')：5枚構成＆表紙あり＆社内機密（粗利率）が載らないこと
        pptx_prop = generate_sales_assistant_pptx_bytes(res_p, query_text="テスト商事に何を提案すればいい？", created_date="2026/12/10", mode="proposal")
        prs_p = Presentation(io.BytesIO(pptx_prop))
        self.assertEqual(len(prs_p.slides), 5)
        all_slide_text = "\n".join([sh.text for sl in prs_p.slides for sh in sl.shapes if sh.has_text_frame])
        self.assertIn("SALES PROPOSAL", all_slide_text)
        self.assertIn("STEP 1", all_slide_text)
        self.assertNotIn("粗利率", all_slide_text)

        # 3) 低粗利・価格防衛診断（ABO-200100 は粗利率 30.0% < 35% なので必ず検出！）
        res_lm = execute_low_margin_audit_query("", df_ext, "2026年11月", "2026年11月", "2026年11月（前月）")
        self.assertIn("ABO-200100", res_lm["df"]["商品コード"].tolist())

        # 4) 資料作成フォローキット（会議報告・商談トーク台本・営業メール）
        kit = build_sales_document_kit(res_p, query_text="テスト商事に何を提案すればいい？")
        self.assertIn("営業会議・日報", kit["meeting_brief"])
        self.assertIn("商談トーク台本", kit["talk_script"])
        self.assertIn("スマイルキッズ株式会社", kit["mail_text"])

    def test_numeric_condition_filter_queries(self):
        df = _make_dummy_df()
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=df["担当者"].unique().tolist(),
            valid_ym=["2025年11月", "2026年08月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )
        # 1) 「今期で売れ数が100個以下の商品」
        p_q100 = parse_sales_query("今期で売れ数が100個以下の商品", **common)
        self.assertEqual(p_q100["intent"], "metric_filter")
        self.assertEqual(p_q100["filter_entity"], "product")
        self.assertEqual(p_q100["metric_filters"][0]["metric"], "qty")
        self.assertEqual(p_q100["metric_filters"][0]["op"], "<=")
        self.assertEqual(p_q100["metric_filters"][0]["value"], 100)
        self.assertEqual(p_q100["s_ym"], "2026年07月")

        res_q100 = execute_metric_filter_query(
            p_q100["metric_filters"], p_q100["filter_entity"], df,
            p_q100["s_ym"], p_q100["e_ym"], p_q100["ly_s_ym"], p_q100["ly_e_ym"], p_q100["period_label"],
            logi_inv_map={"ABO-7000": {"good_qty": 300, "incoming_qty": 0}},
            yayoi_kakuho_map={},
        )
        # 今期100個以下は ABO-08PK(30), ABO-08BL(15), ABO-7000(17) のみ（ABO-20010=1300, ABO-200100=150, CON-01=9999等は除外！）
        self.assertEqual(set(res_q100["df"]["商品コード"].tolist()), {"ABO-08PK", "ABO-08BL", "ABO-7000"})
        # 在庫300個ある ABO-7000 が「🚨 滞留在庫あり」タブに自動抽出されること
        self.assertTrue(any("滞留在庫あり" in t[0] for t in res_q100["tabs"]))

        # 2) 「今期で売上が50万円以上の得意先」
        p_s50 = parse_sales_query("今期で売上が50万円以上の得意先", **common)
        self.assertEqual(p_s50["intent"], "metric_filter")
        self.assertEqual(p_s50["filter_entity"], "customer")
        self.assertEqual(p_s50["metric_filters"][0]["value"], 500000)
        res_s50 = execute_metric_filter_query(
            p_s50["metric_filters"], p_s50["filter_entity"], df,
            p_s50["s_ym"], p_s50["e_ym"], p_s50["ly_s_ym"], p_s50["ly_e_ym"], p_s50["period_label"],
        )
        self.assertIn("株式会社ダミー産業", res_s50["df"]["得意先名"].tolist())
        self.assertNotIn("株式会社MonotaROダミー", res_s50["df"]["得意先名"].tolist())

        # 3) 「今期で粗利率が35%以下の商品」（raise_pctに誤認されないこと！）
        p_m35 = parse_sales_query("今期で粗利率が35%以下の商品", **common)
        self.assertEqual(p_m35["intent"], "metric_filter")
        self.assertIsNone(p_m35["raise_pct"])
        self.assertEqual(p_m35["metric_filters"][0]["metric"], "margin")
        res_m35 = execute_metric_filter_query(
            p_m35["metric_filters"], p_m35["filter_entity"], df,
            p_m35["s_ym"], p_m35["e_ym"], p_m35["ly_s_ym"], p_m35["ly_e_ym"], p_m35["period_label"],
        )
        self.assertEqual(res_m35["df"]["商品コード"].tolist(), ["ABO-200100"])

    def test_amazon_vendor_proposal_unproposed_and_new_products(self):
        # 2024年の定番品 vs 2026年秋に初登場した新商品（ASC-001は別口座「ホーム」で1200個売れ！）
        df = pd.DataFrame([
            # 2024年からの定番品（新商品ではない）
            {"年月": "2024年05月", "担当者": "水原", "得意先名": "株式会社ダミー産業", "商品コード": "OLD-01", "商品名": "定番ライト", "数量": 500, "金額": 500000, "粗利額": 250000},
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社ダミー産業", "商品コード": "OLD-01", "商品名": "定番ライト", "数量": 400, "金額": 400000, "粗利額": 200000},
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "アマゾンベンダー（アクセサリー）", "商品コード": "OLD-01", "商品名": "定番ライト", "数量": 100, "金額": 100000, "粗利額": 50000},
            # 2026年11月に「ホーム」口座で1200個売れている新商品 ASC-001（絶対に「売れてない」「未提案」に出てはいけない！）
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "アマゾンベンダー（ホーム）", "商品コード": "ASC-001", "商品名": "大ヒット新商品", "数量": 1200, "金額": 1200000, "粗利額": 600000},
            # 2026年09月初登場の新商品A（他社で500個売れ、アマゾンベンダー全口座で未導入＆ロット未登録）
            {"年月": "2026年09月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "NEW-A", "商品名": "新型防災ランタン", "数量": 300, "金額": 600000, "粗利額": 300000},
            {"年月": "2026年11月", "担当者": "松平", "得意先名": "株式会社くらしダミー", "商品コード": "NEW-A", "商品名": "新型防災ランタン", "数量": 200, "金額": 400000, "粗利額": 200000},
            # 2026年10月初登場の新商品B（他社で400個売れ、アマゾンベンダーは3個だけ苦戦）
            {"年月": "2026年10月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "NEW-B", "商品名": "新型緊急トイレDX", "数量": 400, "金額": 400000, "粗利額": 200000},
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "アマゾンベンダー（アクセサリー）", "商品コード": "NEW-B", "商品名": "新型緊急トイレDX", "数量": 3, "金額": 3000, "粗利額": 1500},
            # 2026年10月初登場＆ロット単価登録済み（提案済）なのにアマゾンベンダー売上0個の新商品 REG-NEW
            {"年月": "2026年10月", "担当者": "川村", "得意先名": "株式会社ダミー産業", "商品コード": "REG-NEW", "商品名": "登録済未受注新商品", "数量": 250, "金額": 250000, "粗利額": 125000},
        ])
        lot_map = {
            ("アマゾンベンダー", "REG-NEW"): 850,
            ("アマゾンベンダー（ホーム）", "ASC-001"): 900,
        }
        common = dict(
            all_customers=["アマゾンベンダー（アクセサリー）", "アマゾンベンダー（ホーム）", "株式会社ダミー産業", "株式会社くらしダミー"],
            all_skus=["OLD-01", "ASC-001", "NEW-A", "NEW-B", "REG-NEW"],
            all_staffs=["水原", "川村", "松平"],
            valid_ym=["2024年05月", "2026年09月", "2026年10月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )

        # 1) 「アマゾンベンダー で 提案したらいい商品」→ 複数口座合算！ASC-001(別口座販売済)もREG-NEW(ロット登録済)も完全除外！
        p1 = parse_sales_query("アマゾンベンダー で 提案したらいい商品", **common)
        self.assertEqual(p1["intent"], "customer_proposal")
        grp_t, grp_disp, _ = _resolve_target_customer_group(p1["customers"], p1["raw_query"])
        self.assertEqual(len(grp_t), 2)
        self.assertIn("全2口座合算", grp_disp)
        r1 = execute_customer_proposal_query(
            grp_disp, df, p1["s_ym"], p1["e_ym"], p1["period_label"],
            target_customers=grp_t, member_cust_sku_map=lot_map,
            proposal_mode=p1["proposal_mode"], norm_comp_fn=_dummy_norm_comp,
        )
        unprop_skus = r1["df"]["商品コード"].tolist()
        self.assertEqual(unprop_skus, ["NEW-A"])
        self.assertNotIn("ASC-001", unprop_skus)
        self.assertNotIn("REG-NEW", unprop_skus)

        # 2) 「アマゾンベンダーで提案してるけど売れてない商品」→ Tab1に REG-NEW のみ（1200個売れた ASC-001 は完全除外！）
        p2 = parse_sales_query("アマゾンベンダーで提案してるけど売れてない商品", **common)
        self.assertEqual(p2["intent"], "customer_proposal")
        self.assertEqual(p2["proposal_mode"], "proposed_but_slow")
        r2 = execute_customer_proposal_query(
            grp_disp, df, p2["s_ym"], p2["e_ym"], p2["period_label"],
            target_customers=grp_t, member_cust_sku_map=lot_map,
            proposal_mode=p2["proposal_mode"], norm_comp_fn=_dummy_norm_comp,
        )
        self.assertEqual(r2["df"]["商品コード"].tolist(), ["REG-NEW"])
        self.assertNotIn("ASC-001", r2["df"]["商品コード"].tolist())

        # 3) 「アマゾンベンダーで新商品で売れてない商品」→ ASC-001(1200個)は全タブから完全除外！
        p3 = parse_sales_query("アマゾンベンダーで新商品で売れてない商品", **common)
        self.assertEqual(p3["intent"], "new_product_analysis")
        r3 = execute_new_product_query(
            grp_disp, df, p3["s_ym"], p3["e_ym"], p3["period_label"], "2026年12月",
            target_customers=grp_t, member_cust_sku_map=lot_map,
            proposal_mode=p3["proposal_mode"], norm_comp_fn=_dummy_norm_comp,
            has_slow_kw=p3["has_slow_kw"],
        )
        all_shown_skus = {sk for _, td in r3["tabs"] for sk in td["商品コード"].tolist()}
        self.assertNotIn("ASC-001", all_shown_skus)
        self.assertNotIn("OLD-01", all_shown_skus)
        # Tab 1: 提案済なのに売れてない新商品 = REG-NEW / Tab 2: 低稼働 = NEW-B / Tab 3: 完全未提案 = NEW-A
        self.assertEqual(r3["tabs"][0][1]["商品コード"].tolist(), ["REG-NEW"])
        self.assertEqual(r3["tabs"][1][1]["商品コード"].tolist(), ["NEW-B"])
        self.assertEqual(r3["tabs"][2][1]["商品コード"].tolist(), ["NEW-A"])

    def test_trend_mover_repeat_overdue_and_morning_briefing(self):
        df = pd.DataFrame([
            # 2025年11月（前年）
            {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "SKU-DN", "商品名": "下落商品", "数量": 500, "金額": 500000, "粗利額": 250000},
            {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社B電機", "商品コード": "SKU-UP", "商品名": "急伸商品", "数量": 100, "金額": 100000, "粗利額": 50000},
            # 2026年06〜09月（常連だが直近2ヶ月停止のリピート切れ先）
            {"年月": "2026年06月", "担当者": "水原", "得意先名": "株式会社常連商事", "商品コード": "SKU-UP", "商品名": "急伸商品", "数量": 50, "金額": 50000, "粗利額": 25000},
            {"年月": "2026年07月", "担当者": "水原", "得意先名": "株式会社常連商事", "商品コード": "SKU-UP", "商品名": "急伸商品", "数量": 60, "金額": 60000, "粗利額": 30000},
            {"年月": "2026年08月", "担当者": "水原", "得意先名": "株式会社常連商事", "商品コード": "SKU-UP", "商品名": "急伸商品", "数量": 70, "金額": 70000, "粗利額": 35000},
            # 2026年11月（当年：SKU-DN は 500 -> 100 で -400個、SKU-UP は 100 -> 900 で +800個）
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "SKU-DN", "商品名": "下落商品", "数量": 100, "金額": 100000, "粗利額": 50000},
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社B電機", "商品コード": "SKU-UP", "商品名": "急伸商品", "数量": 900, "金額": 900000, "粗利額": 450000},
        ])
        valid_ym = ["2025年11月", "2026年06月", "2026年07月", "2026年08月", "2026年11月", "2026年12月"]
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=["水原"],
            valid_ym=valid_ym,
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )

        # 1) 「先月で売れ数が下がってる」→ SKU-DN(-400個) ＆ 主な減少要因に ㈱A商事(-400個) が自動特定！
        p_dn = parse_sales_query("先月で売れ数が下がってる", **common)
        self.assertEqual(p_dn["intent"], "trend_mover")
        self.assertEqual(p_dn["trend_direction"], "down")
        self.assertEqual(p_dn["trend_metric"], "qty")
        r_dn = execute_trend_mover_query(
            "down", "qty", df, p_dn["s_ym"], p_dn["e_ym"], p_dn["ly_s_ym"], p_dn["ly_e_ym"], p_dn["period_label"]
        )
        self.assertEqual(r_dn["df"].iloc[0]["商品コード"], "SKU-DN")
        self.assertEqual(int(r_dn["df"].iloc[0]["数量増減"]), -400)
        self.assertIn("A商事", str(r_dn["df"].iloc[0]["主な減少要因（得意先）"]))

        # 2) 「先月で売れ数が上がってる」→ SKU-UP(+800個) ＆ 在庫少ないと欠品リスク警告！
        p_up = parse_sales_query("先月で売れ数が上がってる", **common)
        self.assertEqual(p_up["intent"], "trend_mover")
        self.assertEqual(p_up["trend_direction"], "up")
        r_up = execute_trend_mover_query(
            "up", "qty", df, p_up["s_ym"], p_up["e_ym"], p_up["ly_s_ym"], p_up["ly_e_ym"], p_up["period_label"],
            logi_inv_map={"SKU-UP": {"good_qty": 20, "incoming_qty": 0}},
            yayoi_kakuho_map={},
        )
        self.assertEqual(r_up["df"].iloc[0]["商品コード"], "SKU-UP")
        self.assertEqual(int(r_up["df"].iloc[0]["数量増減"]), 800)
        self.assertTrue(any("欠品リスク注意" in x for x in r_up["insights"]))

        # 3) 「リピート切れの常連得意先を教えて」→ 株式会社常連商事（3ヶ月稼働→直近2ヶ月停止）を検知！
        p_rep = parse_sales_query("リピート切れの常連得意先を教えて", **common)
        self.assertEqual(p_rep["intent"], "repeat_overdue")
        r_rep = execute_repeat_overdue_query("", df, valid_ym, "2026年12月")
        self.assertEqual(r_rep["df"].iloc[0]["得意先名"], "株式会社常連商事")
        self.assertIn("定番商品の在庫", r_rep["draft_text"])

        # 4) 「今日の営業作戦ブリーフィング」→ 1画面に統合出力
        p_br = parse_sales_query("今日の営業作戦ブリーフィングを出して", **common)
        self.assertEqual(p_br["intent"], "morning_briefing")
        r_br = execute_morning_briefing_query(
            "水原", df, "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月",
            staff_target_master={"水原": {"monthly": {11: 2000000}, "annual": 24000000}},
            valid_ym=valid_ym, latest_ym="2026年12月",
            logi_inv_map={"SKU-UP": {"good_qty": 10, "incoming_qty": 0}},
            yayoi_kakuho_map={"SKU-UP": 50},
            hacchu_master_map={}, jan_title_dict={"SKU-UP": "急伸商品"},
        )
        self.assertGreaterEqual(len(r_br["tabs"]), 2)
        self.assertGreaterEqual(len(r_br["insights"]), 2)

    def test_single_sku_dossier_and_multi_sku_customer_comparison(self):
        df = pd.DataFrame([
            {"年月": "2026年10月", "担当者": "川村", "得意先名": "和気産業ダミー", "商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 1000, "金額": 1900000, "粗利額": 950000},
            {"年月": "2026年11月", "担当者": "川村", "得意先名": "和気産業ダミー", "商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 2000, "金額": 3800000, "粗利額": 1900000},
            {"年月": "2026年11月", "担当者": "川村", "得意先名": "和気産業ダミー", "商品コード": "ABO-2710A", "商品名": "抗菌消臭 緊急トイレ10回分", "数量": 300, "金額": 140000, "粗利額": 70000},
            {"年月": "2026年11月", "担当者": "川村", "得意先名": "和気産業ダミー", "商品コード": "ABO-20050", "商品名": "緊急トイレ50回分", "数量": 1200, "金額": 2000000, "粗利額": 1200000},
            # くらしダミーは ABO-2830A のみ購入（ABO-2710A と ABO-20050 は未導入0個！）
            {"年月": "2026年11月", "担当者": "松平", "得意先名": "くらしダミー", "商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 800, "金額": 1520000, "粗利額": 760000},
            # サイボウダミーは ABO-2710A のみ購入（ABO-2830A 未導入！）
            {"年月": "2026年11月", "担当者": "穴山", "得意先名": "サイボウダミー", "商品コード": "ABO-2710A", "商品名": "抗菌消臭 緊急トイレ10回分", "数量": 500, "金額": 240000, "粗利額": 120000},
        ])
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=["ABO-2830A", "ABO-2710A", "ABO-20050"],
            all_staffs=["川村", "松平", "穴山"],
            valid_ym=["2026年10月", "2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )

        # 1) 防災トイレ分析の直後に「ABO-2830Aだけを深掘りしたい」→ 前のカテゴリ語を消し、ABO-2830A単体＋前月を維持！
        p_parent = parse_sales_query("先月の防災トイレの売れ数を出して", **common)
        p_solo = parse_sales_query("ABO-2830Aだけを深掘りしたい", prev_context={"parsed": p_parent, "top_customers": [], "top_skus": ["ABO-2830A"]}, **common)
        self.assertEqual(p_solo["exact_skus"], ["ABO-2830A"])
        self.assertEqual(p_solo["product_keywords"], [])
        self.assertEqual(p_solo["s_ym"], "2026年11月")
        self.assertEqual(p_solo["sort_by"], "qty")

        # 2) 「ABO-2830AとABO-2710AとABO-20050を比較して」→ intent == sku_compare
        p_cmp = parse_sales_query("先月のABO-2830AとABO-2710AとABO-20050を比較して", **common)
        self.assertEqual(p_cmp["intent"], "sku_compare")
        self.assertEqual(p_cmp["exact_skus"], ["ABO-2830A", "ABO-2710A", "ABO-20050"])

        # 3) 単体360°カルテ（ABO-2830A：購入2社＋同カテゴリ未導入の「サイボウダミー」を自動検出！）
        parent_cust_df = pd.DataFrame([
            {"得意先名": "和気産業ダミー", "担当者": "川村", "数量": 3500, "販売金額": 5940000},
            {"得意先名": "くらしダミー", "担当者": "松平", "数量": 800, "販売金額": 1520000},
            {"得意先名": "サイボウダミー", "担当者": "穴山", "数量": 500, "販売金額": 240000},
        ])
        dos = build_single_sku_dossier(
            "ABO-2830A", df, "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
            parent_cust_pool=parent_cust_df,
            cost_master_dict={"ABO-2830A": 950},
            member_default_min_map={"ABO-2830A": 1800},
            member_cust_sku_map={("和気産業ダミー", "ABO-2830A"): 1880},
            logi_inv_map={"ABO-2830A": {"good_qty": 4000, "aoyama_good": 2500, "nagoya_good": 1500, "incoming_qty": 1000}},
            yayoi_kakuho_map={"ABO-2830A": 500},
        )
        self.assertEqual(len(dos["buyers_df"]), 2)
        self.assertEqual(int(dos["buyers_df"].iloc[0]["登録ロット単価"]), 1880)
        self.assertEqual(dos["unadopted_df"]["得意先名"].tolist(), ["サイボウダミー"])
        self.assertEqual(dos["inv"]["free_qty"], 4500)

        # 4) 複数品番徹底比較（ABO-2830A vs ABO-2710A vs ABO-20050 ＋ 導入マトリクス＆PPTX！）
        cmp_res = build_multi_sku_comparison(
            ["ABO-2830A", "ABO-2710A", "ABO-20050"], df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
        )
        self.assertEqual(len(cmp_res["summary_df"]), 3)
        self.assertEqual(cmp_res["summary_df"].iloc[0]["商品コード"], "ABO-2830A")
        # マトリクスで「くらしダミー」の提案チャンスに ABO-2710A と ABO-20050 が出ること
        kr_row = cmp_res["matrix_df"][cmp_res["matrix_df"]["得意先名"] == "くらしダミー"].iloc[0]
        self.assertIn("ABO-2710A", kr_row["提案チャンス（未導入品番）"])
        self.assertIn("ABO-20050", kr_row["提案チャンス（未導入品番）"])
        pptx_cmp = generate_sales_assistant_pptx_bytes(cmp_res, query_text="3品番比較", created_date="2026/12/10")
        self.assertGreaterEqual(len(Presentation(io.BytesIO(pptx_cmp)).slides), 3)

        # 5) 複数会社比較（和気産業ダミー vs くらしダミー → ABO-20050はくらしダミー未導入と検出）
        c_cmp = build_multi_customer_comparison(
            ["和気産業ダミー", "くらしダミー"], df,
            "2026年11月", "2026年11月", "2025年11月", "2025年11月", "2026年11月（前月）",
        )
        self.assertEqual(len(c_cmp["summary_df"]), 2)
        gap_20050 = c_cmp["gap_df"][c_cmp["gap_df"]["商品コード"] == "ABO-20050"].iloc[0]
        self.assertIn("くらしダミー", gap_20050["未導入の会社"])

    def test_proposal_docs_query_and_sku_proposal_matching(self):
        df = _make_dummy_df()
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=["水原", "西山", "川村"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )
        # 1) 商品提案ダッシュボード資料検索インテント判定（『12月の提案商品』『提案品』でもヒットし、得意先指定時は customer_proposal を維持）
        p_doc12 = parse_sales_query("商品提案の12月の資料を出して", **common)
        self.assertEqual(p_doc12["intent"], "proposal_docs")
        self.assertTrue(p_doc12["period_explicit"])

        p_teian12 = parse_sales_query("12月の提案商品", **common)
        self.assertEqual(p_teian12["intent"], "proposal_docs")
        self.assertTrue(p_teian12["period_explicit"])

        p_cust_prop = parse_sales_query("テスト商事の提案商品を出して", **common)
        self.assertEqual(p_cust_prop["intent"], "customer_proposal")

        dummy_props = [
            {
                "prop_id": "2611-001", "prod_name": "緊急トイレ 抗菌シート", "staff": "西山",
                "status": "サンプル確認", "target_date": "2026-11", "memo": "ABO-20010関連の改良案",
                "file_name": "11月提案.xlsx", "drive_ext": "XLSX", "comments": [], "likes": ["水原"],
                "updated_at": "2026/11/18 10:00",
            },
            {
                "prop_id": "2612-001", "prod_name": "防災LEDランタン", "staff": "水原",
                "status": "採用・商品化", "target_date": "2026-12", "memo": "12月新企画",
                "file_name": "12月企画.xlsx", "drive_ext": "XLSX",
                "comments": [{"at": "2026/12/10 11:00", "author": "川村", "text": "売れそう"}],
                "likes": ["川村", "西山"], "updated_at": "2026/12/10 11:00",
            },
        ]
        # 2) 「12月の提案商品」で12月分が確実にヒットすること（ストップワード「提案商品」で0件にならない！）
        res_12 = execute_proposal_docs_query(
            dummy_props, "12月の提案商品",
            s_ym=p_teian12["s_ym"], e_ym=p_teian12["e_ym"], period_explicit=True,
        )
        self.assertEqual(len(res_12["matched_proposals"]), 1)
        self.assertEqual(res_12["matched_proposals"][0]["prop_id"], "2612-001")
        self.assertEqual(res_12["df"].iloc[0]["提案商品名"], "防災LEDランタン")

        # 3) 360°カルテ用：品番 ABO-20010 に関連する提案を自動照合
        hits = match_proposals_for_sku("ABO-20010", "防臭・抗菌・消臭 緊急トイレ10回分", dummy_props)
        self.assertGreaterEqual(len(hits), 1)
        self.assertEqual(hits[0]["prop_id"], "2611-001")

    def test_v3_conversation_expansion_and_ace_engines(self):
        # 電池チェッカー＆複数社の増減・単価バラつき・ついで買い・季節先取りテスト用ダミーデータ
        df = pd.DataFrame([
            # 前年（2025年01月・11月）
            {"年月": "2025年01月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 100, "金額": 100000, "粗利額": 55000},
            {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 200, "金額": 200000, "粗利額": 110000},
            {"年月": "2025年11月", "担当者": "川村", "得意先名": "株式会社B販売", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 300, "金額": 300000, "粗利額": 150000},
            {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "OLD-99", "商品名": "昨年のみ購入商品", "数量": 50, "金額": 80000, "粗利額": 40000},
            # 当年（2026年01月・11月・12月）：A商事は電池チェッカー伸長(+30万)、B販売は減少(-20万)＆安売り(単価700 vs 平均1000)
            {"年月": "2026年01月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 120, "金額": 120000, "粗利額": 66000},
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 500, "金額": 500000, "粗利額": 275000},
            {"年月": "2026年11月", "担当者": "川村", "得意先名": "株式会社B販売", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 100, "金額": 70000, "粗利額": 20000},
            # ついで買い用：A商事とCストアは ADC-07 と ABO-2830A を同時購入、B販売は ADC-07 のみ購入
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 100, "金額": 190000, "粗利額": 95000},
            {"年月": "2026年11月", "担当者": "小泉", "得意先名": "株式会社Cストア", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカーⅡ", "数量": 80, "金額": 80000, "粗利額": 44000},
            {"年月": "2026年11月", "担当者": "小泉", "得意先名": "株式会社Cストア", "商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 60, "金額": 114000, "粗利額": 57000},
            {"年月": "2026年12月", "担当者": "小泉", "得意先名": "株式会社Cストア", "商品コード": "NEW-01", "商品名": "売れ筋ライト", "数量": 300, "金額": 300000, "粗利額": 160000},
        ])
        valid_ym = ["2025年01月", "2025年11月", "2026年01月", "2026年11月", "2026年12月"]
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=df["担当者"].unique().tolist(),
            valid_ym=valid_ym,
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )

        # 1) 会話2手目：「電池チェッカー」→「ここ1年で売上が上がったところと下がったところを確認したい」
        p1 = parse_sales_query("電池チェッカー", **common)
        self.assertEqual(p1["intent"], "product_sales")
        p2 = parse_sales_query(
            "ここ1年で売上が上がったところと下がったところを確認したい",
            prev_context={"parsed": p1, "top_customers": ["株式会社A商事"], "top_skus": ["ADC-07"]},
            **common,
        )
        self.assertTrue(p2["is_followup"])
        self.assertEqual(p2["intent"], "trend_both")
        self.assertEqual(p2["trend_direction"], "both")
        self.assertTrue(bool(p2["product_keywords"]))
        self.assertIn("直近12ヶ月", p2["period_label"])

        res_both = execute_trend_both_query(
            "sales", df, p2["s_ym"], p2["e_ym"], p2["ly_s_ym"], p2["ly_e_ym"], p2["period_label"],
            product_keywords=p2["product_keywords"],
        )
        tab_names = [t[0] for t in res_both["tabs"]]
        self.assertTrue(any("上がった得意先" in t for t in tab_names))
        self.assertTrue(any("下がった得意先" in t for t in tab_names))
        up_df = next(d for t, d in res_both["tabs"] if "上がった得意先" in t)
        dn_df = next(d for t, d in res_both["tabs"] if "下がった得意先" in t)
        self.assertIn("株式会社A商事", up_df["得意先名"].tolist())
        self.assertIn("株式会社B販売", dn_df["得意先名"].tolist())

        # 2) 🔥 商談前1分ブリーフ＆得意先360°攻略カルテ（A商事：リピート切れ OLD-99 ＆ 未提案 NEW-01 を同時検出！）
        p_mp = parse_sales_query("A商事の商談準備を作って", **common)
        self.assertEqual(p_mp["intent"], "meeting_prep")
        dos_a = build_customer_ace_dossier(
            ["株式会社A商事"], "株式会社A商事", df,
            "2026年01月", "2026年12月", "2025年01月", "2025年12月", "直近12ヶ月",
            logi_inv_map={"NEW-01": {"good_qty": 200, "incoming_qty": 0}},
        )
        self.assertIn("OLD-99", dos_a["stopped_df"]["商品コード"].tolist())
        self.assertIn("NEW-01", dos_a["unprop_df"]["商品コード"].tolist())

        # 3) 💰 単価バラつき・安売りチェック（B販売の ADC-07 単価700円を割安アラート検知！）
        p_pd = parse_sales_query("ここ1年の単価バラつき・安売りチェック", **common)
        self.assertEqual(p_pd["intent"], "price_dispersion")
        res_pd = execute_price_dispersion_audit_query(df, "2026年01月", "2026年12月", "直近12ヶ月")
        self.assertIn("株式会社B販売", res_pd["df"]["得意先名"].tolist())

        # 4) 🔗 一緒に売れる商品（ADC-07 を買う社の多くが ABO-2830A を同時購入 → B販売へセット提案！）
        p_cs = parse_sales_query("ADC-07と一緒に売れる商品を発掘して", **common)
        self.assertEqual(p_cs["intent"], "cross_sell")
        res_cs = execute_cross_sell_basket_query(df, "2026年01月", "2026年12月", "直近12ヶ月", exact_skus=["ADC-07"])
        self.assertIn("ABO-2830A", res_cs["df"]["商品コード"].tolist())
        opp_tab = next(d for t, d in res_cs["tabs"] if "セット提案チャンス" in t)
        self.assertIn("株式会社B販売", opp_tab["得意先名"].tolist())

        # 5) 📅 季節先取りヒット予告（2026年12月基準 → 昨年1月・2月の実績 2026年01月 ADC-07 を予告！）
        p_ss = parse_sales_query("来月売れる商品を先取り予告して", **common)
        self.assertEqual(p_ss["intent"], "seasonal_preview")
        res_ss = execute_seasonal_preview_query(df, "2026年12月", logi_inv_map={"ADC-07": {"good_qty": 10, "incoming_qty": 0}})
        self.assertIn("ADC-07", res_ss["df"]["商品コード"].tolist())
        self.assertEqual(res_ss["df"].iloc[0]["欠品リスク"], "🚨 在庫不足注意")

    def test_sample_dropdown_prompts_all_parse_correctly(self):
        # 質問例プルダウンの8フレーズ（【】除去後）すべてが意図通りのintentへ解析されることを検証
        df = pd.DataFrame([
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "和気産業株式会社", "商品コード": "ABO-2830A", "商品名": "災害時の緊急トイレ30回分", "数量": 80, "金額": 120000, "粗利額": 50000},
            {"年月": "2026年12月", "担当者": "水原", "得意先名": "株式会社A商事", "商品コード": "ADC-07", "商品名": "デジタル電池チェッカー", "数量": 50, "金額": 50000, "粗利額": 20000},
        ])
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )

        # 1) 【在庫】防災トイレの在庫数
        p1 = parse_sales_query("防災トイレの在庫数", **common)
        self.assertEqual(p1["intent"], "inventory")
        self.assertTrue(len(p1["product_keywords"]) >= 1)

        # 2) 【売上】今期100個しか売れてない商品 → metric_filter (qty <= 100)
        p2 = parse_sales_query("今期100個しか売れてない商品", **common)
        self.assertEqual(p2["intent"], "metric_filter")
        self.assertEqual(p2["filter_entity"], "product")
        self.assertEqual(len(p2["metric_filters"]), 1)
        self.assertEqual(p2["metric_filters"][0]["metric"], "qty")
        self.assertEqual(p2["metric_filters"][0]["op"], "<=")
        self.assertEqual(p2["metric_filters"][0]["value"], 100)
        self.assertEqual(p2["req_qty"], 1)

        # 3) 【アラート】在庫・確保割れしている商品
        p3 = parse_sales_query("在庫・確保割れしている商品", **common)
        self.assertEqual(p3["intent"], "inventory")
        self.assertEqual(p3["unresolved_terms"], [])

        # 4) 【推移】ここ1年で上がった・下がった商品比較
        p4 = parse_sales_query("ここ1年で上がった・下がった商品比較", **common)
        self.assertEqual(p4["intent"], "trend_both")

        # 5) 【単価】単価バラつき・安売りチェック
        p5 = parse_sales_query("単価バラつき・安売りチェック", **common)
        self.assertEqual(p5["intent"], "price_dispersion")

        # 6) 【得意先】和気産業の商談準備
        p6 = parse_sales_query("和気産業の商談準備", **common)
        self.assertEqual(p6["intent"], "meeting_prep")
        self.assertEqual(p6["customers"][0], "和気産業株式会社")

        # 7) 【提案】先月の防災トイレの売れ数と提案資料 → proposal_docs ではなく product_sales
        p7 = parse_sales_query("先月の防災トイレの売れ数と提案資料", **common)
        self.assertEqual(p7["intent"], "product_sales")
        self.assertTrue(len(p7["product_keywords"]) >= 1)

        # 8) 【季節】来月・再来月の季節先取り予告
        p8 = parse_sales_query("来月・再来月の季節先取り予告", **common)
        self.assertEqual(p8["intent"], "seasonal_preview")

    def test_chat_plan_a_jan_lookup_colloquial_and_pronoun_followup(self):
        """案Aチャット強化：JAN直接検索（13/12桁・末尾6桁）・口語価格質問・指示代名詞マルチターン引き継ぎを検証"""
        common = dict(
            all_customers=["株式会社テスト商事", "サンプル販売株式会社"],
            all_skus=["TST-01YE", "TST-02BK", "TST-03A"],
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text("テスト光るバンド"), _norm_search_text("サンプル電池チェッカー")],
            jan_master_dict={
                "TST-01YE": "4900000123456",
                "TST-02BK": "012345678901",
            },
        )
        # 1) 13桁JANをそのまま貼る → 自動SKU解決＆在庫照会へ直行
        p_jan13 = parse_sales_query("4900000123456", **common)
        self.assertEqual(p_jan13["exact_skus"], ["TST-01YE"])
        self.assertEqual(p_jan13["intent"], "inventory")
        self.assertEqual(p_jan13["unresolved_terms"], [])

        # 2) JAN末尾6桁＋売上ワード → 品番解決＆売上分析へ
        p_jan_tail = parse_sales_query("123456 の今年度の売れ数", **common)
        self.assertEqual(p_jan_tail["exact_skus"], ["TST-01YE"])
        self.assertEqual(p_jan_tail["intent"], "product_sales")

        # 3) 口語の単価質問（「テスト商事の単価いくら？」）
        p_price = parse_sales_query("テスト商事の単価いくら？", **common)
        self.assertEqual(p_price["intent"], "customer_price")
        self.assertEqual(p_price["customers"], ["株式会社テスト商事"])

        # 4) 指示代名詞マルチターン（「その商品の在庫ある？」「さっきの会社の単価いくら？」）
        p_prev = parse_sales_query("テスト商事の売上", **common)
        prev_ctx = {"parsed": p_prev, "top_customers": ["株式会社テスト商事"], "top_skus": ["TST-01YE"]}
        p_f1 = parse_sales_query("その商品の在庫ある？", prev_context=prev_ctx, **common)
        self.assertTrue(p_f1["is_followup"])
        self.assertEqual(p_f1["intent"], "inventory")
        self.assertIn("TST-01YE", p_f1["exact_skus"])

        p_f2 = parse_sales_query("さっきの会社の仕切いくら？", prev_context=prev_ctx, **common)
        self.assertTrue(p_f2["is_followup"])
        self.assertEqual(p_f2["intent"], "customer_price")
        self.assertIn("株式会社テスト商事", p_f2["customers"])

    def test_advisor_cause_diagnosis_mail_draft_safety_and_open_consult(self):
        """A+Bチャット機能：原因診断(数量/単価分解)・社外安全メール(原価/粗利/他社名除外)・オープン相談・吹き出し整形を検証"""
        from core.ai_chat_advisor import (
            execute_cause_diagnosis_query,
            execute_open_sales_consult_query,
            execute_sales_mail_draft_query,
            format_result_for_chat_bubble,
        )

        df = pd.DataFrame([
            # 前年同期：テスト商事が TST-01 を100個(10万円)購入
            {"年月": "2025年11月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "TST-01", "商品名": "テスト防災セット", "数量": 100, "金額": 100000, "粗利額": 45000},
            # 当期：テスト商事は TST-01 ゼロ（離脱）、他社(シークレット販売株式会社)は TST-02 を爆売れ
            {"年月": "2026年11月", "担当者": "水原", "得意先名": "株式会社テスト商事", "商品コード": "TST-03", "商品名": "テストライト", "数量": 10, "金額": 10000, "粗利額": 4000},
            {"年月": "2026年11月", "担当者": "小泉", "得意先名": "シークレット販売株式会社", "商品コード": "TST-02", "商品名": "テスト売れ筋トイレ", "数量": 300, "金額": 450000, "粗利額": 220000},
        ])
        common = dict(
            all_customers=df["得意先名"].unique().tolist(),
            all_skus=df["商品コード"].unique().tolist(),
            all_staffs=["水原", "小泉"],
            valid_ym=["2025年11月", "2026年11月"],
            latest_ym="2026年11月",
            fiscal_year=2026,
            product_name_norms=[_norm_search_text(x) for x in df["商品名"].unique()],
        )
        inv_map = {
            "TST-01": {"good_qty": 150, "name": "テスト防災セット"},
            "TST-02": {"good_qty": 500, "name": "テスト売れ筋トイレ"},
            "TST-03": {"good_qty": 80, "name": "テストライト"},
        }
        jan_map = {"TST-02": "4900000999999"}
        title_map = {"TST-01": "テスト防災セット", "TST-02": "テスト売れ筋トイレ", "TST-03": "テストライト"}

        # 1) 原因診断＆対策
        p_cd = parse_sales_query("テスト商事の売上が落ちてる理由と対策を教えて", **common)
        self.assertEqual(p_cd["intent"], "cause_diagnosis")
        res_cd = execute_cause_diagnosis_query(
            df, "2026年07月", "2026年11月", "2025年07月", "2025年11月", "今期",
            customers=p_cd["customers"], logi_inv_map=inv_map, jan_title_dict=title_map,
        )
        self.assertIn("TST-01", res_cd["top_skus"])
        self.assertIn("今年注文ゼロ", res_cd["chat_reply_md"])
        self.assertIn("数量要因", res_cd["chat_reply_md"])
        self.assertTrue(len(res_cd["quick_replies"]) >= 1)

        # 2) 社外安全メール自動作成（直前の会話から引き継ぎも検証＆原価/粗利/他社名ゼロ保証）
        p_ml = parse_sales_query(
            "おすすめの提案メールを作って",
            prev_context={"parsed": p_cd, "top_customers": res_cd["top_customers"], "top_skus": []},
            **common,
        )
        self.assertEqual(p_ml["intent"], "mail_draft")
        self.assertIn("株式会社テスト商事", p_ml["customers"])
        res_ml = execute_sales_mail_draft_query(
            "おすすめの提案メールを作って", df, "2026年07月", "2026年11月",
            customers=p_ml["customers"],
            staff_name="水原",
            logi_inv_map=inv_map,
            jan_title_dict=title_map,
            jan_master_dict=jan_map,
            member_default_min_map={"TST-02": 1200},
        )
        body = res_ml["draft_text"]
        self.assertIn("件名：", body)
        self.assertIn("株式会社テスト商事", body)
        self.assertIn("TST-02", body)
        self.assertIn("4900000999999", body)
        # 社外秘ガード：原価・粗利・他社名が1文字も入らないこと
        for forbidden in ("原価", "粗利", "シークレット販売"):
            self.assertNotIn(forbidden, body)

        # 3) オープン営業相談
        p_oc = parse_sales_query("今月なにを売ればいい？", **common)
        self.assertEqual(p_oc["intent"], "open_consult")
        res_oc = execute_open_sales_consult_query(
            "今月なにを売ればいい？", df, "2026年07月", "2026年11月", "2025年07月", "2025年11月", "今期",
            logi_inv_map=inv_map, jan_title_dict=title_map,
        )
        self.assertIn("TST-02", res_oc["top_skus"])

        # 4) チャット吹き出し整形
        md_out, chips_out = format_result_for_chat_bubble("テスト", p_cd, res_cd)
        self.assertIn("要因診断", md_out)
        self.assertTrue(len(chips_out) >= 1)

    def test_stock_and_realtime_order_queries_route_to_inventory_card(self):
        """品番の在庫数・注文数・確保数照会が4箱在庫カード(inventory)へ直行し、期間指定注文数や確保一覧は従来通り維持されることを検証"""
        common = dict(
            all_customers=["株式会社テスト商事"],
            all_skus=["AHM-107", "ADS-001BK"],
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        for q in (
            "AHM-107の在庫数",
            "AHM-107の注文数",
            "AHM-107のスマレジ注文数",
            "AHM-107の確保数",
            "AHM-107の在庫確保数",
        ):
            p = parse_sales_query(q, **common)
            self.assertEqual(p["intent"], "inventory", msg=f"query={q}")
            self.assertEqual(p["exact_skus"], ["AHM-107"], msg=f"query={q}")

        # 期間明示ありの注文数は売上集計(product_sales)を維持
        p_past = parse_sales_query("先月のAHM-107の注文数", **common)
        self.assertEqual(p_past["intent"], "product_sales")

        # 一覧・明細・誰が確保は kakuho_list を維持
        for q_k in ("在庫確保一覧", "誰が確保してる？", "AHM-107の確保明細"):
            pk = parse_sales_query(q_k, **common)
            self.assertEqual(pk["intent"], "kakuho_list", msg=f"query={q_k}")

    def test_kakuho_popup_shortens_product_name_and_renders_one_page_table(self):
        """在庫確保明細POPの商品名を短い統一表記へ揃え、横スクロールなしの1ページHTMLテーブルを生成することを検証"""
        from views.stock_chat_card import (
            _build_compact_kakuho_table_html,
            _extract_yayoi_kakuho_df,
            _shorten_kakuho_prod_name,
        )
        self.assertEqual(
            _shorten_kakuho_prod_name("青山1/（i30）【DMY-02】ダミー置き配プレート（4962644999999）", "DMY-02"),
            "ダミー置き配プレート",
        )
        raw_df = pd.DataFrame([
            {
                "商品コード": "DMY-02",
                "商品名": "青山1/（i30）【DMY-02】ダミー置き配プレート（4962644999999）",
                "受注日": "2026/12/23",
                "受注番号": "104764",
                "得意先名": "ダミーベンダー",
                "担当者": "水原",
                "倉庫": "スマレジB2B(1課確保)",
                "確保残数": 22,
                "納入期日": "2026/12/24",
                "備考": "",
            },
            {
                "商品コード": "DMY-02",
                "商品名": "ダミー置き配プレート",
                "受注日": "2026/12/02",
                "受注番号": "2810",
                "得意先名": "ダミー商事",
                "担当者": "",
                "倉庫": "共通倉庫",
                "確保残数": 100,
                "納入期日": "",
                "備考": "",
            },
        ])
        out_df = _extract_yayoi_kakuho_df(raw_df, ["DMY-02"], jan_title_dict={"DMY-02": "ダミー置き配プレート"})
        self.assertEqual(out_df["商品名"].tolist(), ["ダミー置き配プレート", "ダミー置き配プレート"])
        html_tbl = _build_compact_kakuho_table_html(out_df)
        self.assertIn("overflow-x:hidden", html_tbl)
        self.assertIn("ダミー置き配プレート", html_tbl)
        self.assertNotIn("青山1/（i30）", html_tbl)
        self.assertIn("スマレジ（1課）", html_tbl)
        self.assertNotIn("スマレジB2B(1課確保)", html_tbl)
        self.assertIn("font-size:15px", html_tbl)
        self.assertIn("100", html_tbl)
        self.assertIn("22", html_tbl)


if __name__ == "__main__":
    unittest.main()
