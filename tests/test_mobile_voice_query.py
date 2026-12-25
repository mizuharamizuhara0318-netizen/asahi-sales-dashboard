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

    def test_staff_customers_sales_df_aggregation_and_sorting(self):
        from core.sales_calc import build_staff_customers_sales_df

        dummy_df = pd.DataFrame([
            {"得意先名": "A商事", "商品コード": "SKU-1", "数量": 100, "金額": 50000, "粗利額": 15000},
            {"得意先名": "A商事", "商品コード": "SKU-2", "数量": 50, "金額": 30000, "粗利額": 9000},
            {"得意先名": "B産業", "商品コード": "SKU-1", "数量": 40, "金額": 120000, "粗利額": 48000},
        ])
        by_qty = build_staff_customers_sales_df(dummy_df, sort_by="販売数")
        self.assertEqual(list(by_qty.columns), ["順位", "得意先名", "販売数", "販売金額", "粗利額", "粗利率", "取扱品目数", "構成比"])
        self.assertEqual(by_qty.iloc[0]["得意先名"], "A商事")
        self.assertEqual(int(by_qty.iloc[0]["販売数"]), 150)
        self.assertEqual(int(by_qty.iloc[0]["販売金額"]), 80000)
        self.assertEqual(int(by_qty.iloc[0]["取扱品目数"]), 2)
        self.assertEqual(by_qty.iloc[0]["構成比"], "40.0%")

        by_amt = build_staff_customers_sales_df(dummy_df, sort_by="販売金額")
        self.assertEqual(by_amt.iloc[0]["得意先名"], "B産業")
        self.assertEqual(int(by_amt.iloc[0]["販売数"]), 40)
        self.assertEqual(by_amt.iloc[0]["構成比"], "60.0%")

        empty_df = build_staff_customers_sales_df(pd.DataFrame())
        self.assertTrue(empty_df.empty)

    def test_mobile_procurement_kakuho_summary_formatting(self):
        from views.procurement_view import _format_mobile_kakuho_summary

        rank_rows = [
            {"得意先名": "丸金株式会社", "数量": 120},
            {"得意先名": "和気産業", "数量": 80},
            {"得意先名": "テスト商事", "数量": 40},
            {"得意先名": "サンプル株式会社", "数量": 20},
            {"得意先名": "ダミー社", "数量": 10},
        ]
        summary_rank = _format_mobile_kakuho_summary(yayoi_rank_rows=rank_rows, max_items=3)
        self.assertEqual(summary_rank, "丸金株式会社(120) ／ 和気産業(80) ／ テスト商事(40) 他2社")

        det_rows = [
            {"得意先名": "A社", "数量": 15},
            {"得意先名": "B社", "数量": 50},
            {"得意先名": "A社", "数量": 25},
        ]
        summary_det = _format_mobile_kakuho_summary(yayoi_detail_rows=det_rows, max_items=4)
        self.assertEqual(summary_det, "B社(50) ／ A社(40)")
        self.assertEqual(_format_mobile_kakuho_summary([], []), "")

    def test_sidebar_navigation_covers_all_view_modes(self):
        import ast
        from pathlib import Path

        app_src = Path(__file__).resolve().parents[1].joinpath("app.py").read_text(encoding="utf-8")
        tree = ast.parse(app_src)
        consts = {}
        for node in tree.body:
            if isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
                name = node.targets[0].id
                if name in ("AI_ASSISTANT_VIEW_NAME", "PROCUREMENT_VIEW_NAME", "MANUAL_VIEW_NAME",
                            "VIEW_CATEGORIES", "PC_QUICK_NAV_ITEMS", "SIDEBAR_OTHER_GROUPS"):
                    consts[name] = node.value

        env = {}
        for k in ("AI_ASSISTANT_VIEW_NAME", "PROCUREMENT_VIEW_NAME", "MANUAL_VIEW_NAME"):
            if k in consts:
                env[k] = ast.literal_eval(consts[k])
        # 定数名参照を安全に解決（import定数はシンボル名で一致検証）
        def _eval_node(nd):
            if isinstance(nd, ast.Constant):
                return nd.value
            if isinstance(nd, ast.Name):
                return env.get(nd.id, f"__NAME__:{nd.id}")
            if isinstance(nd, ast.Tuple):
                return tuple(_eval_node(e) for e in nd.elts)
            if isinstance(nd, ast.List):
                return [_eval_node(e) for e in nd.elts]
            if isinstance(nd, ast.Dict):
                return {_eval_node(k): _eval_node(v) for k, v in zip(nd.keys, nd.values)}
            raise ValueError(f"Unsupported node: {type(nd)}")

        view_cats = _eval_node(consts["VIEW_CATEGORIES"])
        all_modes = {m for ms in view_cats.values() for m in ms}
        quick_items = _eval_node(consts["PC_QUICK_NAV_ITEMS"])
        other_groups = _eval_node(consts["SIDEBAR_OTHER_GROUPS"])
        manual_sym = env.get("MANUAL_VIEW_NAME", "__NAME__:MANUAL_VIEW_NAME")
        sidebar_modes = {m for _, m in quick_items} | {m for _, items in other_groups for _, m in items} | {manual_sym}
        self.assertEqual(sidebar_modes, all_modes)
        self.assertEqual(len(quick_items), 5)
        self.assertIn("🏢 得意先別ランキング", [m for _, m in quick_items])

    def test_phase1_ui_wave1_theme_and_sidebar_and_staff_health_bar(self):
        from pathlib import Path

        root = Path(__file__).resolve().parents[1]
        cfg_txt = root.joinpath(".streamlit", "config.toml").read_text(encoding="utf-8")
        self.assertIn('primaryColor = "#2563eb"', cfg_txt)

        app_src = root.joinpath("app.py").read_text(encoding="utf-8")
        self.assertIn("var DELAY_MS = 30000;", app_src)
        self.assertIn('key="sb_auto_close_10s_toggle"', app_src)
        self.assertIn("30秒でサイドバーを自動収納", app_src)
        self.assertIn("asahi-danger-btn-marker", app_src)
        self.assertIn("def _render_mobile_other_views_footer(", app_src)
        self.assertIn("def build_sync_health_bar_html(max_yayoi_dt, ao_mtime, ng_mtime, active_staff=\"\", is_staff_role=False):", app_src)

        # build_sync_health_bar_html のスタッフ向けトークンピル非表示（7日以内のみ警告）ロジック単体検証
        import ast
        from datetime import datetime, timedelta

        tree = ast.parse(app_src)
        fn_node = next(n for n in tree.body if isinstance(n, ast.FunctionDef) and n.name == "build_sync_health_bar_html")
        fn_node.decorator_list = []
        ns = {
            "datetime": datetime,
            "timedelta": timedelta,
            "pd": pd,
            "os": __import__("os"),
            "glob": __import__("glob"),
            "BASE_SHARE": "__nonexistent_share__",
            "AMZ_SHIP_CACHE_DIR": "__nonexistent_cache__",
            "_now_jst_safe": lambda: datetime(2026, 12, 25, 10, 30, 0),
            "_read_b2b_cache_updated_at_fast": lambda: ("2026/12/25 10:20:00", 0.0),
            "_read_b2b_token_remaining_days": lambda: (60, "file"),
        }
        exec(compile(ast.Module(body=[fn_node], type_ignores=[]), "<test_health>", "exec"), ns)
        fn = ns["build_sync_health_bar_html"]

        html_admin = fn(datetime(2026, 12, 24), 0, 0, is_staff_role=False)
        html_staff_ok = fn(datetime(2026, 12, 24), 0, 0, is_staff_role=True)
        self.assertIn("トークン残: 60日", html_admin)
        self.assertNotIn("トークン残", html_staff_ok)

        # 残り5日（7日以内）はスタッフにも警告表示されること
        ns["_read_b2b_token_remaining_days"] = lambda: (5, "file")
        html_staff_warn = fn(datetime(2026, 12, 24), 0, 0, is_staff_role=True)
        self.assertIn("トークン残: 5日", html_staff_warn)


if __name__ == "__main__":
    unittest.main()
