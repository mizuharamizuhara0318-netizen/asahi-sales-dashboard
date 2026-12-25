"""views/procurement_view.py の集計補助関数の軽量テスト（unittest／外部ファイル非依存・ダミーデータのみ）。

実行: python -m unittest tests.test_procurement_view -v
"""
import os
import sys
import unittest

import pandas as pd

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from views import procurement_view as pv  # noqa: E402


def _inv_csv(rows) -> bytes:
    cols = ["商品ID", "商品名", "倉庫ID", "倉庫名", "品質区分ID", "品質区分",
            "在庫数(引当数を含む)", "出荷予定数", "出荷可能数", "入荷予定数", "出庫禁止数"]
    return pd.DataFrame(rows, columns=cols).to_csv(index=False).encode("cp932")


def _main_df(**over) -> pd.DataFrame:
    base = {
        "品番": ["A-1", "B-2", "C-3"], "品番_正規化": ["A-1", "B-2", "C-3"],
        "商品センター": ["青山", "名古屋", "青山"], "商品区分": ["商品A", "商品B", "商品C"],
        "74期": [0, 5, 0], "75期": [0, 5, 0], "76期": [10, 5, 0], "77期": [100, 0, 0],
        "1課発注点": [50, 10, 0], "2課発注点": [0, 0, 0],
        "在庫数_ロジザード": [30, 100, 0], "入荷予定数_ロジザード": [0, 0, 20],
        "確保数_ロジザード": [5, 0, 0], "在庫確保_弥生": [20, 0, 0],
        "入荷予定日_ロジザード": ["", "", "12/20"], "在庫回転率": [100, 10, 100],
        "今週売数": [0, 0, 0], "先週売数": [0, 0, 0],
        "前回決定事項": ["", "", ""], "決定事項": ["", "", ""], "関連会社検索用": ["丸藤", "", ""],
        "バッジ表示": ["", "", ""], "ABCランク": ["A", "C", "C"],
        "新商品": [False, False, False], "急増": [False, False, False], "滞留": [False, False, False],
        "粗利額": [500, 0, 0], "今期出荷": [10, 0, 0],
    }
    base.update(over)
    return pd.DataFrame(base)


class TestInventory(unittest.TestCase):
    def test_excludes_bad_and_uninspected_and_merges_duplicates(self):
        rows = [
            ["abc-1", "A", 1, "青山", 1, "良品", 10, 0, 10, 20, 0],
            ["ABC－1", "A", 1, "三重", 1, "良品", 5, 0, 5, 0, 0],       # 表記ゆれ＋三重=青山 → 合算
            ["ABC-1", "A", 1, "青山", 2, "未検", 100, 0, 100, 0, 0],
            ["ABC-1", "A", 1, "青山", 3, "不良", 50, 0, 50, 0, 0],
            ["ABC-1", "A", 1, "青山", 13, "在庫確保分", 7, 0, 7, 0, 0],
        ]
        agg = pv.load_inventory_agg([_inv_csv(rows)])
        self.assertEqual(len(agg), 1)
        r = agg.iloc[0]
        self.assertEqual(r["商品ID"], "ABC-1")
        self.assertEqual(r["free_stock"], 15)
        self.assertEqual(r["free_stock_aoyama"], 15)
        self.assertEqual(r["incoming_qty"], 20)
        self.assertEqual(r["logizard_reserved_qty"], 7)
        self.assertEqual(r["uninspected_qty"], 100)

    def test_apply_inventory_overrides_and_missing_sku_is_zero(self):
        agg = pv.load_inventory_agg([_inv_csv([["A-1", "A", 1, "青山", 1, "良品", 8, 0, 8, 3, 0]])])
        out, used = pv.apply_inventory(_main_df(), agg)
        self.assertTrue(used)
        self.assertEqual(out.loc[0, "在庫数_ロジザード"], 8)
        self.assertEqual(out.loc[0, "入荷予定数_ロジザード"], 3)
        self.assertEqual(out.loc[1, "在庫数_ロジザード"], 0)
        out2, used2 = pv.apply_inventory(_main_df(), pd.DataFrame())
        self.assertFalse(used2)
        self.assertEqual(out2.loc[0, "在庫数_ロジザード"], 30)

    def test_apply_inventory_uses_t_col_good_plus_uninspected_never_negative(self):
        # 出荷可能数がマイナス(-429)でも、在庫数_ロジザードはT列『在庫数(引当数を含む)』の良品＋未検(0以上)を出し、入荷予定数に未検を二重加算しない
        rows = [
            ["A-1", "A", 1, "青山", 1, "良品", 120, 549, -429, 300, 0],
            ["A-1", "A", 1, "青山", 2, "未検品", 80, 0, 80, 0, 0],
            ["A-1", "A", 1, "青山", 3, "不良", 50, 0, 50, 0, 0],
            ["A-1", "A", 1, "青山", 13, "在庫確保分", 40, 0, 40, 0, 0],
        ]
        agg = pv.load_inventory_agg([_inv_csv(rows)])
        out, used = pv.apply_inventory(_main_df(), agg)
        self.assertTrue(used)
        self.assertEqual(out.loc[0, "良品在庫_ロジザード"], 120)
        self.assertEqual(out.loc[0, "未検在庫_ロジザード"], 80)
        self.assertEqual(out.loc[0, "在庫数_ロジザード"], 200)   # 良品120 + 未検品80（-429は使わない）
        self.assertEqual(out.loc[0, "入荷予定数_ロジザード"], 300)  # 未検80を二重加算しない
        self.assertEqual(out.loc[0, "確保数_ロジザード"], 40)

    def test_template_has_synced_top_horizontal_scrollbar(self):
        path = os.path.join(os.path.dirname(pv.__file__), "procurement_tab1.html")
        with open(path, encoding="utf-8") as f:
            html = f.read()
        self.assertIn('id="top-x-scroll"', html)
        self.assertIn("overflow-x: scroll;", html)
        self.assertIn("scrollTableX(", html)
        self.assertIn("良品在庫_ロジザード", html)
        self.assertIn("未検在庫_ロジザード", html)


class TestStockFormulas(unittest.TestCase):
    def test_free_stock_after_arrival(self):
        # 入荷後のフリー在庫 = 在庫数 + 入荷予定数 - 在庫確保(弥生＋スマレジ)（※ロジザード確保数は二重加算しない）
        out = pv.recompute_stock_flags(_main_df())
        self.assertEqual(list(out["入荷後のフリー在庫"]), [30 + 0 - 20, 100, 0 + 20 - 0])

    def test_order_flag_uses_point1_plus_point2(self):
        # 発注検討フラグ = 入荷後のフリー在庫 - (1課発注点 + 2課発注点)
        df = _main_df(**{"2課発注点": [5, 10, 0]})
        out = pv.recompute_stock_flags(df)
        self.assertEqual(list(out["発注検討フラグ"]), [10 - 55, 100 - 20, 20 - 0])

    def test_negative_flag_means_need_order(self):
        df = _main_df(**{"在庫数_ロジザード": [30, 100, 0], "1課発注点": [50, 100, 21]})
        out = pv.recompute_stock_flags(df)
        # A-1: 10-50=-40(要発注) / B-2: 100-100=0(対象外) / C-3: 20-21=-1(要発注)
        self.assertEqual(list(out["発注検討フラグ"]), [-40, 0, -1])
        self.assertEqual(list(pv.filter_procurement_rows(out, "need_order")["品番"]), ["A-1", "C-3"])
        self.assertEqual(list(pv.filter_procurement_rows(out, "need_order_a")["品番"]), ["A-1"])
        self.assertEqual(pv.summarize_procurement(out.assign(cost_missing=False, 売上高=0))["need_order"], 2)

    def test_parse_initial_flag_matches_formula(self):
        # 発注検討表Excel読込時の初期値も同じ式（p1 + p2）であること
        with open(pv.__file__, encoding="utf-8") as f:
            src = f.read()
        self.assertIn("(stock + incoming) - y_sec - (p1 + p2),", src)

    def test_zure_is_logizard_minus_yayoi(self):
        out = pv.recompute_stock_flags(_main_df())
        self.assertEqual(list(out["確保数のズレ"]), [5 - 20, 0, 0])


class TestTemplateFormula(unittest.TestCase):
    def test_js_recalc_uses_point1_plus_point2(self):
        path = os.path.join(os.path.dirname(pv.__file__), "procurement_tab1.html")
        with open(path, encoding="utf-8") as f:
            html = f.read()
        self.assertIn('const pSum = Number(r["1課発注点"] || 0) + Number(r["2課発注点"] || 0);', html)
        self.assertEqual(html.count('r["発注検討フラグ"] = Number(r["入荷後のフリー在庫"] || 0) - pSum;'), 2)


class TestSyncHealthBarAlerts(unittest.TestCase):
    def test_weekday_b2b_stall_and_stale_logizard_trigger_alerts(self):
        """平日日中にB2B同期が60分超停止で赤バッジ、平日10時以降の前日ロジザードで警告、夜間・休日は過剰警告しないことを検証"""
        import ast, glob as _glob
        from datetime import datetime, timedelta

        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "app.py"), encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src)

        class _DummySt:
            @staticmethod
            def cache_data(**kwargs):
                return lambda fn: fn

        def _run_bar(now_jst, b2b_up_str, inv_dt_jst):
            inv_utc_ts = (inv_dt_jst - timedelta(hours=9)).timestamp()
            ns = {
                "st": _DummySt,
                "os": os,
                "glob": _glob,
                "pd": pd,
                "datetime": datetime,
                "timedelta": timedelta,
                "BASE_SHARE": "/nonexistent",
                "AMZ_SHIP_CACHE_DIR": "/nonexistent",
                "_now_jst_safe": lambda: now_jst,
                "_read_b2b_cache_updated_at_fast": lambda: (b2b_up_str, 0.0),
                "_read_b2b_token_remaining_days": lambda: (60, "file"),
            }
            for node in tree.body:
                if isinstance(node, ast.FunctionDef) and node.name == "build_sync_health_bar_html":
                    exec(ast.get_source_segment(src, node), ns)
                    break
            return ns["build_sync_health_bar_html"](now_jst, inv_utc_ts, inv_utc_ts, "")

        # 1) 平日11:30にB2Bが09:50止まり(100分前)＆ロジザードが前日 → B2B赤・ロジザード黄警告
        html_warn = _run_bar(
            datetime(2026, 12, 23, 11, 30, 0),  # 水曜
            "2026/12/23 09:50:00",
            datetime(2026, 12, 22, 9, 0, 0),
        )
        self.assertIn('h-pill h-err">🚨 B2B同期停止注意:', html_warn)
        self.assertIn('h-pill h-warn">⚠️ ロジザード在庫:', html_warn)
        self.assertIn("前日のまま・要更新", html_warn)

        # 2) 平日11:30に2日前ロジザード → 赤警告
        html_err2 = _run_bar(
            datetime(2026, 12, 23, 11, 30, 0),
            "2026/12/23 11:20:00",
            datetime(2026, 12, 21, 9, 0, 0),
        )
        self.assertIn('h-pill h-ok">⚡ B2B同期: 正常', html_err2)
        self.assertIn('h-pill h-err">🚨 ロジザード在庫:', html_err2)

        # 3) 日曜11:30はB2Bが3時間前・ロジザードが前日でも過剰な赤/黄警告にしない
        html_sun = _run_bar(
            datetime(2026, 12, 20, 11, 30, 0),  # 日曜
            "2026/12/20 08:30:00",
            datetime(2026, 12, 19, 9, 0, 0),
        )
        self.assertNotIn("h-err", html_sun)
        self.assertIn('h-pill h-info">📦 ロジザード在庫:', html_sun)


class TestCostMissing(unittest.TestCase):
    def test_cost_missing_rows_are_kept_and_flagged(self):
        out = pv.attach_cost_flags(_main_df(), {"a-1": 100, "B-2": 0})
        self.assertEqual(len(out), 3)
        self.assertEqual(list(out["cost_missing"]), [False, True, True])
        self.assertEqual(out.loc[0, "新原価"], 100)

    def test_profit_excludes_cost_missing_and_summary_warns(self):
        df = pv.attach_cost_flags(pv.recompute_stock_flags(_main_df()), {"A-1": 60, "B-2": 0})
        df = pv.compute_profit_columns(df, {"A-1": 10, "B-2": 5, "C-3": 0}, {"A-1": 1000, "B-2": 500, "C-3": 0})
        self.assertEqual(df.loc[0, "粗利額"], 400)
        self.assertEqual(df.loc[0, "粗利率"], 40.0)
        self.assertEqual(df.loc[1, "粗利額"], 0)
        self.assertEqual(df.loc[1, "売上高"], 500)
        s = pv.summarize_procurement(df)
        self.assertEqual(s["total_gross_profit"], 400)
        self.assertEqual(s["cost_missing_count"], 2)
        self.assertEqual(s["cost_missing_sold_count"], 1)

    def test_summary_dedups_duplicate_codes(self):
        df = pv.attach_cost_flags(pv.recompute_stock_flags(_main_df()), {"A-1": 60, "B-2": 10, "C-3": 10})
        df = pd.concat([df, df.iloc[[0]]], ignore_index=True)
        df = pv.compute_profit_columns(df, {"A-1": 10}, {"A-1": 1000})
        s = pv.summarize_procurement(df)
        self.assertEqual(s["dup_code_rows"], 1)
        self.assertEqual(s["total_gross_profit"], 400)

    def test_abc_ranking(self):
        self.assertEqual(list(pv.assign_abc(_main_df(**{"粗利額": [600, 300, 100]}))), ["A", "B", "C"])
        self.assertEqual(list(pv.assign_abc(_main_df(**{"粗利額": [0, -5, 0]}))), ["C", "C", "C"])


class TestBadgeAndFilter(unittest.TestCase):
    def test_badge_string_and_extra_hook(self):
        row = {"ABCランク": "A", "新商品": True, "急増": False, "滞留": False}
        self.assertEqual(pv.make_badge_str(row), "👑A 🆕新")
        self.assertTrue(pv.make_badge_str(row, "⚠️スマレジ重複注意").endswith("⚠️スマレジ重複注意"))
        self.assertEqual(pv.make_badge_str({"ABCランク": "C", "新商品": False, "急増": False, "滞留": False}), "C")

    def test_filter_modes_center_and_keyword(self):
        df = pv.recompute_stock_flags(_main_df())
        f = lambda *a, **k: list(pv.filter_procurement_rows(df, *a, **k)["品番"])  # noqa: E731
        self.assertEqual(f("need_order"), ["A-1"])
        self.assertEqual(f("zure"), ["A-1"])
        self.assertEqual(f("incoming"), ["C-3"])
        self.assertEqual(f("secured"), ["A-1"])
        self.assertEqual(f("all", center="名古屋"), ["B-2"])
        self.assertEqual(f("all", keyword="丸藤"), ["A-1"])
        self.assertEqual(f("all", keyword="商品c"), ["C-3"])
        self.assertEqual(len(f("all")), 3)

    def test_trend_flags_use_quantities_only(self):
        df = pv.recompute_stock_flags(_main_df(**{
            "在庫回転率": [10, 10, 10], "在庫数_ロジザード": [2000, 0, 0], "確保数_ロジザード": [0, 0, 0],
            "在庫確保_弥生": [0, 0, 0], "今期出荷": [0, 0, 0]}))
        out = pv.apply_trend_flags(df, 20.0)
        self.assertTrue(bool(out.loc[0, "滞留"]))
        self.assertFalse(bool(out.loc[1, "滞留"]))
        self.assertNotIn("在庫金額", out.columns)


class TestSalesStats(unittest.TestCase):
    @staticmethod
    def _sales_df():
        d = pd.to_datetime
        return pd.DataFrame({
            "日付_dt": d(["2026-12-17", "2026-12-12", "2026-12-05", "2026-01-10", "2026-12-16"]),
            "商品コード": ["a-1", "A-1", "A-1", "A-1", "A-1"],
            "得意先名": ["甲社", "乙社", "甲社", "甲社", "アマゾンセラー"],
            "数量": [3, 2, 4, 50, 999], "金額": [300, 200, 400, 5000, 99900],
            "担当者": ["田中", "田中", "鈴木", "鈴木", ""],
        })

    def test_weeks_periods_and_exclusions(self):
        st_ = pv.build_sales_stats(self._sales_df(), ["A-1"])
        self.assertEqual(st_["this_w_qty"]["A-1"], 5)   # 12/11〜12/17
        self.assertEqual(st_["prev_w_qty"]["A-1"], 4)   # 12/04〜12/10
        self.assertEqual(st_["konki_qty"]["A-1"], 9)
        self.assertEqual(st_["konki_amt"]["A-1"], 900)
        self.assertEqual(st_["ki_qty_maps"]["77期"]["A-1"], 50)
        comp = st_["comp_map"]["A-1"][pv.KI_NOW_KEY]
        self.assertEqual((comp[0]["得意先名"], comp[0]["数量"]), ("甲社", 7))
        self.assertEqual(st_["det_map"]["A-1"][0]["日付"], "2026-12-17")

    def test_empty_is_safe(self):
        self.assertEqual(pv.build_sales_stats(pd.DataFrame(), ["A-1"])["konki_qty"], {})
        self.assertEqual(pv.build_sales_stats(None, ["A-1"])["comp_map"], {})

    def test_reconcile_past_ki(self):
        comp = {}
        out = pv.reconcile_past_ki(_main_df(), {"77期": {"A-1": 80}, "76期": {"A-1": 4}}, comp)
        self.assertEqual(out.loc[0, "77期"], 80)
        self.assertEqual(out.loc[0, "76期"], 10)
        gap = comp["A-1"]["76期"][-1]
        self.assertEqual(gap["数量"], 6)
        self.assertIn("Excel台帳", gap["得意先名"])


class TestYayoi(unittest.TestCase):
    def test_maps_are_display_only_totals(self):
        ydf = pd.DataFrame({
            "受注番号": ["S1", "S2"], "得意先名": ["甲社", "乙社"], "商品コード": ["a-1", "A-1"], "数量": [3, 4],
            "受注日": ["2026/12/01", "2026/12/02"], "納入期日": ["", ""], "倉庫名": ["", ""],
            "備考": ["", ""], "担当者名": ["", ""],
        })
        ydf["品番_正規化"] = ydf["商品コード"].map(pv.normalize_code)
        totals, detail, rank, search = pv.build_yayoi_maps(ydf)
        self.assertEqual(totals, {"A-1": 7})
        self.assertEqual(len(detail["A-1"]), 2)
        self.assertEqual(rank["A-1"][0]["数量"], 4)
        self.assertIn("甲社", search["A-1"])


class TestSharedEditsProtection(unittest.TestCase):
    def test_apply_shared_edits_updates_decision_by_normalized_sku(self):
        df = _main_df()
        df["発注日"] = ""
        edits = {
            "a－1": {"dec": "3000個発注", "odate": "12/21", "ndate": "1/15", "p1": 80, "p2": 20},
        }
        out = pv.apply_shared_edits(df, edits)
        self.assertEqual(out.loc[0, "決定事項"], "3000個発注")
        self.assertEqual(out.loc[0, "発注日"], "12/21")
        self.assertEqual(out.loc[0, "入荷予定日_ロジザード"], "1/15")
        self.assertEqual(int(out.loc[0, "1課発注点"]), 80)
        self.assertEqual(int(out.loc[0, "2課発注点"]), 20)

    def test_template_keeps_dirty_edits_when_save_fails_and_escapes_decision(self):
        path = os.path.join(os.path.dirname(pv.__file__), "procurement_tab1.html")
        with open(path, encoding="utf-8") as f:
            html = f.read()
        self.assertIn('if (d.ok) {', html)
        self.assertIn('value="${escHtml(r["決定事項"] || "")}"', html)

    def test_overlay_smaregi_kakuho_tracks_missing_skus_and_updates_totals(self):
        base_data = {
            "m_df": _main_df().assign(cost_missing=False, 売上高=0),
            "yayoi_detail": {},
            "yayoi_rank": {},
            "yayoi_label": "在庫確保.xlsx",
            "yayoi_rows": 0,
        }
        df_sm = pd.DataFrame([
            {
                "受注番号": "S-101", "得意先名": "スマレジ社A", "商品コード": "A-1", "数量": 15,
                "受注日": "2026/12/22", "納入期日": "", "倉庫名": "スマレジB2B(在庫確保)",
                "備考": "催事用", "担当者名": "水原", "品番_正規化": "A-1",
            },
            {
                "受注番号": "S-102", "得意先名": "スマレジ社B", "商品コード": "NEW-999", "数量": 25,
                "受注日": "2026/12/22", "納入期日": "", "倉庫名": "スマレジB2B(在庫確保)",
                "備考": "新商品", "担当者名": "小泉", "品番_正規化": "NEW-999",
            },
        ])
        out = pv._overlay_shared_edits_on_data(base_data, None, df_sm)
        self.assertEqual(int(out["m_df"].loc[0, "在庫確保_弥生"]), 35)  # 20 + 15
        miss_df = out.get("smaregi_missing_df")
        self.assertIsNotNone(miss_df)
        self.assertEqual(len(miss_df), 1)
        self.assertEqual(miss_df.iloc[0]["商品コード"], "NEW-999")


class TestDept1CoopVendorExclusion(unittest.TestCase):
    def test_coop_vendor_matcher_covers_all_7_names_and_variants(self):
        for name in [
            "株式会社丸藤",
            "㈱トップ産業",
            "ｶﾜﾀｷ コーポレーション",
            "くらし企画株式会社",
            "清水産業㈱",
            "オバタ",
            "有限会社 アーネスト",
        ]:
            self.assertTrue(pv._is_dept1_coop_vendor(name), msg=f"should match: {name}")
        for other in ["一般商店", "アスクル", "モノタロウ", ""]:
            self.assertFalse(pv._is_dept1_coop_vendor(other), msg=f"should not match: {other}")

    def test_excludes_coop_vendors_from_dept1_order_point_without_inflating_dept2(self):
        sales_df = pd.DataFrame({
            "日付_dt": pd.to_datetime([
                "2026-10-01", "2026-10-02", "2026-10-03",  # A-1: 1課通常400 / 生協300 / 2課300
                "2026-10-04",                               # B-2: 生協のみ500
                "2026-10-05", "2026-10-06",                 # C-3: 生協200 / 2課300
            ]),
            "商品コード": ["A-1", "A-1", "A-1", "B-2", "C-3", "C-3"],
            "得意先名": ["一般得意先", "株式会社丸藤", "二課得意先", "㈱トップ産業", "カワタキ", "二課得意先"],
            "数量": [400, 300, 300, 500, 200, 300],
            "金額": [40000, 30000, 30000, 50000, 20000, 30000],
            "担当者": ["小泉", "水原", "鈴木", "西山", "河端", "田中"],
        })
        df_main = _main_df(**{"1課発注点": [1000, 500, 500], "2課発注点": [0, 0, 0]})

        breakdown = pv._compute_dept_weight_breakdown(sales_df, pd.DataFrame(), ["A-1", "B-2", "C-3"])
        self.assertEqual(breakdown["A-1"], (400.0, 300.0, 300.0))
        self.assertEqual(breakdown["B-2"], (0.0, 0.0, 500.0))
        self.assertEqual(breakdown["C-3"], (0.0, 300.0, 200.0))

        # 既存 compute_dept_weights の戻り値型（2要素タプル）の互換性を確認
        w_compat = pv.compute_dept_weights(sales_df, pd.DataFrame(), ["A-1", "B-2", "C-3"])
        self.assertEqual(w_compat["A-1"], (700.0, 300.0))
        self.assertEqual(w_compat["B-2"], (500.0, 0.0))

        excl = {c: wc for c, (_, _, wc) in breakdown.items() if wc > 0}
        out = pv.allocate_dept_order_points(df_main, w_compat, dept1_excluded_weights=excl)
        # A-1: 1課通常400 / 2課300（生協300分だけ減額し2課は増えない）
        self.assertEqual((int(out.loc[0, "1課発注点"]), int(out.loc[0, "2課発注点"])), (400, 300))
        # B-2: 生協のみなので 1課=0, 2課=0
        self.assertEqual((int(out.loc[1, "1課発注点"]), int(out.loc[1, "2課発注点"])), (0, 0))
        # C-3: 生協200・2課300 → 1課=0, 2課=300
        self.assertEqual((int(out.loc[2, "1課発注点"]), int(out.loc[2, "2課発注点"])), (0, 300))

    def test_pre_split_rows_and_shared_edits_and_reservations_behavior(self):
        # すでに2課発注点>0の行でも1課発注点から生協比率分のみ除外、共有編集は手入力優先、弥生確保数は除外しない
        sales_df = pd.DataFrame({
            "日付_dt": pd.to_datetime(["2026-10-01", "2026-10-02"]),
            "商品コード": ["A-1", "A-1"],
            "得意先名": ["一般得意先", "くらし企画"],
            "数量": [400, 200],
            "金額": [40000, 20000],
            "担当者": ["小泉", "松平"],
        })
        ydf = pd.DataFrame({
            "受注番号": ["S1", "S2"],
            "得意先名": ["清水産業", "オバタ"],
            "商品コード": ["A-1", "B-2"],
            "数量": [30, 50],
            "受注日": ["2026/12/01", "2026/12/01"],
            "納入期日": ["", ""],
            "倉庫名": ["", ""],
            "備考": ["", ""],
            "担当者名": ["小泉", "水原"],
            "品番_正規化": ["A-1", "B-2"],
        })
        # 確保数マップ自体は生協ベンダーを除外しないこと
        y_totals, _, _, _ = pv.build_yayoi_maps(ydf)
        self.assertEqual(y_totals, {"A-1": 30, "B-2": 50})

        # 売上集計自体も生協ベンダーを除外しないこと
        stats = pv.build_sales_stats(sales_df, ["A-1"])
        self.assertEqual(stats["konki_qty"]["A-1"], 600)

        # 事前分割行（1課600, 2課200）で生協比率(230/630)だけ1課から除外され2課200は不変
        df_main = _main_df(**{"1課発注点": [600, 100, 0], "2課発注点": [200, 0, 0]})
        breakdown = pv._compute_dept_weight_breakdown(sales_df, ydf, ["A-1", "B-2", "C-3"])
        w_compat = {c: (w1 + wc, w2) for c, (w1, w2, wc) in breakdown.items()}
        excl = {c: wc for c, (_, _, wc) in breakdown.items() if wc > 0}
        out = pv.allocate_dept_order_points(df_main, w_compat, dept1_excluded_weights=excl)
        self.assertEqual(int(out.loc[0, "1課発注点"]), round(600 * (400 / 630)))
        self.assertEqual(int(out.loc[0, "2課発注点"]), 200)
        self.assertEqual(int(out.loc[1, "1課発注点"]), 0)  # B-2はオバタ確保のみのため1課=0

        # 共有編集（手動修正）があれば手入力が優先されること
        out_ed = pv.apply_shared_edits(out, {"A-1": {"p1": 777}})
        self.assertEqual(int(out_ed.loc[0, "1課発注点"]), 777)


class TestDecisionRolloverAndUiCleanup(unittest.TestCase):
    def test_apply_shared_edits_supports_prev_dec_backward_compatibly(self):
        df = _main_df(**{"前回決定事項": ["旧メモA", "旧メモB", ""], "決定事項": ["今回A", "今回B", ""]})
        df["発注日"] = ""
        # prev_dec を含む品番は前回決定事項を更新し、含まない品番は元の前回決定事項を維持
        out = pv.apply_shared_edits(df, {
            "A-1": {"prev_dec": "前回会議で3000個", "dec": ""},
            "B-2": {"dec": "新メモB"},
        })
        self.assertEqual(out.loc[0, "前回決定事項"], "前回会議で3000個")
        self.assertEqual(out.loc[0, "決定事項"], "")
        self.assertEqual(out.loc[1, "前回決定事項"], "旧メモB")
        self.assertEqual(out.loc[1, "決定事項"], "新メモB")

    def test_build_rollover_decision_updates_moves_only_non_empty_decisions(self):
        df = _main_df(**{
            "前回決定事項": ["古いA", "残すべきB", ""],
            "決定事項": ["3000個発注", "   ", "様子見"],
        })
        updates = pv.build_rollover_decision_updates(df, updated_at="2026/12/25 11:30", updated_by="admin")
        # 決定事項が空の B-2 は対象外（元の前回決定事項を消さない）
        self.assertEqual(set(updates.keys()), {"A-1", "C-3"})
        self.assertEqual(updates["A-1"]["prev_dec"], "3000個発注")
        self.assertEqual(updates["A-1"]["dec"], "")
        self.assertEqual(updates["C-3"]["prev_dec"], "様子見")
        self.assertEqual(updates["C-3"]["dec"], "")
        # 自動計算の発注点をロックしないよう p1/p2 は含めない
        self.assertNotIn("p1", updates["A-1"])
        self.assertNotIn("p2", updates["A-1"])

        # 移し替え適用後の確認
        applied = pv.apply_shared_edits(df, updates)
        self.assertEqual(applied.loc[0, "前回決定事項"], "3000個発注")
        self.assertEqual(applied.loc[0, "決定事項"], "")
        self.assertEqual(applied.loc[1, "前回決定事項"], "残すべきB")
        self.assertEqual(applied.loc[2, "前回決定事項"], "様子見")
        self.assertEqual(applied.loc[2, "決定事項"], "")

    def test_cost_missing_warning_removed_and_move_to_prev_buttons_present(self):
        with open(pv.__file__, encoding="utf-8") as f:
            py_src = f.read()
        self.assertNotIn("原価が 0円／未登録の品番が", py_src)
        self.assertIn("決定事項→前回へ一括移し替え", py_src)

        path = os.path.join(os.path.dirname(pv.__file__), "procurement_tab1.html")
        with open(path, encoding="utf-8") as f:
            html = f.read()
        self.assertIn("moveDecisionToPrev(", html)
        self.assertIn("moveDecisionToPrevFromModal()", html)
        self.assertIn('rec.prev_dec = String(rowObj["前回決定事項"] || "").trim();', html)


if __name__ == "__main__":
    unittest.main()
