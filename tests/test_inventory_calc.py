# -*- coding: utf-8 -*-
"""
core/inventory_calc.py および外出先5秒即答在庫チャットのダミーデータ専用自動テスト
（実データ・認証情報は一切使用しない）
"""
from datetime import datetime
import os
import tempfile
import unittest

import pandas as pd

from core.inventory_calc import (
    SMAREGI_KAKUHO_DEPT1_LABEL,
    SMAREGI_KAKUHO_DEPT2_LABEL,
    SMAREGI_KAKUHO_WAREHOUSE_LABEL,
    build_stock_quick_reply_and_internal_memo,
    classify_kakuho_staff_dept,
    compute_pseudo_rt_sku_stock,
    detect_yayoi_b2b_overlaps,
    detect_yayoi_smaregi_kakuho_overlaps,
    evaluate_four_source_freshness,
    extract_sales_staff_from_b2b_order,
    extract_smaregi_kakuho_rows,
    find_instock_alternative_skus,
    find_same_series_skus,
    format_smaregi_dept_breakdown_text,
    is_smaregi_kakuho_order,
    parse_logizard_dataframe_into_map,
    record_and_verify_rt_stock_log,
    resolve_valid_incoming_qty,
    sanitize_b2b_orders_for_rt_stock,
    sanitize_kakuho_note,
    split_kakuho_breakdown_for_sku,
)
from views.ai_assistant_view import _clean_query_for_fuzzy, execute_inventory_query, parse_sales_query


class TestInventoryCalcAndStockChat(unittest.TestCase):
    def test_logizard_incoming_qty_no_duplicate_addition_and_avail_split(self):
        # 同一倉庫(青山)で品質区分1/2/13の3行に同じ入荷予定数300が入っていても 300 になること（900にならない！）
        # 別倉庫(名古屋)の入荷予定数200は合算され 300 + 200 = 500 になること
        ldf = pd.DataFrame([
            {"商品ID": "ABO-2830A", "商品名": "緊急トイレ30回分", "倉庫名": "三重青山倉庫", "品質区分ID": 1, "在庫数(引当数を含む)": 120, "出荷可能数": 100, "入荷予定数": 300},
            {"商品ID": "ABO-2830A", "商品名": "緊急トイレ30回分", "倉庫名": "三重青山倉庫", "品質区分ID": 2, "在庫数(引当数を含む)": 40, "出荷可能数": 0, "入荷予定数": 300},
            {"商品ID": "ABO-2830A", "商品名": "緊急トイレ30回分", "倉庫名": "三重青山倉庫", "品質区分ID": 13, "在庫数(引当数を含む)": 20, "出荷可能数": 0, "入荷予定数": 300},
            {"商品ID": "ABO-2830A", "商品名": "緊急トイレ30回分", "倉庫名": "名古屋倉庫", "品質区分ID": 1, "在庫数(引当数を含む)": 80, "出荷可能数": 70, "入荷予定数": 200},
        ])
        lmap = {}
        parse_logizard_dataframe_into_map(ldf, lmap)
        rec = lmap["ABO-2830A"]
        self.assertEqual(rec["incoming_qty"], 500)
        self.assertEqual(rec["good_qty"], 200)
        self.assertEqual(rec["avail_qty"], 170)
        self.assertEqual(rec["aoyama_avail"], 100)
        self.assertEqual(rec["nagoya_avail"], 70)
        self.assertEqual(rec["uninspected_qty"], 40)

    def test_resolve_valid_incoming_qty_blocks_past_date_double_count(self):
        ref = datetime(2026, 12, 15, 10, 0)
        # 12/05（過去日）の発注表入荷500は既に入庫済みとみなし加算しない
        self.assertEqual(resolve_valid_incoming_qty(0, 500, "12/05", ref_dt=ref), 0)
        # 12/25（未来日）の発注表入荷500は有効
        self.assertEqual(resolve_valid_incoming_qty(100, 500, "12/25", ref_dt=ref), 500)

    def test_b2b_sanitize_deducts_today_shipped_and_isolates_zombies_and_parents(self):
        now = datetime(2026, 12, 15, 15, 0)
        anc = datetime(2026, 12, 15, 8, 30)
        orders = {
            # ① 当日出荷済（14:00出荷完了）→ 朝8:30在庫から差し引くべき
            "o1": {"order_status": "5", "order_status_name": "出荷済", "group_order_type": "0", "commit_date": "2026-12-15", "plg_raku2_order_date": "2026-12-15", "details": [{"product_code": "ABO-2830A", "product_quantity": 30}]},
            # ② アクティブ未出荷 → 差し引くべき
            "o2": {"order_status": "1", "order_status_name": "新規受付", "group_order_type": "0", "commit_date": "", "plg_raku2_order_date": "2026-12-14", "details": [{"product_code": "ABO-2830A", "product_quantity": 20}]},
            # ③ 76日超ゾンビ未出荷 → 隔離されるべき
            "o3": {"order_status": "1", "order_status_name": "新規受付", "group_order_type": "0", "commit_date": "", "plg_raku2_order_date": "2026-08-01", "details": [{"product_code": "ABO-2830A", "product_quantity": 999}]},
            # ④ 親まとめ伝票(group_order_type=1) → 重複ガードで除外
            "o4": {"order_status": "1", "order_status_name": "新規受付", "group_order_type": "1", "commit_date": "", "plg_raku2_order_date": "2026-12-15", "details": [{"product_code": "ABO-2830A", "product_quantity": 500}]},
        }
        # ⑤ キャンセル → 名称で除外（番号"3"でも名称が有効ステータスなら除外しない！）
        orders["o5"] = {"order_status": "3", "order_status_name": "キャンセル", "group_order_type": "0", "commit_date": "", "plg_raku2_order_date": "2026-12-15", "details": [{"product_code": "ABO-2830A", "product_quantity": 100}]}
        orders["o6"] = {"order_status": "3", "order_status_name": "発送準備中", "group_order_type": "0", "commit_date": "", "plg_raku2_order_date": "2026-12-15", "details": [{"product_code": "ABO-2830A", "product_quantity": 5}]}
        res = sanitize_b2b_orders_for_rt_stock(orders, anchor_dt=anc, now_dt=now)
        self.assertEqual(res["today_shipped_map"].get("ABO-2830A"), 30)
        self.assertEqual(res["unshipped_map"].get("ABO-2830A"), 25)  # o2(20) + o6(5)
        # 注文日が今日(2026-12-15)のもの＝当日(o1:30 + o6:5 = 35)、それ以外の残分＝未出荷(o2:20)
        self.assertEqual(res["today_ordered_map"].get("ABO-2830A"), 35)
        self.assertEqual(res["past_unshipped_map"].get("ABO-2830A"), 20)
        self.assertEqual(res["zombie_order_count"], 1)

    def test_freshness_grade_c_locks_immediate_ok_and_no_stale_fallback(self):
        now = datetime(2026, 12, 15, 15, 0)
        fresh_a = evaluate_four_source_freshness(
            aoyama_ts=datetime(2026, 12, 15, 8, 30),
            nagoya_ts=datetime(2026, 12, 15, 8, 30),
            b2b_updated_at=datetime(2026, 12, 15, 14, 30),
            kakuho_ts=datetime(2026, 12, 15, 8, 30),
            now_dt=now,
        )
        self.assertEqual(fresh_a["grade"], "A")
        self.assertFalse(fresh_a["lock_immediate_ok"])

        fresh_c = evaluate_four_source_freshness(
            aoyama_ts=datetime(2026, 12, 10, 8, 30),  # 5日前（古い）
            nagoya_ts=datetime(2026, 12, 15, 8, 30),
            b2b_updated_at=datetime(2026, 12, 15, 14, 30),
            now_dt=now,
        )
        self.assertEqual(fresh_c["grade"], "C")
        self.assertTrue(fresh_c["lock_immediate_ok"])

        logi = {"ABO-2830A": {"good_qty": 200, "avail_qty": 200, "aoyama_avail": 150, "nagoya_avail": 50, "uninspected_qty": 0, "incoming_qty": 0}}
        hacchu = {"MISSING-SKU": {"sheet_logi_stock": 999}}
        # 確信度Cなら在庫十分でも🟢即納OKを強制ロック！
        info_c = compute_pseudo_rt_sku_stock("ABO-2830A", req_qty=50, logi_inv_map=logi, freshness_info=fresh_c, now_dt=now)
        self.assertTrue(info_c["locked_by_freshness"])
        self.assertEqual(info_c["status_code"], "WARN_STALE")

        # ロジザード読込成功時は未掲載SKUを古い発注表(999)へフォールバックせず0扱い
        info_miss = compute_pseudo_rt_sku_stock("MISSING-SKU", req_qty=10, logi_inv_map=logi, hacchu_master_map=hacchu, logi_loaded=True, freshness_info=fresh_a, now_dt=now)
        self.assertEqual(info_miss["avail_qty"], 0)
        self.assertEqual(info_miss["status_code"], "SHORT")

    def test_fuzzy_stock_chat_routing_and_4_helpers(self):
        all_skus = ["ABO-2830A", "ABO-2830N", "ABO-08PK", "ABO-08BL", "ABO-2710A"]
        p1 = parse_sales_query(
            "2830 500個いける？",
            all_customers=["株式会社ナスコム"],
            all_skus=all_skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p1["intent"], "inventory")
        self.assertEqual(p1["req_qty"], 500)
        self.assertIn("ABO-2830A", p1["exact_skus"])

        p2 = parse_sales_query(
            "08PKある？",
            all_customers=["株式会社ナスコム"],
            all_skus=all_skus,
            all_staffs=["水原"],
            valid_ym=["2026年11月", "2026年12月"],
            latest_ym="2026年12月",
            fiscal_year=2026,
        )
        self.assertEqual(p2["intent"], "inventory")
        self.assertIn("ABO-08PK", p2["exact_skus"])

        self.assertEqual(find_same_series_skus("ABO-08PK", all_skus), ["ABO-08BL"])
        alts = find_instock_alternative_skus(
            "ABO-08PK",
            all_skus=all_skus,
            jan_title_dict={"ABO-08PK": "防犯ブザー ピンク", "ABO-08BL": "防犯ブザー ブルー"},
            logi_inv_map={"ABO-08BL": {"avail_qty": 80}},
        )
        self.assertEqual(alts[0]["sku"], "ABO-08BL")

        info_ok = compute_pseudo_rt_sku_stock(
            "ABO-2830A", req_qty=100,
            logi_inv_map={"ABO-2830A": {"good_qty": 200, "avail_qty": 200, "aoyama_avail": 150, "nagoya_avail": 50}},
            freshness_info={"grade": "A", "lock_immediate_ok": False},
        )
        reply, memo = build_stock_quick_reply_and_internal_memo(info_ok, customer_name="株式会社ナスコム", unit_price=1350, staff_name="水原")
        self.assertIn("即納可能", reply)
        self.assertIn("¥1,350", reply)
        self.assertNotIn("弥生", reply)
        self.assertIn("【在庫確保依頼】", memo)

        with tempfile.TemporaryDirectory() as td:
            lp = os.path.join(td, "rt_verify.json")
            record_and_verify_rt_stock_log(lp, anchor_date_str="2026/12/14", sku_predictions={"ABO-2830A": 100}, now_dt=datetime(2026, 12, 14, 17, 0))
            diff = record_and_verify_rt_stock_log(lp, anchor_date_str="2026/12/15", sku_predictions={"ABO-2830A": 80}, actual_logi_map={"ABO-2830A": {"avail_qty": 80}}, now_dt=datetime(2026, 12, 15, 8, 35))
            self.assertEqual(diff["anomaly_count"], 1)
            self.assertEqual(diff["top_anomalies"][0]["delta"], -20)

    def test_strict_sku_no_leak_ads001_and_abo2810_and_zero_avail(self):
        all_skus = [
            "ADS-001BK", "ADS-001WH", "ADS-0010", "ADS-003",
            "ABO-2810A", "ABO-2810N", "ABO-28100", "ABO-3500", "ABO-1906",
            "ABO-2830A", "ABO-28300", "ABO-12830", "ABO-08PK", "ABO-108PK",
        ]
        # 本番と同じく商品コード込みの正規化文字列を用意（ADS- / ABO- 誤爆の再現テスト）
        prod_norms = [f"{s.lower()} ダミー商品名" for s in all_skus]
        logi = {s: {"good_qty": 100, "avail_qty": 100, "has_avail_col": True, "aoyama_avail": 100, "nagoya_avail": 0} for s in all_skus}
        logi["ADS-003"] = {"good_qty": 0, "avail_qty": 0, "has_avail_col": True, "incoming_qty": 3000}

        # 1) ADS-001の在庫数 → ADS-001BK / ADS-001WH のみ（ADS-003, ADS-0010 は絶対混入しない！）
        p_ads = parse_sales_query(
            "ADS-001の在庫数",
            all_customers=[], all_skus=all_skus, all_staffs=[],
            valid_ym=["2026年12月"], latest_ym="2026年12月", fiscal_year=2026,
            product_name_norms=prod_norms,
        )
        self.assertEqual(p_ads["intent"], "inventory")
        self.assertEqual(p_ads["product_keywords"], [])
        res_ads = execute_inventory_query(
            p_ads["exact_skus"], p_ads["prefix_skus"], product_keywords=p_ads["product_keywords"],
            logi_inv_map=logi, yayoi_kakuho_map={}, hacchu_master_map={}, jan_title_dict={},
        )
        self.assertEqual(set(res_ads["df"]["商品コード"].tolist()), {"ADS-001BK", "ADS-001WH"})

        # 2) ABO-2810の在庫数 → ABO-2810A / ABO-2810N のみ（ABO-3500, ABO-1906, ABO-28100 は絶対混入しない！）
        p_abo = parse_sales_query(
            "ABO-2810の在庫数",
            all_customers=[], all_skus=all_skus, all_staffs=[],
            valid_ym=["2026年12月"], latest_ym="2026年12月", fiscal_year=2026,
            product_name_norms=prod_norms,
        )
        self.assertEqual(p_abo["intent"], "inventory")
        self.assertEqual(p_abo["product_keywords"], [])
        res_abo = execute_inventory_query(
            p_abo["exact_skus"], p_abo["prefix_skus"], product_keywords=p_abo["product_keywords"],
            logi_inv_map=logi, yayoi_kakuho_map={}, hacchu_master_map={}, jan_title_dict={},
        )
        self.assertEqual(set(res_abo["df"]["商品コード"].tolist()), {"ABO-2810A", "ABO-2810N"})

        # 3) うろ覚え「2830 500個いける？」→ ABO-2830A のみ（ABO-28300 / ABO-12830 は混入しない！）
        p_2830 = parse_sales_query(
            "2830 500個いける？",
            all_customers=[], all_skus=all_skus, all_staffs=[],
            valid_ym=["2026年12月"], latest_ym="2026年12月", fiscal_year=2026,
            product_name_norms=prod_norms,
        )
        self.assertEqual(p_2830["exact_skus"], ["ABO-2830A"])
        self.assertEqual(p_2830["product_keywords"], [])
        self.assertEqual(p_2830["req_qty"], 500)

        # 4) find_same_series_skus 境界チェック（ADS-0010 を混ぜない）
        self.assertEqual(find_same_series_skus("ADS-001BK", all_skus), ["ADS-001WH"])

        # 5) avail_qty == 0（全数引当済）が good_qty(100) へ誤フォールバックしないこと＆時刻付きB2B鮮度A判定
        now = datetime(2026, 12, 15, 15, 0)
        fresh_hms = evaluate_four_source_freshness(
            aoyama_ts="2026/12/15 08:30:00",
            nagoya_ts="2026/12/15 08:30:00",
            b2b_updated_at="2026/12/15 14:30:00",
            now_dt=now,
        )
        self.assertEqual(fresh_hms["grade"], "A")
        info_zero = compute_pseudo_rt_sku_stock(
            "ALL-ALLOC",
            req_qty=10,
            logi_inv_map={"ALL-ALLOC": {"good_qty": 100, "avail_qty": 0, "has_avail_col": True}},
            freshness_info=fresh_hms,
            now_dt=now,
        )
        self.assertEqual(info_zero["avail_qty"], 0)
        self.assertEqual(info_zero["rt_imm_free"], 0)
        self.assertEqual(info_zero["status_code"], "SHORT")

    def test_japanese_name_stock_aliases_cardboard_stocker_and_door_lever(self):
        all_skus = ["ADS-001BK", "ADS-001WH", "ADS-003", "AKS-101"]
        titles = {
            "ADS-001BK": "段ボールストッカー",
            "ADS-001WH": "段ボールストッカー",
            "ADS-003": "書いて消せるダンボールクリップ",
            "AKS-101": "簡単取付 ドアレバー",
        }
        prod_norms = [f"{sk.lower()} {nm.lower()}" for sk, nm in titles.items()]
        logi = {sk: {"good_qty": 100, "avail_qty": 100, "has_avail_col": True} for sk in all_skus}

        # 「ダンボールストッカーの在庫」→「段ボールストッカー」2品番のみヒット（ダンボールクリップは混ざらない！）
        p_ds = parse_sales_query(
            "ダンボールストッカーの在庫",
            all_customers=[], all_skus=all_skus, all_staffs=[],
            valid_ym=["2026年12月"], latest_ym="2026年12月", fiscal_year=2026,
            product_name_norms=prod_norms,
        )
        self.assertEqual(p_ds["intent"], "inventory")
        r_ds = execute_inventory_query(
            p_ds["exact_skus"], p_ds["prefix_skus"], product_keywords=p_ds["product_keywords"],
            logi_inv_map=logi, yayoi_kakuho_map={}, hacchu_master_map={}, jan_title_dict=titles,
        )
        self.assertEqual(set(r_ds["df"]["商品コード"].tolist()), {"ADS-001BK", "ADS-001WH"})

        # 「ドアノブレバーある？」→「簡単取付 ドアレバー」(AKS-101) がヒット！
        p_dl = parse_sales_query(
            "ドアノブレバーある？",
            all_customers=[], all_skus=all_skus, all_staffs=[],
            valid_ym=["2026年12月"], latest_ym="2026年12月", fiscal_year=2026,
            product_name_norms=prod_norms,
        )
        self.assertEqual(p_dl["intent"], "inventory")
        r_dl = execute_inventory_query(
            p_dl["exact_skus"], p_dl["prefix_skus"], product_keywords=p_dl["product_keywords"],
            logi_inv_map=logi, yayoi_kakuho_map={}, hacchu_master_map={}, jan_title_dict=titles,
        )
        self.assertEqual(set(r_dl["df"]["商品コード"].tolist()), {"AKS-101"})

    def test_regression_audit_fixes_customer_boundary_b2b_deduct_dates_and_no_alert_leak(self):
        # 1) 短い会社名（「株式会社ダン」「有限会社カー」）が「ダンボールストッカーの在庫数」に誤爆しないこと！
        all_skus = ["ADS-001BK", "ADS-001WH", "ADS-003"]
        titles = {"ADS-001BK": "段ボールストッカー", "ADS-001WH": "段ボールストッカー", "ADS-003": "書いて消せるダンボールクリップ"}
        prod_norms = [f"{sk.lower()} {nm.lower()}" for sk, nm in titles.items()]
        p_ds2 = parse_sales_query(
            "ダンボールストッカーの在庫数",
            all_customers=["株式会社ダン", "有限会社カー", "株式会社ボール"],
            all_skus=all_skus, all_staffs=[],
            valid_ym=["2026年12月"], latest_ym="2026年12月", fiscal_year=2026,
            product_name_norms=prod_norms,
        )
        self.assertEqual(p_ds2["customers"], [])
        self.assertEqual(p_ds2["intent"], "inventory")
        self.assertTrue(bool(p_ds2["product_keywords"]))

        # 2) 商品名指定で0件のとき、allow_alert_fallback=False なら絶対に全社アラート一覧を返さない！
        logi_alert = {"SHORT-01": {"good_qty": 0, "avail_qty": 0, "has_avail_col": True}}
        r_empty = execute_inventory_query(
            [], [], product_keywords=["存在しない商品"],
            logi_inv_map=logi_alert, yayoi_kakuho_map={"SHORT-01": 50},
            hacchu_master_map={}, jan_title_dict={"SHORT-01": "欠品テスト"},
            allow_alert_fallback=False,
        )
        self.assertTrue(r_empty["df"].empty)

        # 3) _clean_query_for_fuzzy が語中ひらがな（「はさみ」「まごの手」）を壊さないこと！
        self.assertEqual(_clean_query_for_fuzzy("はさみの在庫数"), "はさみ")
        self.assertEqual(_clean_query_for_fuzzy("まごの手の在庫数"), "まごの手")
        self.assertEqual(_clean_query_for_fuzzy("ダンボールストッカーの在庫数"), "ダンボールストッカー")

        # 4) 00:00:00 ゼロ埋め形式の当日出荷捕捉 ＆ ロジザード既引当と相殺せずスマレジ注文合計をそのまま控除（当日=注文日が今日 / 未出荷=それ以外）
        now_14 = datetime(2026, 12, 15, 14, 30)
        anc_0830 = datetime(2026, 12, 15, 8, 30)
        b2b_14 = sanitize_b2b_orders_for_rt_stock(
            {
                "o_ship00": {
                    "order_status": "5", "order_status_name": "出荷済", "group_order_type": "0",
                    "commit_date": "2026-12-15 00:00:00",  # 00:00:00 ゼロ埋め形式でも当日出荷として捕捉！
                    "plg_raku2_order_date": "2026-12-15 09:10:00",
                    "details": [{"product_code": "ADS-001BK", "product_quantity": 21}],
                },
                "o_past_unship": {
                    "order_status": "1", "order_status_name": "新規受付", "group_order_type": "0",
                    "commit_date": "",
                    "plg_raku2_order_date": "2026-12-14 16:00:00",
                    "details": [{"product_code": "ADS-001BK", "product_quantity": 4}],
                },
            },
            anchor_dt=anc_0830, now_dt=now_14,
        )
        self.assertEqual(b2b_14["today_shipped_map"].get("ADS-001BK"), 21)
        self.assertEqual(b2b_14["today_ordered_map"].get("ADS-001BK"), 21)
        self.assertEqual(b2b_14["past_unshipped_map"].get("ADS-001BK"), 4)
        info_direct = compute_pseudo_rt_sku_stock(
            "ADS-001BK", req_qty=50,
            logi_inv_map={"ADS-001BK": {"good_qty": 100, "avail_qty": 70, "has_avail_col": True}},
            b2b_rt_summary=b2b_14,
            freshness_info={"grade": "A", "lock_immediate_ok": False},
            now_dt=now_14,
        )
        self.assertEqual(info_direct["b2b_today_ordered"], 21)
        self.assertEqual(info_direct["b2b_past_unshipped"], 4)
        self.assertEqual(info_direct["b2b_order_total"], 25)
        self.assertEqual(info_direct["b2b_net_deduct"], 25)
        self.assertEqual(info_direct["rt_imm_free"], 45)  # 70 - 25 = 45

        # 5) 入荷予定日の年またぎ：明示年あり過去日(2026/01/15)は翌年化せず0、1月基準の年省略(12/20)は前年扱いで0
        self.assertEqual(resolve_valid_incoming_qty(0, 500, "2026/01/15", ref_dt=datetime(2026, 12, 15, 10, 0)), 0)
        self.assertEqual(resolve_valid_incoming_qty(0, 500, "12/20", ref_dt=datetime(2027, 1, 5, 10, 0)), 0)
        self.assertEqual(resolve_valid_incoming_qty(0, 500, "01/15", ref_dt=datetime(2026, 12, 15, 10, 0)), 500)

        # 6) 青山と名古屋で24時間超ズレがある場合は確信度Aにしない
        fresh_gap = evaluate_four_source_freshness(
            aoyama_ts="2026-12-13T23:30:00Z",  # JST 12/14 08:30 (25h超前)
            nagoya_ts="2026-12-15T00:00:00Z",  # JST 12/15 09:00
            b2b_updated_at="2026-12-15T05:00:00Z",
            now_dt=datetime(2026, 12, 15, 14, 30),
        )
        self.assertNotEqual(fresh_gap["grade"], "A")

        # 7) 代替品チップも b2b_rt_summary を控除して即答カードと一致すること
        alts_b2b = find_instock_alternative_skus(
            "ADS-001BK",
            all_skus=["ADS-001BK", "ADS-001WH"],
            jan_title_dict=titles,
            logi_inv_map={"ADS-001WH": {"good_qty": 50, "avail_qty": 50, "has_avail_col": True}},
            b2b_rt_summary={"today_shipped_map": {"ADS-001WH": 20}, "unshipped_map": {}},
        )
        self.assertEqual(alts_b2b[0]["free_qty"], 30)

        # 8) 答え合わせログが同日複数回の照会をマージ保持すること
        with tempfile.TemporaryDirectory() as td:
            lp = os.path.join(td, "rt_merge.json")
            record_and_verify_rt_stock_log(lp, anchor_date_str="2026/12/15", sku_predictions={"ADS-001BK": 100}, now_dt=datetime(2026, 12, 15, 10, 0))
            record_and_verify_rt_stock_log(lp, anchor_date_str="2026/12/15", sku_predictions={"ADS-001WH": 200}, now_dt=datetime(2026, 12, 15, 11, 0))
            import json
            with open(lp, "r", encoding="utf-8") as fp:
                saved = json.load(fp)
            self.assertEqual(saved["snapshots"]["2026-12-15"], {"ADS-001BK": 100, "ADS-001WH": 200})

    def test_safety_stock_and_yayoi_b2b_overlap_detection(self):
        # 1) 発注検討表の safety_stock が compute_pseudo_rt_sku_stock に反映されること
        info_sf = compute_pseudo_rt_sku_stock(
            "DMY-08PK",
            req_qty=100,
            logi_inv_map={"DMY-08PK": {"good_qty": 400, "avail_qty": 400, "has_avail_col": True, "uninspected_qty": 80}},
            hacchu_master_map={"DMY-08PK": {"safety_stock": 250}},
            freshness_info={"grade": "A", "lock_immediate_ok": False},
        )
        self.assertEqual(info_sf["safety_stock"], 250)
        self.assertEqual(info_sf["after_uninsp"], 480)

        # 2) 対策①：(正規化得意先名 × 商品コード) で弥生確保とスマレジ発送待ちのかぶりを検知（出荷済・キャンセル・親伝票・別品番は除外）
        yayoi_df = pd.DataFrame([
            {"商品コード": "DMY-08PK", "得意先名": "株式会社サンプル商事", "確保残数": 50},
            {"商品コード": "DMY-08PK", "得意先名": "テスト物産株式会社", "確保残数": 30},
            {"商品コード": "DMY-105", "得意先名": "株式会社サンプル商事", "確保残数": 40},
        ])
        now = datetime(2026, 12, 17, 11, 30)
        anc = datetime(2026, 12, 17, 9, 0)
        b2b_orders = {
            # 未出荷＆法人格表記ゆれ（サンプル商事(株)）→ かぶり検知 min(50, 35) = 35
            "o_unship": {
                "order_status_name": "発送準備中", "group_order_type": "0", "commit_date": "",
                "plg_raku2_order_date": "2026-12-17", "order_company_name": "サンプル商事(株)",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 35}],
            },
            # 出荷済 → 発送待ちではないためかぶり対象外
            "o_shipped": {
                "order_status_name": "出荷済", "group_order_type": "0", "commit_date": "2026-12-17",
                "plg_raku2_order_date": "2026-12-17", "order_company_name": "テスト物産株式会社",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 30}],
            },
            # キャンセル → 対象外
            "o_cancel": {
                "order_status_name": "キャンセル", "group_order_type": "0", "commit_date": "",
                "plg_raku2_order_date": "2026-12-17", "order_company_name": "テスト物産株式会社",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 30}],
            },
            # 親まとめ伝票 → 対象外
            "o_parent": {
                "order_status_name": "新規受付", "group_order_type": "1", "commit_date": "",
                "plg_raku2_order_date": "2026-12-17", "order_company_name": "株式会社サンプル商事",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 200}],
            },
        }
        b2b_rt = sanitize_b2b_orders_for_rt_stock(b2b_orders, anchor_dt=anc, now_dt=now)
        ov_qty, ov_list = detect_yayoi_b2b_overlaps(yayoi_df, "DMY-08PK", b2b_rt_summary=b2b_rt)
        self.assertEqual(ov_qty, 35)
        self.assertEqual(len(ov_list), 1)
        self.assertEqual(ov_list[0]["弥生確保"], 50)
        self.assertEqual(ov_list[0]["スマレジ発送待ち"], 35)
        self.assertEqual(ov_list[0]["かぶり疑い"], 35)

        # 直接 b2b_orders_map を渡した経路でも同じ結果になること
        ov_qty2, _ = detect_yayoi_b2b_overlaps(yayoi_df, "DMY-08PK", b2b_orders_map=b2b_orders, now_dt=now)
        self.assertEqual(ov_qty2, 35)

    def test_smaregi_kakuho_extract_guards_breakdown_and_duplicate_reservation(self):
        now = datetime(2026, 12, 22, 15, 0)
        orders_map = {
            # 1) 有効な在庫確保(ID=17)＋備考あり＋30日超の長期確保（長文ダミーフィールド混在でも取りこぼさない）
            "5001": {
                "serial_order_id": "5001",
                "order_company_name": "株式会社サンプル商事",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "",
                "plg_raku2_order_date": "2026-11-10 10:00:00",
                "hasso_date": "2026-12-10",
                "customer_charge": "水原",
                "note": "年末催事用・12月末出荷予定",
                "padding_blob": "X" * 6000,
                "details": [
                    {"product_code": "DMY-08PK", "product_name": "テストブザー", "product_quantity": 40},
                    {"product_code": "DMY-ZERO", "product_name": "数量ゼロ", "product_quantity": 0},
                    {"product_code": "DMY-NEG", "product_name": "負数", "product_quantity": -5},
                ],
            },
            # 2) 出荷済(commit_dateあり)は在庫確保ステータスが残っていても除外
            "5002": {
                "serial_order_id": "5002",
                "order_company_name": "テスト社B",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "2026-12-20",
                "plg_raku2_order_date": "2026-12-18",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 99}],
            },
            # 3) キャンセル名称を含むものは除外
            "5003": {
                "serial_order_id": "5003",
                "order_company_name": "テスト社C",
                "order_status": "17",
                "order_status_name": "在庫確保キャンセル",
                "group_order_type": "0",
                "commit_date": "",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 88}],
            },
            # 4) 親まとめ伝票(group_order_type=1)は除外
            "5004": {
                "serial_order_id": "5004",
                "order_company_name": "テスト社D",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "1",
                "commit_date": "",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 77}],
            },
        }
        self.assertTrue(is_smaregi_kakuho_order(orders_map["5001"]))
        self.assertFalse(is_smaregi_kakuho_order(orders_map["5002"]))
        self.assertFalse(is_smaregi_kakuho_order(orders_map["5003"]))
        self.assertFalse(is_smaregi_kakuho_order(orders_map["5004"]))

        rows_std = extract_smaregi_kakuho_rows(orders_map, style="standard", now_dt=now)
        self.assertEqual(len(rows_std), 1)
        self.assertEqual(rows_std[0]["商品コード"], "DMY-08PK")
        self.assertEqual(rows_std[0]["確保残数"], 40)
        self.assertEqual(rows_std[0]["担当者"], "水原")
        self.assertEqual(rows_std[0]["倉庫"], SMAREGI_KAKUHO_DEPT1_LABEL)
        self.assertIn("年末催事用", rows_std[0]["備考"])
        self.assertIn("⏰要確認", rows_std[0]["備考"])

        rows_proc = extract_smaregi_kakuho_rows(orders_map, style="procurement", now_dt=now)
        self.assertEqual(len(rows_proc), 1)
        self.assertEqual(rows_proc[0]["数量"], 40)
        self.assertEqual(rows_proc[0]["担当者名"], "水原")
        self.assertEqual(rows_proc[0]["倉庫名"], SMAREGI_KAKUHO_DEPT1_LABEL)

        # 弥生確保(50) ＋ スマレジ在庫確保(40) の内訳算出 ＆ 二重確保検知
        merged_df = pd.DataFrame([
            {"商品コード": "DMY-08PK", "得意先名": "サンプル商事(株)", "倉庫": "青山", "確保残数": 50, "受注日": "2026/12/15", "納入期日": ""},
            rows_std[0],
        ])
        brk = split_kakuho_breakdown_for_sku(merged_df, "DMY-08PK", total_kakuho_qty=90, now_dt=now)
        self.assertEqual(brk["yayoi_only_qty"], 50)
        self.assertEqual(brk["smaregi_qty"], 40)
        self.assertEqual(brk["smaregi_dept1_qty"], 40)
        self.assertEqual(brk["smaregi_dept2_qty"], 0)
        self.assertEqual(brk["stale_count"], 1)

        ov_kk, ov_kk_list = detect_yayoi_smaregi_kakuho_overlaps(merged_df, "DMY-08PK")
        self.assertEqual(ov_kk, 40)
        self.assertEqual(len(ov_kk_list), 1)
        self.assertEqual(ov_kk_list[0]["弥生確保"], 50)
        self.assertEqual(ov_kk_list[0]["スマレジ在庫確保"], 40)

        # 対策①(弥生確保 ⇄ スマレジ発送待ち)でスマレジ在庫確保行を「弥生確保」として誤カウントしないこと
        b2b_unship = {
            "u1": {
                "order_status": "1", "order_status_name": "新規受付", "group_order_type": "0",
                "commit_date": "", "plg_raku2_order_date": "2026-12-22",
                "order_company_name": "サンプル商事",
                "details": [{"product_code": "DMY-08PK", "product_quantity": 60}],
            }
        }
        ov_b2b, ov_b2b_list = detect_yayoi_b2b_overlaps(merged_df, "DMY-08PK", b2b_orders_map=b2b_unship, now_dt=now)
        self.assertEqual(ov_b2b, 50)  # 弥生50のみ対象（90にならない！）
        self.assertEqual(ov_b2b_list[0]["弥生確保"], 50)

    def test_smaregi_kakuho_dept1_dept2_routing_and_password_masking(self):
        now = datetime(2026, 12, 22, 17, 30)
        # 課判定単体チェック
        self.assertEqual(classify_kakuho_staff_dept("営業担当：水原"), "1課")
        self.assertEqual(classify_kakuho_staff_dept("小泉"), "1課")
        self.assertEqual(classify_kakuho_staff_dept("川村"), "2課")
        self.assertEqual(classify_kakuho_staff_dept("原"), "2課")
        self.assertEqual(classify_kakuho_staff_dept("原社長"), "2課")
        self.assertEqual(classify_kakuho_staff_dept(""), "")

        # パスワード行除外チェック
        safe_n = sanitize_kakuho_note("営業担当：水原\nグループ連番：3013\nパスワード：dummy_pw_999\n催事出荷分")
        self.assertNotIn("dummy_pw_999", safe_n)
        self.assertNotIn("パスワード", safe_n)
        self.assertIn("催事出荷分", safe_n)

        orders_map = {
            # 1) 顧客備考（赤枠）から1課抽出＋パスワード除外
            "6001": {
                "serial_order_id": "6001",
                "order_company_name": "ダミー庵心堂",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "",
                "plg_raku2_order_date": "2026-12-20 10:00:00",
                "customer_charge": "",
                "customer_note": "営業担当：水原\nグループ連番：3013\nパスワード：dummy_secret_xyz",
                "note": "年末展示会\nパスワード：dummy_secret_xyz",
                "details": [{"product_code": "DMY-04BL", "product_name": "ダミーカバー", "product_quantity": 10}],
            },
            # 2) 右側営業担当者フィールドから2課抽出
            "6002": {
                "serial_order_id": "6002",
                "order_company_name": "ダミー電器",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "",
                "plg_raku2_order_date": "2026-12-21 10:00:00",
                "sales_charge": "営業担当：川村",
                "details": [{"product_code": "DMY-04BL", "product_name": "ダミーカバー", "product_quantity": 25}],
            },
            # 3) ひとことメモ(note)から2課（原）抽出
            "6003": {
                "serial_order_id": "6003",
                "order_company_name": "ダミー商事",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "",
                "plg_raku2_order_date": "2026-12-21 12:00:00",
                "note": "営業担当：原 / 新規案件",
                "details": [{"product_code": "DMY-04BL", "product_name": "ダミーカバー", "product_quantity": 5}],
            },
            # 4) API項目が空でも弥生売上マスタ(cust_to_staff_map)から1課（松平）へ自動補完
            "6004": {
                "serial_order_id": "6004",
                "order_company_name": "テスト 商会",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "",
                "plg_raku2_order_date": "2026-12-22 09:00:00",
                "details": [{"product_code": "DMY-04BL", "product_name": "ダミーカバー", "product_quantity": 15}],
            },
            # 5) 担当未特定は従来ラベル（未分類）
            "6005": {
                "serial_order_id": "6005",
                "order_company_name": "未登録ゲスト社",
                "order_status": "17",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "commit_date": "",
                "plg_raku2_order_date": "2026-12-22 10:00:00",
                "details": [{"product_code": "DMY-04BL", "product_name": "ダミーカバー", "product_quantity": 3}],
            },
        }
        c2s = {"テスト商会": "松平"}
        rows = extract_smaregi_kakuho_rows(orders_map, style="standard", now_dt=now, cust_to_staff_map=c2s)
        by_no = {r["受注番号"]: r for r in rows}

        self.assertEqual(by_no["6001"]["担当者"], "水原")
        self.assertEqual(by_no["6001"]["倉庫"], SMAREGI_KAKUHO_DEPT1_LABEL)
        self.assertNotIn("dummy_secret_xyz", by_no["6001"]["備考"])
        self.assertNotIn("パスワード", by_no["6001"]["備考"])

        self.assertEqual(by_no["6002"]["担当者"], "川村")
        self.assertEqual(by_no["6002"]["倉庫"], SMAREGI_KAKUHO_DEPT2_LABEL)

        self.assertEqual(by_no["6003"]["担当者"], "原")
        self.assertEqual(by_no["6003"]["倉庫"], SMAREGI_KAKUHO_DEPT2_LABEL)

        self.assertEqual(by_no["6004"]["担当者"], "松平")
        self.assertEqual(by_no["6004"]["倉庫"], SMAREGI_KAKUHO_DEPT1_LABEL)

        self.assertEqual(by_no["6005"]["担当者"], "")
        self.assertEqual(by_no["6005"]["倉庫"], SMAREGI_KAKUHO_WAREHOUSE_LABEL)

        df_all = pd.DataFrame(rows)
        brk = split_kakuho_breakdown_for_sku(df_all, "DMY-04BL", total_kakuho_qty=58, now_dt=now)
        self.assertEqual(brk["smaregi_qty"], 58)
        self.assertEqual(brk["smaregi_dept1_qty"], 25)  # 10 + 15
        self.assertEqual(brk["smaregi_dept2_qty"], 30)  # 25 + 5
        self.assertEqual(brk["smaregi_other_qty"], 3)
        self.assertEqual(format_smaregi_dept_breakdown_text(brk, compact=True), "1課25・2課30・他3")
        self.assertEqual(format_smaregi_dept_breakdown_text(brk, compact=False), "1課：25個 ／ 2課：30個 ／ 未分類：3個")


if __name__ == "__main__":
    unittest.main()
