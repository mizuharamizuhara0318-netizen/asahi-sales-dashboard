# -*- coding: utf-8 -*-
"""
views/b2b_realtime_view.py のダミーデータ単体テスト（Step 3-9）
※実データCSV/Parquet・認証情報・外部API通信は一切使用しない
"""
import unittest

import pandas as pd

from views.b2b_realtime_view import (
    _extract_token_dict,
    _slim_b2b_order,
    _get_b2b_ssl_context,
    _is_b2b_cloud_env,
    _build_b2b_lookback_windows,
    build_b2b_tables_pure,
    compute_b2b_kpi_and_alerts_pure,
    build_b2b_prod_ranking_pure,
)


class TestB2BRealtimeView(unittest.TestCase):
    def test_extract_token_dict(self):
        self.assertEqual(_extract_token_dict({"access_token": "  tok123  ", "expires_in": 3600})["access_token"], "tok123")
        self.assertEqual(_extract_token_dict({"data": {"access_token": "nested_tok"}})["access_token"], "nested_tok")
        self.assertEqual(_extract_token_dict({"access_token": "   "}), {})
        self.assertEqual(_extract_token_dict(None), {})
        self.assertEqual(_extract_token_dict("bad"), {})

    def test_slim_b2b_order(self):
        raw = {
            "serial_order_id": "1001",
            "order_company_name": "テスト商事",
            "order_date": "2026-12-10 10:00:00",
            "unused_heavy_field": "x" * 100,
            "details": [
                {
                    "order_product_code": "SKU-A",
                    "product_name": "ライトA",
                    "product_quantity": 5,
                    "product_price": 1000,
                    "plg_raku2_stock_price": 400,
                },
                "invalid_detail_ignored",
            ],
        }
        slim = _slim_b2b_order(raw)
        self.assertEqual(slim["serial_order_id"], "1001")
        self.assertEqual(slim["plg_raku2_order_date"], "2026-12-10 10:00:00")
        self.assertNotIn("unused_heavy_field", slim)
        self.assertEqual(len(slim["details"]), 1)
        self.assertEqual(slim["details"][0]["product_code"], "SKU-A")
        self.assertEqual(slim["details"][0]["product_price_notax"], 1000)
        self.assertEqual(_slim_b2b_order("not-dict"), {})

    def test_build_b2b_tables_pure_and_kpi_alerts_and_ranking(self):
        orders = [
            # 1) 出荷済（API原価あり）
            {
                "serial_order_id": "2001",
                "order_company_name": "A商事",
                "order_status_name": "発送済み",
                "commit_date": "2026-12-08",
                "plg_raku2_order_date": "2026-12-05 09:30",
                "customer_charge": "水原",
                "discount": 0,
                "details": [
                    {"product_code": "SKU-1", "product_name": "高粗利品", "product_jan_cd": "4900000000001", "product_quantity": 10, "product_price_notax": 1000, "plg_raku2_stock_price": 400},
                ],
            },
            # 2) 未出荷・本日受注（マスタ原価フォールバック・低粗利20%・担当者マップ補完）
            {
                "serial_order_id": "2002",
                "order_company_name": "B工業",
                "order_status_name": "新規受付",
                "commit_date": "0000-00-00",
                "plg_raku2_order_date": "2026-12-10 11:00",
                "customer_charge": "",
                "discount": 0,
                "details": [
                    {"product_code": "SKU-2", "product_name": "低粗利品", "product_jan_cd": "4900000000002", "product_quantity": 8, "product_price_notax": 500, "plg_raku2_stock_price": 0},
                ],
            },
            # 3) キャンセル（除外される）
            {
                "serial_order_id": "2003",
                "order_company_name": "C社",
                "order_status_name": "キャンセル",
                "plg_raku2_order_date": "2026-12-10 12:00",
                "details": [],
            },
            # 4) 明細0件（subtotal - tax ＆ discount 反映）
            {
                "serial_order_id": "2004",
                "order_company_name": "D社",
                "order_status_name": "新規受付",
                "plg_raku2_order_date": "2026/12/10 13:00",
                "subtotal": 11000,
                "tax": 1000,
                "discount": -500,
                "details": [],
            },
        ]
        hdr_df, det_df = build_b2b_tables_pure(
            orders,
            d_from="2026-12-01",
            d_to="2026-12-31",
            basis_mode="🚚 出荷日基準（＋未出荷は受注日）",
            cost_master_dict={"SKU-2": 400},
            cust_to_staff_map={"B工業": "小泉"},
        )
        # キャンセル除外で3伝票、明細は2行
        self.assertEqual(len(hdr_df), 3)
        self.assertEqual(len(det_df), 2)

        r_b = hdr_df[hdr_df["受注ID"] == 2002].iloc[0]
        self.assertEqual(r_b["担当者"], "小泉")
        self.assertEqual(int(r_b["商品代金(税別)"]), 4000)
        self.assertEqual(int(r_b["原価合計"]), 3200)
        self.assertAlmostEqual(float(r_b["粗利率_数値"]), 20.0, places=1)

        r_d = hdr_df[hdr_df["受注ID"] == 2004].iloc[0]
        self.assertEqual(int(r_d["商品代金(税別)"]), 10000)
        self.assertEqual(int(r_d["粗利額"]), 9500)

        # KPI ＆ アラート（SKU-2: 良品在庫5 - 弥生確保2 = フリー3 < 未出荷受注8 -> 在庫不足アラート）
        kpi = compute_b2b_kpi_and_alerts_pure(
            hdr_df, det_df,
            today_str="2026-12-10",
            today_slash="2026/12/10",
            logi_inv_map={"SKU-2": {"good_qty": 5}},
            yayoi_kakuho_map={"SKU-2": 2},
        )
        self.assertEqual(kpi["today_cnt"], 2)  # 2002 (2026-12-10) + 2004 (2026/12/10)
        self.assertEqual(kpi["shipped_amt"], 10000)
        self.assertEqual(kpi["unshipped_amt"], 14000)
        self.assertEqual(kpi["low_mgn_cnt"], 1)  # SKU-2 (20%)
        self.assertEqual(kpi["stock_alert_cnt"], 1)  # SKU-2 (after_qty = -5)
        self.assertEqual(kpi["total_alert_cnt"], 2)

        # 売れた商品ランキング
        rank_df = build_b2b_prod_ranking_pure(det_df, is_asc=False)
        self.assertEqual(len(rank_df), 2)
        self.assertEqual(rank_df.iloc[0]["商品コード"], "SKU-1")
        self.assertEqual(int(rank_df.iloc[0]["金額(税別)"]), 10000)
        self.assertEqual(rank_df.iloc[0]["粗利率"], "60.0%")
        self.assertTrue(build_b2b_prod_ranking_pure(pd.DataFrame()).empty)

    def test_ssl_context_lookback_windows_and_decimal_price(self):
        import ssl
        ctx = _get_b2b_ssl_context()
        self.assertIsInstance(ctx, ssl.SSLContext)

        wins_fast = _build_b2b_lookback_windows("2026-12-01", deep_180=False)
        self.assertEqual(len(wins_fast), 4)
        self.assertEqual(wins_fast[0][0], "2026-11-16")
        self.assertEqual(wins_fast[-1][0], "2026-09-17")

        wins_deep = _build_b2b_lookback_windows("2026-12-01", deep_180=True)
        self.assertEqual(len(wins_deep), 7)
        self.assertEqual(wins_deep[0][0], "2026-11-16")
        self.assertEqual(wins_deep[0][1], "2026-11-30")
        # 180日前まで連続カバーしていること
        self.assertEqual(wins_deep[-1][0], "2026-06-04")

        # product_price_notax が None のとき product_price へフォールバック & 小数単価の丸め
        od = {
            "serial_order_id": "3001",
            "order_company_name": "テスト社",
            "order_status_name": "発送済み",
            "commit_date": "2026-12-04",
            "plg_raku2_order_date": "2026-08-10 10:00",
            "details": [
                {"product_code": "SKU-DEC", "product_name": "小数単価品", "product_quantity": 100, "product_price_notax": None, "product_price": 123.5, "plg_raku2_stock_price": 50},
            ],
        }
        slim = _slim_b2b_order(od)
        self.assertEqual(slim["details"][0]["product_price_notax"], 123.5)
        hdr, det = build_b2b_tables_pure([slim], "2026-12-01", "2026-12-31", "🚚 出荷日基準（＋未出荷は受注日）", {}, {})
        self.assertEqual(len(hdr), 1)
        self.assertEqual(int(hdr.iloc[0]["商品代金(税別)"]), 12350)
        self.assertEqual(int(det.iloc[0]["金額(税別)"]), 12350)

    def test_is_b2b_cloud_env(self):
        self.assertFalse(_is_b2b_cloud_env("", os_name="nt"))
        self.assertTrue(_is_b2b_cloud_env("/nonexistent/share/path", os_name="posix"))
        self.assertTrue(_is_b2b_cloud_env("", os_name="posix"))

    def test_slim_b2b_order_keeps_note_and_tables_exclude_kakuho_17(self):
        raw = {
            "serial_order_id": "4001",
            "order_company_name": "テスト確保社",
            "order_status": "17",
            "order_status_name": "在庫確保",
            "group_order_type": "0",
            "plg_raku2_order_date": "2026-12-22 10:00:00",
            "shop_memo": "年明け出荷分メモ" * 50,
            "details": [{"product_code": "SKU-KK", "product_name": "確保品", "product_quantity": 20, "product_price_notax": 500}],
        }
        slim = _slim_b2b_order(raw)
        self.assertIn("年明け出荷分メモ", slim["note"])
        self.assertLessEqual(len(slim["note"]), 300)

        # 在庫確保(17)と親まとめ伝票(group_order_type=1)は通常売上・未出荷残・在庫不足アラートから除外されること
        parent_od = {
            "serial_order_id": "4002",
            "order_company_name": "親伝票社",
            "order_status": "1",
            "order_status_name": "新規受付",
            "group_order_type": "1",
            "plg_raku2_order_date": "2026-12-22 10:30:00",
            "details": [{"product_code": "SKU-KK", "product_name": "確保品", "product_quantity": 50, "product_price_notax": 500}],
        }
        normal_od = {
            "serial_order_id": "4003",
            "order_company_name": "通常社",
            "order_status": "1",
            "order_status_name": "新規受付",
            "group_order_type": "0",
            "plg_raku2_order_date": "2026-12-22 11:00:00",
            "details": [{"product_code": "SKU-KK", "product_name": "確保品", "product_quantity": 5, "product_price_notax": 500}],
        }
        hdr_df, det_df = build_b2b_tables_pure(
            [slim, parent_od, normal_od],
            d_from="2026-12-01",
            d_to="2026-12-31",
            basis_mode="🚚 出荷日基準（＋未出荷は受注日）",
            cost_master_dict={},
            cust_to_staff_map={},
        )
        self.assertEqual(len(hdr_df), 1)
        self.assertEqual(int(hdr_df.iloc[0]["受注ID"]), 4003)
        # 在庫30 - 確保済20 = フリー10 >= 通常未出荷5 → 二重引きされず在庫不足アラート0件！
        kpi = compute_b2b_kpi_and_alerts_pure(
            hdr_df, det_df,
            today_str="2026-12-22",
            today_slash="2026/12/22",
            logi_inv_map={"SKU-KK": {"good_qty": 30}},
            yayoi_kakuho_map={"SKU-KK": 20},
        )
        self.assertEqual(kpi["stock_alert_cnt"], 0)


if __name__ == "__main__":
    unittest.main()
