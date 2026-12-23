# -*- coding: utf-8 -*-
"""
views/inventory_alert_view.py のダミーデータ単体テスト（Step 3-11）
※実データCSV/Parquet・認証情報は一切読み取らない
"""
from datetime import date
import unittest

import pandas as pd

from views.inventory_alert_view import (
    INV_ALERT_COLS,
    MOBILE_INV_COLS,
    build_inventory_code_to_name_map,
    build_inventory_alert_df,
    filter_and_sort_inventory_df,
    select_inventory_display_df,
    build_sku_kakuho_detail_df,
)


class TestInventoryAlertView(unittest.TestCase):
    def test_build_inventory_code_to_name_map(self):
        df = pd.DataFrame([
            {"商品コード": "SKU-1", "商品名": "売上側名"},
            {"商品コード": "SKU-2", "商品名": "そのまま残る"},
        ])
        m = build_inventory_code_to_name_map(df, {"SKU-1": "JAN正規名", "SKU-2": "nan", "SKU-3": "新規名"})
        self.assertEqual(m["SKU-1"], "JAN正規名")
        self.assertEqual(m["SKU-2"], "そのまま残る")
        self.assertEqual(m["SKU-3"], "新規名")

    def test_build_inventory_alert_df_five_statuses_and_empty(self):
        df = pd.DataFrame([
            {"商品コード": "SKU-REORDER", "商品名": "要発注品", "日付_dt": pd.Timestamp("2026-12-01"), "数量": 90},
        ])
        logi = {
            "SKU-SHORT": {"good_qty": 10, "uninspected_qty": 0, "reserved_logi": 20, "incoming_qty": 0, "wh_set": {"名古屋", "青山"}, "name": "不足品"},
            "SKU-REORDER": {"good_qty": 50, "uninspected_qty": 10, "reserved_logi": 5, "incoming_qty": 20, "wh_set": {"青山"}, "name": "要発注品"},
            "SKU-WAIT": {"good_qty": 10, "uninspected_qty": 0, "reserved_logi": 0, "incoming_qty": 50, "wh_set": {"青山"}, "name": "入荷待ち品"},
            "SKU-OK": {"good_qty": 200, "uninspected_qty": 0, "reserved_logi": 10, "incoming_qty": 0, "wh_set": {"名古屋"}, "name": "適正品"},
            "SKU-DISC": {"good_qty": 0, "uninspected_qty": 0, "reserved_logi": 0, "incoming_qty": 0, "wh_set": {"青山"}, "name": "処分品"},
        }
        yayoi = {
            "SKU-SHORT": 30,
            "SKU-REORDER": 10,
            "SKU-WAIT": 25,
            "SKU-OK": 10,
            "SKU-DISC": 10,
        }
        hacchu = {
            "SKU-REORDER": {"order_point": 100, "sheet_incoming": 15, "incoming_date": "12/20", "decision": "追加発注済"},
            "SKU-WAIT": {"order_point": 10},
            "SKU-OK": {"order_point": 50, "term77_qty": 365},
            "SKU-DISC": {"discontinued": "処分品"},
            "SKU-SHEETONLY": {"sheet_logi_stock": 40, "sheet_logi_res": 5, "sheet_incoming": 10, "center": "青山", "order_point": 20, "category": "シートのみ品"},
        }

        inv_df, all_skus = build_inventory_alert_df(
            df, date(2026, 12, 10), {}, logi, yayoi, hacchu
        )
        self.assertEqual(len(inv_df), 6)
        self.assertIn("SKU-SHEETONLY", all_skus)

        by_sku = inv_df.set_index("商品コード")
        self.assertEqual(by_sku.loc["SKU-SHORT", "判定"], "🚨 確保割れ(不足)")
        self.assertEqual(by_sku.loc["SKU-SHORT", "倉庫"], "名古屋/青山")
        self.assertEqual(int(by_sku.loc["SKU-SHORT", "有効フリー在庫"]), -20)
        self.assertEqual(int(by_sku.loc["SKU-SHORT", "確保ズレ"]), -10)

        self.assertEqual(by_sku.loc["SKU-REORDER", "判定"], "🚨 要発注検討")
        self.assertEqual(int(by_sku.loc["SKU-REORDER", "有効フリー在庫"]), 70)  # (50+10+20)-10
        self.assertEqual(int(by_sku.loc["SKU-REORDER", "発注検討差"]), -30)
        self.assertEqual(int(by_sku.loc["SKU-REORDER", "直近30日出荷"]), 90)
        self.assertEqual(by_sku.loc["SKU-REORDER", "在庫日数目安"], "70日分")

        self.assertEqual(by_sku.loc["SKU-WAIT", "判定"], "⏳ 入荷・検品待ち")
        self.assertEqual(by_sku.loc["SKU-OK", "判定"], "✅ 適正")
        self.assertEqual(by_sku.loc["SKU-OK", "在庫日数目安"], "190日分")
        self.assertEqual(by_sku.loc["SKU-DISC", "判定"], "⏹️ 処分品")
        self.assertEqual(int(by_sku.loc["SKU-SHEETONLY", "有効フリー在庫"]), 50)

        # 全空でも17列の空DFを安全返却
        empty_df, _ = build_inventory_alert_df(pd.DataFrame(), date(2026, 12, 10), {}, {}, {}, {})
        self.assertTrue(empty_df.empty)
        self.assertEqual(list(empty_df.columns), INV_ALERT_COLS)

    def test_filter_sort_display_and_kakuho_detail(self):
        inv_df = pd.DataFrame([
            {"判定": "🚨 確保割れ(不足)", "倉庫": "名古屋/青山", "商品コード": "A-1", "商品名": "ライトA", "良品在庫": 5, "未検品": 0, "入荷予定": 0, "弥生確保数": 20, "ロジ確保分": 15, "確保ズレ": -5, "有効フリー在庫": -15, "発注点(5ヶ月)": 10, "発注検討差": -25, "直近30日出荷": 10, "在庫日数目安": "0日分", "入荷予定日": "", "決定事項": ""},
            {"判定": "✅ 適正", "倉庫": "名古屋", "商品コード": "B-2", "商品名": "電池B", "良品在庫": 100, "未検品": 0, "入荷予定": 0, "弥生確保数": 0, "ロジ確保分": 0, "確保ズレ": 0, "有効フリー在庫": 100, "発注点(5ヶ月)": 20, "発注検討差": 80, "直近30日出荷": 5, "在庫日数目安": "500日分", "入荷予定日": "", "決定事項": ""},
        ])
        f_alert = filter_and_sort_inventory_df(inv_df, filter_mode="🚨 要発注・確保割れのみ", sel_wh="青山", kw_inv="a-1")
        self.assertEqual(len(f_alert), 1)
        self.assertEqual(int(f_alert.iloc[0]["番号"]), 1)
        self.assertEqual(f_alert.iloc[0]["商品コード"], "A-1")

        f_all = filter_and_sort_inventory_df(inv_df)
        mob = select_inventory_display_df(f_all, inv_limit=1, is_mobile_view=True)
        self.assertEqual(len(mob), 1)
        self.assertEqual(list(mob.columns), MOBILE_INV_COLS)

        kk_df = pd.DataFrame([
            {"商品コード": "A-1", "受注日": "2026/12/01", "受注番号": "100", "得意先名": "X社", "担当者": "水原", "倉庫": "青山", "確保残数": 5, "納入期日": "12/15", "備考": ""},
            {"商品コード": "A-1", "受注日": "2026/12/09", "受注番号": "200", "得意先名": "Y社", "担当者": "小泉", "倉庫": "青山", "確保残数": 10, "納入期日": "12/20", "備考": "急ぎ"},
        ])
        det = build_sku_kakuho_detail_df(kk_df, "A-1")
        self.assertEqual(len(det), 2)
        self.assertEqual(det.iloc[0]["受注番号"], "200")
        self.assertTrue(build_sku_kakuho_detail_df(kk_df, "NO-MATCH").empty)

        # 特殊記号（括弧・+など）やスペース区切りAND検索でも正規表現エラーにならず安全に絞り込めること
        inv_sym = pd.DataFrame([
            {"判定": "✅ 適正", "倉庫": "青山", "商品コード": "A-1", "商品名": "ライト(白)+予備", "良品在庫": 10, "未検品": 0, "入荷予定": 0, "弥生確保数": 0, "ロジ確保分": 0, "確保ズレ": 0, "有効フリー在庫": 10, "発注点(5ヶ月)": 5, "発注検討差": 5, "直近30日出荷": 1, "在庫日数目安": "30日分", "入荷予定日": "", "決定事項": ""},
        ])
        f_sym = filter_and_sort_inventory_df(inv_sym, kw_inv="(白)+ 予備")
        self.assertEqual(len(f_sym), 1)


if __name__ == "__main__":
    unittest.main()
