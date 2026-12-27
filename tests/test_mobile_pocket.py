# -*- coding: utf-8 -*-
"""
スマホ版「外出営業ポケット（?mobile=2）」自動テスト（100%ダミーデータ専用）
- 実データCSV/Parquet・認証情報には一切アクセスしない。
"""
from datetime import datetime
import unittest

import pandas as pd

from core.mobile_pocket_builder import (
    build_mobile_brief_jsons,
    build_mobile_reply_texts,
    calc_mobile_stock_status,
    extract_color_family_map,
    format_client_price_text,
    generate_mobile_quote_png_bytes,
    is_brief_json_stale,
    sanitize_client_price,
)


class TestMobilePocketBuilder(unittest.TestCase):
    def test_sanitize_99999_and_zero_price_guard(self):
        self.assertEqual(sanitize_client_price(99999), (0, False))
        self.assertEqual(sanitize_client_price(90000), (0, False))
        self.assertEqual(sanitize_client_price(0), (0, False))
        self.assertEqual(sanitize_client_price(-100), (0, False))
        self.assertEqual(sanitize_client_price(580), (580, True))
        self.assertEqual(format_client_price_text(99999), "別途お見積")
        self.assertEqual(format_client_price_text(580), "¥580")

    def test_color_family_extraction(self):
        fams = extract_color_family_map(["ABO-08PK", "ABO-08BL", "ABO-08YE", "ABO-3500", "ABO-3500W", "SOLO-01"])
        self.assertEqual(set(fams["ABO-08PK"]), {"ABO-08PK", "ABO-08BL", "ABO-08YE"})
        self.assertEqual(set(fams["ABO-3500"]), {"ABO-3500", "ABO-3500W"})
        self.assertNotIn("SOLO-01", fams)

    def test_build_mobile_brief_jsons_and_month_start_empty_guard(self):
        now = datetime(2026, 12, 15, 9, 0, 0)
        # 月初0件（空DF）ガード
        c0, s0 = build_mobile_brief_jsons(pd.DataFrame(), now_dt=now)
        self.assertTrue(c0["is_month_start_empty"])
        self.assertTrue(s0["is_month_start_empty"])
        self.assertEqual(s0["company_total"]["sales"], 0)

        # ダミー売上DFでの集計・休眠品・未導入品・自社拠点除外検証
        df = pd.DataFrame([
            {"伝票日付": "2026-12-10", "得意先名": "ダミー商事", "担当者名": "水原", "商品コード": "DMY-01", "商品名": "LEDライト", "売上金額": 200000, "粗利額": 70000},
            {"伝票日付": "2026-08-05", "得意先名": "ダミー商事", "担当者名": "水原", "商品コード": "DMY-02", "商品名": "簡易トイレ", "売上金額": 100000, "粗利額": 40000},
            {"伝票日付": "2025-12-10", "得意先名": "ダミー商事", "担当者名": "水原", "商品コード": "DMY-01", "商品名": "LEDライト", "売上金額": 400000, "粗利額": 120000},
            {"伝票日付": "2026-12-12", "得意先名": "モック物産", "担当者名": "小泉", "商品コード": "DMY-03", "商品名": "エアマット", "売上金額": 300000, "粗利額": 90000},
            {"伝票日付": "2026-12-12", "得意先名": "スマイルキッズ株式会社", "担当者名": "水原", "商品コード": "DMY-01", "商品名": "LEDライト", "売上金額": 999999, "粗利額": 0},
        ])
        c_j, s_j = build_mobile_brief_jsons(df, now_dt=now)
        self.assertFalse(c_j["is_month_start_empty"])
        self.assertNotIn("スマイルキッズ株式会社", c_j["customers"])
        self.assertEqual(s_j["company_total"]["sales"], 500000)
        cb_d = c_j["customers"]["ダミー商事"]
        self.assertEqual(cb_d["month_sales"], 200000)
        self.assertEqual(cb_d["yoy_pct"], 50.0)
        self.assertTrue(any(x["sku"] == "DMY-02" for x in cb_d["stopped_items"]))
        self.assertTrue(any(x["sku"] == "DMY-03" for x in cb_d["unadopted_items"]))
        self.assertTrue(any(x["name"] == "ダミー商事" for x in s_j["down_customers"]))
        self.assertFalse(is_brief_json_stale(s_j["generated_at"], now_dt=now))

    def test_retina_quote_png_and_reply_texts(self):
        st_ok = calc_mobile_stock_status(free_now=250, req_qty=100)
        self.assertEqual(st_ok["level"], "ok")
        rows = [
            {"sku": "DMY-01", "jan": "4900000000001", "name": "高輝度LEDライト", "qty": 100, "unit_price": 680, "msrp": 1200, "level": "ok", "badge": st_ok["badge"], "client_eta": st_ok["client_eta"], "free_now": 250},
            {"sku": "DMY-99", "jan": "", "name": "未登録テスト品", "qty": 50, "unit_price": 99999, "msrp": 0, "level": "short", "badge": "🔴 在庫不足", "client_eta": "納期相談", "free_now": 0},
        ]
        png = generate_mobile_quote_png_bytes("ダミー商事株式会社", rows)
        self.assertTrue(png.startswith(b"\x89PNG"))
        self.assertGreater(len(png), 5000)

        cli_txt, int_txt = build_mobile_reply_texts("ダミー商事株式会社", "水原", rows)
        self.assertIn("別途お見積", cli_txt)
        self.assertNotIn("99,999", cli_txt)
        self.assertNotIn("原価", cli_txt)
        self.assertIn("在庫確保依頼", int_txt)


if __name__ == "__main__":
    unittest.main()
