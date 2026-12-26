# -*- coding: utf-8 -*-
"""
スマホ版メインダッシュボード（外出営業ポケット）ダミーモック 自動テスト（100%ダミーデータ専用）
- 実データ・認証情報は一切参照しません。
"""
import io
import os
import sys
import unittest

from PIL import Image
from streamlit.testing.v1 import AppTest

TESTS_DIR = os.path.dirname(os.path.abspath(__file__))
if TESTS_DIR not in sys.path:
    sys.path.insert(0, TESTS_DIR)

import mobile_sales_pocket_mock as m


class TestMobileSalesPocketMock(unittest.TestCase):
    def test_sanitize_client_price_blocks_99999_and_zero(self):
        self.assertEqual(m.sanitize_client_price(99999), (0, False))
        self.assertEqual(m.sanitize_client_price(90000), (0, False))
        self.assertEqual(m.sanitize_client_price(0), (0, False))
        self.assertEqual(m.sanitize_client_price(-100), (0, False))
        self.assertEqual(m.format_client_price_text(99999), "別途お見積")
        self.assertEqual(m.sanitize_client_price(800), (800, True))
        self.assertEqual(m.format_client_price_text(800), "¥800")

    def test_spotlight_search_returns_both_company_and_products(self):
        comps, prods = m.search_spotlight("防災")
        self.assertTrue(any(c["id"] == "COMP-C" for c in comps))
        self.assertTrue(len(prods) >= 2)
        self.assertLessEqual(len(comps), 3)
        self.assertLessEqual(len(prods), 5)

        # エイリアス（カナ・コード）でも会社検索ヒット
        comps_alias, _ = m.search_spotlight("1001")
        self.assertEqual([c["id"] for c in comps_alias], ["COMP-A"])

    def test_past_estimate_price_change_guard(self):
        co = m.COMPANY_MAP["COMP-A"]
        est = m.DUMMY_COMPANY_BRIEF["COMP-A"]["past_estimates"][0]
        latest_items, warns = m.inspect_past_estimate_changes(est, co)
        self.assertEqual(len(latest_items), 3)
        self.assertEqual(len(warns), 2)
        self.assertTrue(any("旧 ¥560 → 新 ¥620" in w for w in warns))

    def test_quote_png_generation_single_and_multi(self):
        co = m.COMPANY_MAP["COMP-A"]
        r1, _ = m.build_client_row(m.PRODUCT_MAP["DMY-LT02"], 150, co)
        r2, _ = m.build_client_row(m.PRODUCT_MAP["DMY-HY01"], 100, co)
        b_single = m.generate_quote_png_bytes(co["name"], [r1])
        b_multi = m.generate_quote_png_bytes(co["name"], [r1, r2])
        im1 = Image.open(io.BytesIO(b_single))
        im2 = Image.open(io.BytesIO(b_multi))
        self.assertEqual(im1.size[0], 1000)
        self.assertEqual(im2.size[0], 1000)
        self.assertGreater(im2.size[1], im1.size[1])

    def test_apptest_all_4_tabs_and_client_mode_lock(self):
        mock_path = os.path.join(TESTS_DIR, "mobile_sales_pocket_mock.py")
        at = AppTest.from_file(mock_path, default_timeout=25).run()
        self.assertFalse(at.exception, msg=f"Tab1 exception: {at.exception}")

        # Spotlight検索
        at.session_state["pocket_spotlight_text"] = "防災"
        at.run()
        self.assertFalse(at.exception, msg=f"Spotlight exception: {at.exception}")

        # タブ2（客先）
        at.session_state["pocket_spotlight_text"] = ""
        at.session_state["pocket_active_tab"] = "brief"
        at.run()
        self.assertFalse(at.exception, msg=f"Tab2 exception: {at.exception}")

        # タブ3（売上：自分 & 全社）
        at.session_state["pocket_active_tab"] = "sales"
        at.run()
        self.assertFalse(at.exception, msg=f"Tab3 self exception: {at.exception}")
        at.session_state["pocket_sales_scope"] = "all"
        at.run()
        self.assertFalse(at.exception, msg=f"Tab3 all exception: {at.exception}")

        # タブ4（カタログ）
        at.session_state["pocket_active_tab"] = "catalog"
        at.run()
        self.assertFalse(at.exception, msg=f"Tab4 exception: {at.exception}")

        # お客様モードON時は売上タブから自動退避＆ロック
        at.session_state["pocket_active_tab"] = "sales"
        at.session_state["pocket_client_mode"] = True
        at.run()
        self.assertFalse(at.exception, msg=f"Client mode exception: {at.exception}")
        self.assertEqual(at.session_state["pocket_active_tab"], "catalog")


if __name__ == "__main__":
    unittest.main()
