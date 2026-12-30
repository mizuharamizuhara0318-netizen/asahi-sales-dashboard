# -*- coding: utf-8 -*-
"""
独立試作アプリ3本の自動テスト：
  1. tests/partner_bcp_portal_proto.py（代理店名義3択カタログ・1分BCP診断＆稟議書・正面帯モック＆A5同梱カード）
  2. tests/inventory_rescue_profit_proto.py（滞留現金化・欠品損失・ゾンビ特値・サイレント離脱）
  3. tests/quick_counter_calendar_proto.py（電話口3秒即答NFKC検索・確保数量集計・期限超過検知）
"""
from __future__ import annotations

import io
import unittest

from PIL import Image

from tests.partner_bcp_portal_proto import (
    build_partner_catalog_payload,
    calc_bcp_diagnosis,
    render_a5_insert_card_png,
    render_bcp_report_html,
    render_front_obi_mock_png,
    render_partner_catalog_html,
    render_partner_flyer_png,
)
from tests.inventory_rescue_profit_proto import (
    build_dummy_silent_churns,
    build_dummy_stagnant_items,
    build_dummy_stockout_risks,
    build_dummy_zombie_prices,
    calc_churn_delay_ratio,
    calc_stagnant_set_rescue,
    calc_stockout_opportunity_loss,
    evaluate_zombie_price,
    render_guerrilla_flyer_png,
    render_stockout_alt_html,
)
from tests.quick_counter_calendar_proto import (
    build_dummy_quick_catalog,
    build_dummy_reservations,
    build_hold_nudge_message,
    calc_reserved_qty_by_sku,
    find_expired_holds,
    search_quick_catalog,
)


class TestThreeStandaloneProtos(unittest.TestCase):
    # --- アプリ①：パートナー＆法人BCP提案ポータル ---
    def test_app1_partner_catalog_three_price_modes_and_clean_html_png(self) -> None:
        skus = ["ADL-006", "ABO-3410", "KBO-3530", "ADH-100"]
        p_hid = build_partner_catalog_payload("〇〇商事", "山田", "03-0000", "〇〇生協", "防災ご提案", "hidden", skus)
        p_msrp = build_partner_catalog_payload("〇〇商事", "山田", "03-0000", "〇〇生協", "防災ご提案", "msrp", skus)
        p_cust = build_partner_catalog_payload("〇〇商事", "山田", "03-0000", "〇〇生協", "防災ご提案", "custom", skus, {"ADL-006": 2480})

        self.assertEqual(p_hid["cards"][0]["price_text"], "")
        self.assertIn("参考上代", p_msrp["cards"][0]["price_text"])
        self.assertIn("¥2,480", p_cust["cards"][0]["price_text"])
        for cd in p_cust["cards"]:
            self.assertTrue({"cost", "wholesale", "margin", "stock"}.isdisjoint(cd.keys()))

        html_out = render_partner_catalog_html(p_cust)
        self.assertIn("〇〇商事", html_out)
        self.assertLess(len(html_out.encode("utf-8")), 600_000)
        for forbidden in ("原価", "仕入先", "粗利率"):
            self.assertNotIn(forbidden, html_out)

        flyer = render_partner_flyer_png(p_cust)
        with Image.open(io.BytesIO(flyer)) as im:
            self.assertEqual(im.format, "PNG")
            self.assertEqual(im.width, 1200)

    def test_app1_bcp_diagnosis_and_obi_and_a5_insert_card(self) -> None:
        diag = calc_bcp_diagnosis("〇〇株式会社", 80, 40, 3, "デスク周り・オフィス常設", 5000)
        self.assertEqual(diag["req_toilet_uses"], 80 * 3 * 5)
        self.assertEqual(diag["female_count"], 32)
        self.assertIn("稟議書", diag["ringi_text"])
        bcp_html = render_bcp_report_html(diag)
        self.assertIn("1,200回", bcp_html)

        obi = render_front_obi_mock_png("〇〇株式会社", "オフィス防災7点", "社員を守る", "総務部 03-1111")
        with Image.open(io.BytesIO(obi)) as im:
            self.assertEqual((im.width, im.height), (960, 640))

        a5 = render_a5_insert_card_png("〇〇株式会社", "オフィス防災7点", "総務部 03-1111", ["KBO-3530", "ADL-006", "ABO-3410"])
        with Image.open(io.BytesIO(a5)) as im:
            self.assertEqual((im.width, im.height), (1050, 1485))

    # --- アプリ②：在庫レスキュー＆利益防衛コックピット ---
    def test_app2_rescue_stockout_zombie_and_silent_churn(self) -> None:
        stag = build_dummy_stagnant_items()[0]
        rc = calc_stagnant_set_rescue(stag, 1, 1450)
        self.assertEqual(rc["sets_needed"], stag["free_stock"])
        self.assertEqual(rc["cash_recovered"], stag["free_stock"] * 1450)
        self.assertGreater(rc["gross_profit"], 0)

        risk = build_dummy_stockout_risks()[0]
        loss = calc_stockout_opportunity_loss(risk)
        self.assertGreater(loss["gap_days"], 0)
        self.assertGreater(loss["lost_margin"], 0)
        alt_html = render_stockout_alt_html(risk, "〇〇様", "水原")
        self.assertNotIn("原価", alt_html)
        self.assertNotIn("粗利", alt_html)

        z = build_dummy_zombie_prices()[0]
        ev = evaluate_zombie_price(z)
        self.assertLess(ev["cur_margin_pct"], ev["old_margin_pct"])
        self.assertGreater(ev["opt1_case_margin"], ev["cur_margin_pct"])
        self.assertGreater(ev["opt3_bundle_margin"], ev["cur_margin_pct"])

        ch = build_dummy_silent_churns()[0]
        self.assertGreater(calc_churn_delay_ratio(ch), 1.6)
        png = render_guerrilla_flyer_png(ch["customer"], "補充のご案内", "即納確保OK", [{"sku": ch["sku"], "name": ch["name"], "badge": "即納"}], "高橋")
        with Image.open(io.BytesIO(png)) as im:
            self.assertEqual(im.width, 1200)

    # --- アプリ③：3秒即答＆確保商品・発送カレンダー ---
    def test_app3_quick_search_reserved_totals_and_expired_holds(self) -> None:
        cat = build_dummy_quick_catalog()
        # 全角品番でも1秒ヒット（NFKC正規化）
        hits = search_quick_catalog(cat, "ＡＢＯ－３４１０")
        self.assertEqual(len(hits), 1)
        self.assertEqual(hits[0]["sku"], "ABO-3410")

        rsvs = build_dummy_reservations()
        by_sku = calc_reserved_qty_by_sku(rsvs)
        # ABO-3410 は RSV-001(480) + RSV-004(480) = 960、出荷完了の ABO-094 は含まれない
        self.assertEqual(by_sku.get("ABO-3410"), 960)
        self.assertNotIn("ABO-094", by_sku)

        expired = find_expired_holds(rsvs)
        self.assertTrue(any(e["res_id"] == "RSV-003" for e in expired))
        msg = build_hold_nudge_message(expired[0])
        self.assertIn("確保商品の期限確認", msg)


if __name__ == "__main__":
    unittest.main()
