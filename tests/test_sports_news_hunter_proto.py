# -*- coding: utf-8 -*-
"""
tests/sports_news_hunter_proto.py のダミーデータ専用自動テスト。
実データ・認証情報は一切使用しない。
"""
import unittest

from tests import sports_news_hunter_proto as proto


class TestSportsNewsHunterProto(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.data = proto.generate_dummy_dataset()

    def test_health_diagnosis_detects_hidden_fatigue(self) -> None:
        df = proto.diagnose_product_health(self.data["sales"], self.data["products"])
        self.assertFalse(df.empty)
        tired = df[df["診断"].str.contains("隠れ疲労")]
        self.assertGreaterEqual(len(tired), 1)
        self.assertIn("DUM-101BK", tired["商品コード"].tolist())

    def test_doppelganger_finds_similar_and_gaps(self) -> None:
        sim_df, gap_df = proto.find_doppelganger_customers(
            self.data["sales"], "東海コープ共同購入センター", top_n=3
        )
        self.assertEqual(len(sim_df), 3)
        self.assertGreater(float(sim_df.iloc[0]["類似度(%)"]), 75.0)
        self.assertFalse(gap_df.empty)
        self.assertIn("DUM-301BE", gap_df["商品コード"].tolist())

    def test_obsession_products_detected(self) -> None:
        obs_df = proto.detect_obsession_products(self.data["sales"], min_share=0.55)
        self.assertGreaterEqual(len(obs_df), 2)
        self.assertTrue((obs_df["占有率(%)"] >= 55.0).all())

    def test_sleeping_inventory_and_reverse_match(self) -> None:
        sleeping_df, matches = proto.detect_sleeping_inventory_matches(
            self.data["sales"], self.data["products"], idle_days_threshold=90
        )
        self.assertGreaterEqual(len(sleeping_df), 3)
        first_sku = sleeping_df.iloc[0]["商品コード"]
        self.assertIn(first_sku, matches)
        self.assertGreaterEqual(len(matches[first_sku]), 1)

    def test_60day_weather_forecast(self) -> None:
        w_df = proto.forecast_60day_weather(self.data["sales"], self.data["products"], current_month=12)
        self.assertFalse(w_df.empty)
        self.assertIn("天気予報", w_df.columns)

    def test_revival_lenses_reorder_scores(self) -> None:
        coop_df = proto.score_revival_proposals(self.data["proposals"], lens="coop")
        ec_df = proto.score_revival_proposals(self.data["proposals"], lens="ec")
        self.assertEqual(len(coop_df), len(self.data["proposals"]))
        self.assertNotEqual(coop_df.iloc[0]["企画ID"], ec_df.iloc[0]["企画ID"])

    def test_stress_test_simulation(self) -> None:
        res = proto.simulate_stress_test(
            self.data["sales"],
            stopped_customers=["北関東コープ生活協同組合"],
            stopped_skus=[],
        )
        self.assertGreater(res["lost_sales"], 0)
        self.assertGreater(res["lost_profit"], 0)
        self.assertGreater(res["needed_new_deals"], 0)

    def test_secret_catalog_physically_excludes_internal_fields(self) -> None:
        clean = proto.build_secret_catalog_items(
            self.data["proposals"], ["PR-2024-018", "PR-2025-004"]
        )
        self.assertEqual(len(clean), 2)
        forbidden_keys = {"想定原価", "目標下代", "想定粗利率(%)", "採用先メモ", "改善メモ", "採用社数"}
        for item in clean:
            self.assertTrue(forbidden_keys.isdisjoint(set(item.keys())))
            joined = " ".join(str(v) for v in item.values())
            self.assertNotIn("原価", joined)
            self.assertNotIn("粗利", joined)

    def test_png_generators_return_valid_png(self) -> None:
        news_png = proto.build_newspaper_png(
            issue_date_str="2026年12月26日",
            headline_title="テスト見出し",
            headline_sub="テスト本文",
            obsession_text="偏愛スクープ",
            daibutsu_text="倉庫大仏",
            revival_text="再審イチオシ",
            mvp_text="いぶし銀MVP",
            weather_lines=["☀️ 快晴 テスト商品"],
        )
        self.assertTrue(news_png.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(news_png), 5000)

        flyer_png = proto.build_special_flyer_png(
            customer_name="テスト生協",
            sku="DUM-501PK",
            prod_name="テスト商品",
            ref_retail_price=2200,
            special_price=640,
            stock_qty=500,
            note="在庫限りのご案内",
        )
        self.assertTrue(flyer_png.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(flyer_png), 5000)

    def test_customer_catalog_html_digest_and_email_clean(self) -> None:
        # 3つの価格表示モードを検証
        items_retail = proto.build_secret_catalog_items(
            self.data["proposals"], ["PR-2024-018", "PR-2025-004"], price_mode="retail_only"
        )
        items_wh = proto.build_secret_catalog_items(
            self.data["proposals"], ["PR-2024-018"], price_mode="with_wholesale"
        )
        items_hide = proto.build_secret_catalog_items(
            self.data["proposals"], ["PR-2024-018"], price_mode="hide_price"
        )
        self.assertIn("想定上代", items_retail[0])
        self.assertNotIn("ご提案下代", items_retail[0])
        self.assertIn("ご提案下代", items_wh[0])
        self.assertNotIn("想定上代", items_hide[0])
        self.assertNotIn("想定原価", items_wh[0])

        # HTMLデジタルカタログ（Base64 PNG埋め込み＋原価・粗利・社内メモゼロ）
        html_out = proto.build_customer_catalog_html(
            customer_name="北関東コープ生活協同組合",
            buyer_name="商品部 バイヤー",
            sales_rep="営業 佐藤",
            catalog_title="春の新企画ご提案",
            greeting="いつもお世話になっております。",
            clean_items=items_retail,
        )
        self.assertIn("data:image/png;base64,", html_out)
        self.assertIn("北関東コープ生活協同組合", html_out)
        self.assertNotIn("想定原価", html_out)
        self.assertNotIn("粗利", html_out)
        self.assertNotIn("さくら防災ソリューション", html_out)

        # まとめカタログPNG
        digest_png = proto.build_catalog_digest_png(
            customer_name="北関東コープ生活協同組合",
            catalog_title="春の新企画ご提案",
            clean_items=items_retail,
        )
        self.assertTrue(digest_png.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(digest_png), 10000)

        # メール件名＆本文
        subj, body = proto.build_proposal_email_text(
            customer_name="北関東コープ生活協同組合",
            buyer_name="商品部 バイヤー",
            sales_rep="営業 佐藤",
            catalog_title="春の新企画ご提案",
            greeting="いつもお世話になっております。",
            clean_items=items_retail,
        )
        self.assertIn("全2企画", subj)
        self.assertIn("PR-2024-018", body)
        self.assertNotIn("原価", body)
        self.assertNotIn("粗利", body)


if __name__ == "__main__":
    unittest.main()
