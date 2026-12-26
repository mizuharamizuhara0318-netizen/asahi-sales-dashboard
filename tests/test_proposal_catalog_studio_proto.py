# -*- coding: utf-8 -*-
"""
tests/proposal_catalog_studio_proto.py のダミーデータ専用自動テスト。
実データ・認証情報は一切使用しない。
"""
import unittest

from tests import proposal_catalog_studio_proto as studio


class TestProposalCatalogStudioProto(unittest.TestCase):
    def setUp(self) -> None:
        self.data = studio.generate_dummy_studio_data()

    def test_jpeg_compression_reduces_size_and_outputs_b64(self) -> None:
        raw_png = studio.build_proposal_visual_png(self.data["proposals"][0], width=960, height=600)
        b64_str, jpg_len = studio.compress_image_to_jpeg_b64(raw_png, max_width=1200, quality=82)
        self.assertGreater(len(b64_str), 1000)
        self.assertGreater(jpg_len, 1000)
        self.assertLess(jpg_len, 250_000)  # 1枚あたり軽量JPEG（250KB未満）

    def test_clean_hybrid_payload_blocks_internal_fields(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502"],
            prop_comments={"PR-2501": "春の特集向け"},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A", "OEM-B"],
            price_mode="with_wholesale",
            customer_rate=0.95,
        )
        self.assertEqual(len(payload["proposals"]), 2)
        self.assertEqual(len(payload["oem_sets"]), 2)

        forbidden_keys = {"想定原価", "社内メモ", "部署", "動き", "ピックアップ回数", "包材工賃送料", "構成品"}
        for p in payload["proposals"]:
            self.assertTrue(forbidden_keys.isdisjoint(set(p.keys())))
            self.assertIn("ご提案下代", p)
        for o in payload["oem_sets"]:
            self.assertTrue(forbidden_keys.isdisjoint(set(o.keys())))
            self.assertIn("一式ご提案下代", o)

    def test_hybrid_html_catalog_uses_jpeg_and_has_zero_internal_leaks(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502", "PR-2504"],
            prop_comments={"PR-2501": "一押し企画です"},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A"],
            price_mode="retail_only",
            customer_rate=0.96,
        )
        html_doc, size_bytes = studio.build_hybrid_catalog_html(
            customer_name="北関東コープ生活協同組合",
            buyer_name="商品部 バイヤー",
            sales_rep="営業 佐藤",
            catalog_title="春の新企画＆防災セットご提案",
            greeting="いつもお世話になっております。",
            clean_payload=payload,
        )
        self.assertIn("CHAPTER 01", html_doc)
        self.assertIn("CHAPTER 02", html_doc)
        self.assertIn("data:image/jpeg;base64,", html_doc)
        self.assertNotIn("社内メモ", html_doc)
        self.assertNotIn("想定原価", html_doc)
        self.assertNotIn("粗利", html_doc)
        self.assertNotIn("法人1社でテスト好調", html_doc)
        self.assertLess(size_bytes, 1_500_000)  # 3企画+OEM入りでも1.5MB未満の超軽量

    def test_digest_png_and_email_and_pickup_increment(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502"],
            prop_comments={},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A"],
            price_mode="retail_only",
        )
        png_bytes = studio.build_digest_summary_png("北関東コープ生活協同組合", "春のご提案", payload)
        self.assertTrue(png_bytes.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(png_bytes), 10_000)

        subj, body = studio.build_sales_email_draft(
            "北関東コープ生活協同組合", "商品部 バイヤー", "営業 佐藤", "春のご提案", "よろしくお願いいたします。", payload
        )
        self.assertIn("全3案", subj)
        self.assertIn("PR-2501", body)
        self.assertIn("OEM-A", body)
        self.assertNotIn("原価", body)

        before = self.data["proposals"][0]["ピックアップ回数"]
        cnt = studio.increment_pickup_counts(self.data["proposals"], ["PR-2501"], "2026-12-26")
        self.assertEqual(cnt, 1)
        self.assertEqual(self.data["proposals"][0]["ピックアップ回数"], before + 1)
        self.assertEqual(self.data["proposals"][0]["最終提案日"], "2026-12-26")


if __name__ == "__main__":
    unittest.main()
