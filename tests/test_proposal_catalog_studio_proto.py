# -*- coding: utf-8 -*-
"""
tests/proposal_catalog_studio_proto.py (v2) のダミーデータ専用自動テスト。
実データ・認証情報は一切使用しない。
"""
import unittest

from tests import proposal_catalog_studio_proto as studio


class TestProposalCatalogStudioProtoV2(unittest.TestCase):
    def setUp(self) -> None:
        self.data = studio.generate_dummy_studio_data()

    def test_jpeg_compression_reduces_size_and_outputs_b64(self) -> None:
        raw_png = studio.build_proposal_visual_png(self.data["proposals"][0], width=960, height=600)
        b64_str, jpg_len = studio.compress_image_to_jpeg_b64(raw_png, max_width=1200, quality=82)
        self.assertGreater(len(b64_str), 1000)
        self.assertLess(jpg_len, 250_000)

    def test_clean_3chapter_payload_physically_strips_internal_fields(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502"],
            prop_comments={"PR-2501": "春の特集向けです"},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A"],
            price_mode="with_wholesale",
            customer_rate=0.96,
            secret_specials=self.data["secret_specials"],
            selected_special_ids=["SPC-502"],
        )
        self.assertEqual(len(payload["proposals"]), 2)
        self.assertEqual(len(payload["oem_sets"]), 1)
        self.assertEqual(len(payload["specials"]), 1)

        forbidden_keys = {
            "想定原価", "原価", "社内メモ", "推しポイント", "提案者", "進捗",
            "部署", "動き", "ピックアップ回数", "包材工賃送料", "構成品",
        }
        for p in payload["proposals"]:
            self.assertTrue(forbidden_keys.isdisjoint(set(p.keys())))
        for o in payload["oem_sets"]:
            self.assertTrue(forbidden_keys.isdisjoint(set(o.keys())))
        for sp in payload["specials"]:
            self.assertTrue(forbidden_keys.isdisjoint(set(sp.keys())))

    def test_interactive_3chapter_html_has_mailto_js_and_zero_leaks(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502"],
            prop_comments={"PR-2501": "一押し企画です"},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A"],
            price_mode="retail_only",
            customer_rate=0.96,
            secret_specials=self.data["secret_specials"],
            selected_special_ids=["SPC-502"],
        )
        html_doc, size_bytes = studio.build_hybrid_catalog_html(
            customer_name="北関東コープ生活協同組合",
            buyer_name="商品部 バイヤー",
            sales_rep="営業 佐藤",
            catalog_title="春の新企画＆防災セットご提案",
            greeting="いつもお世話になっております。",
            clean_payload=payload,
            reply_email="sato@example.co.jp",
        )
        self.assertIn("CHAPTER 01", html_doc)
        self.assertIn("CHAPTER 02", html_doc)
        self.assertIn("CHAPTER 03", html_doc)
        self.assertIn("data:image/jpeg;base64,", html_doc)
        self.assertIn("mailto:", html_doc)
        self.assertIn("updateReplyBar()", html_doc)
        self.assertIn("sato@example.co.jp", html_doc)
        # 社内本音・原価・粗利が1文字も混入しないことを保証
        self.assertNotIn("粗利40%超", html_doc)
        self.assertNotIn("既存金型流用で初期費用ゼロ", html_doc)
        self.assertNotIn("想定原価", html_doc)
        self.assertNotIn("社内メモ", html_doc)
        self.assertLess(size_bytes, 1_500_000)

    def test_customer_match_sent_history_and_15sec_pitch(self) -> None:
        cust_name = "北関東コープ生活協同組合"
        cust_info = self.data["customers"][cust_name]

        score, reason = studio.compute_customer_match(self.data["proposals"][0], cust_info)
        self.assertGreater(score, 80)
        self.assertIn("類似社ヒット", reason)

        # かぶり防止マップ確認＆新規送付記録
        sent_before = studio.get_last_sent_date_map(self.data["sent_history"], cust_name)
        self.assertEqual(sent_before.get("PR-2505"), "12/10")

        before_pick = self.data["proposals"][0]["ピックアップ回数"]
        cnt = studio.record_catalog_sent(
            self.data["sent_history"], self.data["proposals"], cust_name, ["PR-2501"], "2026-12-26"
        )
        self.assertEqual(cnt, 1)
        self.assertEqual(self.data["proposals"][0]["ピックアップ回数"], before_pick + 1)
        sent_after = studio.get_last_sent_date_map(self.data["sent_history"], cust_name)
        self.assertEqual(sent_after.get("PR-2501"), "12/26")

        # 15秒ピッチ生成
        pitch = studio.build_15sec_pitch(self.data["proposals"][0], cust_name, cust_info)
        self.assertIn("切り出し", pitch)
        self.assertIn("北関東コープ生活協同組合", pitch)
        self.assertNotIn("粗利", pitch)

    def test_digest_png_and_email_draft(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502"],
            prop_comments={},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A"],
            price_mode="retail_only",
            secret_specials=self.data["secret_specials"],
            selected_special_ids=["SPC-502"],
        )
        png_bytes = studio.build_digest_summary_png("北関東コープ生活協同組合", "春のご提案", payload)
        self.assertTrue(png_bytes.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(png_bytes), 10_000)

        subj, body = studio.build_sales_email_draft(
            "北関東コープ生活協同組合", "商品部 バイヤー", "営業 佐藤", "春のご提案", "よろしくお願いします。", payload
        )
        self.assertIn("全4案", subj)
        self.assertIn("SPC-502", body)
        self.assertNotIn("粗利", body)


if __name__ == "__main__":
    unittest.main()
