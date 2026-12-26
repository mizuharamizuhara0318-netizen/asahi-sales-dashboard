# -*- coding: utf-8 -*-
"""
tests/proposal_catalog_studio_proto.py (v2) のダミーデータ専用自動テスト。
実データ・認証情報は一切使用しない。
"""
import base64
import io
import unittest

from PIL import Image

from tests import proposal_catalog_studio_proto as studio


class TestProposalCatalogStudioProtoV2(unittest.TestCase):
    def setUp(self) -> None:
        self.data = studio.generate_dummy_studio_data()

    def test_jpeg_compression_reduces_size_and_outputs_b64(self) -> None:
        raw_png = studio.build_proposal_visual_png(self.data["proposals"][0], width=960, height=600)
        b64_str, jpg_len = studio.compress_image_to_jpeg_b64(raw_png, max_width=1200, quality=82)
        self.assertGreater(len(b64_str), 1000)
        self.assertLess(jpg_len, 250_000)

        # 透過PNG（RGBA）が黒塗りではなく白背景へ合成されることを確認
        rgba_img = Image.new("RGBA", (60, 60), (0, 0, 0, 0))
        buf = io.BytesIO()
        rgba_img.save(buf, format="PNG")
        b64_white, _ = studio.compress_image_to_jpeg_b64(buf.getvalue())
        decoded = Image.open(io.BytesIO(base64.b64decode(b64_white))).convert("RGB")
        r, g, b = decoded.getpixel((5, 5))
        self.assertGreater(r, 240)
        self.assertGreater(g, 240)
        self.assertGreater(b, 240)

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
        # v2.1 スライドCSS（scroll-snap / 100dvh / safe-area）＆ Outlook向け \r\n 確認
        self.assertIn("scroll-snap-type: x mandatory", html_doc)
        self.assertIn("100dvh", html_doc)
        self.assertIn("safe-area-inset-bottom", html_doc)
        self.assertIn('const NL = "\\r\\n";', html_doc)
        # 2MBセーフティ自動再圧縮（上限を小さく渡して軽量化発動を検証）
        _, smaller_bytes = studio.build_hybrid_catalog_html(
            customer_name="北関東コープ生活協同組合",
            buyer_name="商品部 バイヤー",
            sales_rep="営業 佐藤",
            catalog_title="春の新企画＆防災セットご提案",
            greeting="いつもお世話になっております。",
            clean_payload=payload,
            reply_email="sato@example.co.jp",
            size_limit_bytes=10_000,
        )
        self.assertLess(smaller_bytes, size_bytes)
        # 既存ポイント体系の検証＆HTMLへの社外秘混入ゼロ保証
        self.assertEqual(studio.get_proposal_points("ヒット商品化"), 50)
        self.assertEqual(studio.get_proposal_points("採用・商品化"), 25)
        self.assertEqual(studio.get_proposal_points("営業預かり"), 10)
        self.assertEqual(studio.get_proposal_points("起案中"), 1)
        self.assertNotIn("粗利40%超", html_doc)
        self.assertNotIn("既存金型流用で初期費用ゼロ", html_doc)
        self.assertNotIn("想定原価", html_doc)
        self.assertNotIn("社内メモ", html_doc)
        self.assertNotIn("ヒット商品化", html_doc)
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

    def test_flipbook_catalog_html_has_swipe_hearts_and_zero_leaks(self) -> None:
        payload = studio.build_clean_hybrid_catalog_payload(
            proposals=self.data["proposals"],
            selected_prop_ids=["PR-2501", "PR-2502"],
            prop_comments={"PR-2501": "春の特集におすすめです"},
            oem_sets=self.data["oem_sets"],
            selected_oem_ids=["OEM-A"],
            price_mode="retail_only",
            secret_specials=self.data["secret_specials"],
            selected_special_ids=["SPC-502"],
        )
        fb_html = studio.build_flipbook_catalog_html(
            customer_name="北関東コープ生活協同組合",
            buyer_name="商品部 バイヤー",
            sales_rep="営業 佐藤",
            catalog_title="春の新企画ご提案",
            greeting="いつもありがとうございます。",
            clean_payload=payload,
            reply_email="sato@example.co.jp",
        )
        self.assertIn("touchstart", fb_html)
        self.assertIn("toggleHeart", fb_html)
        self.assertIn("max-width: 1580px", fb_html)
        self.assertNotIn("PC見開き/スマホ両対応", fb_html)
        self.assertIn("PR-2501", fb_html)
        self.assertIn("OEM-A", fb_html)
        self.assertIn("SPC-502", fb_html)
        self.assertNotIn("粗利40%超", fb_html)
        self.assertNotIn("想定原価", fb_html)
        self.assertNotIn("社内メモ", fb_html)

        raw_xl_png = studio.build_dummy_raw_excel_sheet_png(self.data["proposals"][0], proposer="水原")
        self.assertTrue(raw_xl_png.startswith(b"\x89PNG\r\n\x1a\n"))
        self.assertGreater(len(raw_xl_png), 10_000)

    def test_excel_extractor_extracts_image_and_redacts_secrets(self) -> None:
        import openpyxl
        from openpyxl.drawing.image import Image as XLImage

        wb = openpyxl.Workbook()
        ws = wb.active
        ws["A1"] = "商品名"
        ws["B1"] = "停電時自動点灯 防災LEDセンサーライト"
        ws["A2"] = "参考上代"
        ws["B2"] = "1,980円"
        ws["A3"] = "想定原価"
        ws["B3"] = "420円（中国工場A見積）"
        ws["A4"] = "社内粗利率"
        ws["B4"] = "48%確保予定"
        ws["A5"] = "停電した瞬間にパッと自動点灯して足元を照らします"
        ws["A6"] = "・乾電池式でコンセント不要"
        ws["A7"] = "・生協シニア層にも使いやすい大型スイッチ"

        # ダミー商品写真（120x120）をExcelへ埋め込み
        pic = Image.new("RGB", (120, 120), (30, 120, 90))
        pic_buf = io.BytesIO()
        pic.save(pic_buf, format="PNG")
        pic_buf.seek(0)
        ws.add_image(XLImage(pic_buf), "D2")

        xl_buf = io.BytesIO()
        wb.save(xl_buf)

        item, redacted = studio.extract_proposal_from_excel_bytes(
            "202612_商品提案_防災ライト.xlsx", xl_buf.getvalue(), proposer="水原", seq_no=99
        )
        self.assertEqual(item["提案者"], "水原")
        self.assertIn("防災LEDセンサーライト", item["企画名"])
        self.assertEqual(item["想定上代"], 1980)
        self.assertIsNotNone(item["カスタム画像bytes"])
        self.assertGreaterEqual(len(redacted), 2)
        # 社外向けテキストに原価・工場名・粗利が1文字も混入しないこと
        external_blob = f"{item['企画名']} {item['キャッチ']} {item['特長']}"
        self.assertNotIn("中国工場", external_blob)
        self.assertNotIn("420円", external_blob)
        self.assertNotIn("粗利", external_blob)
        # そのままビジュアルPNG化できること
        out_png = studio.build_proposal_visual_png(item, width=640, height=400)
        self.assertTrue(out_png.startswith(b"\x89PNG\r\n\x1a\n"))


if __name__ == "__main__":
    unittest.main()
