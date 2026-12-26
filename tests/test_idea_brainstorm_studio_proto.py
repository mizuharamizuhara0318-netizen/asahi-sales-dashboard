# -*- coding: utf-8 -*-
"""
新商品ブレスト・アイデア工房（ダミー試作）の自動テスト。
実データ・認証情報には一切アクセスしない。
"""
from __future__ import annotations

import io
import unittest

from PIL import Image

from tests.idea_brainstorm_studio_proto import (
    BUZZ_SAMPLES,
    PAST_PROPOSALS,
    apply_brainstorm_feedback,
    build_idea_proposal_sheet_png,
    generate_gacha_ideas,
    remix_past_proposal,
    translate_buzz_product,
)


class TestIdeaBrainstormStudioProto(unittest.TestCase):
    def test_generate_gacha_ideas_returns_three_distinct(self) -> None:
        ideas = generate_gacha_ideas("car", "led", target_channel="生協")
        self.assertEqual(len(ideas), 3)
        titles = {i["title"] for i in ideas}
        self.assertEqual(len(titles), 3)
        for item in ideas:
            self.assertGreater(item["msrp"], 500)
            self.assertGreater(item["target_cost"], 100)
            self.assertLess(item["target_cost"], item["msrp"])
            self.assertTrue(item["features"])
            self.assertTrue(item["channels"])

    def test_translate_buzz_product_three_channels_and_pain_fixes(self) -> None:
        sample = BUZZ_SAMPLES["Amazon：電動ダンボールカッター（¥3,980）"]
        ideas = translate_buzz_product(
            url=sample["url"],
            title=sample["title"],
            desc=sample["desc"],
            orig_price=sample["orig_price"],
        )
        self.assertEqual(len(ideas), 3)
        # 元価格より買いやすい上代へ圧縮されていること
        for item in ideas:
            self.assertLess(item["msrp"], sample["orig_price"])
            self.assertEqual(item.get("ref_url"), sample["url"])
        # 生協・量販・ECの3軸が出ていること
        all_channels = [ch for i in ideas for ch in i["channels"]]
        self.assertIn("生協", all_channels)
        self.assertIn("量販", all_channels)
        self.assertIn("Amazon・EC", all_channels)
        # レビュー不満（重い・充電・高齢者）が特長へ反映されていること
        joined_features = " ".join(" ".join(i["features"]) for i in ideas)
        self.assertTrue("軽量" in joined_features or "シニア" in joined_features)

    def test_remix_past_proposal_returns_three_directions(self) -> None:
        past = PAST_PROPOSALS[0]
        ideas = remix_past_proposal(past)
        self.assertEqual(len(ideas), 3)
        for item in ideas:
            self.assertIn(past["title"], item["title"])
            self.assertGreater(item["msrp"], 500)

    def test_apply_brainstorm_feedback_updates_draft_realtime(self) -> None:
        base = generate_gacha_ideas("blackout", "led", "生協")[0]

        # 1) 価格指定
        d1, r1 = apply_brainstorm_feedback(base, "上代を1,500円以下に抑えたい")
        self.assertEqual(d1["msrp"], 1500)
        self.assertEqual(d1["target_cost"], 400)
        self.assertIn("1,500", r1)

        # 2) 乾電池＋マグネット＋くすみカラー
        d2, r2 = apply_brainstorm_feedback(d1, "乾電池式にして、玄関にマグネットで貼れるくすみカラーにしたい")
        self.assertIn("マグネット", d2["title"])
        self.assertIn("Amazon・EC", d2["channels"])
        self.assertLessEqual(len(d2["features"]), 4)
        self.assertIn("乾電池", r2)

        # 3) 生協シニア寄せ
        d3, r3 = apply_brainstorm_feedback(d2, "生協の高齢者向けに文字を大きくして")
        self.assertIn("生協", d3["channels"])
        self.assertIn("シニア", d3["target"])
        self.assertIn("生協", r3)

        # 4) 自由入力
        d4, r4 = apply_brainstorm_feedback(d3, "防水ポーチもセットにしたら売れそう")
        self.assertTrue(any("防水ポーチ" in f for f in d4["features"]))
        self.assertIn("防水ポーチ", r4)

    def test_build_idea_proposal_sheet_png_valid_image(self) -> None:
        draft = generate_gacha_ideas("pet", "fold", "生協")[0]
        png_bytes = build_idea_proposal_sheet_png(draft, proposer="水原")
        self.assertGreater(len(png_bytes), 10_000)
        with Image.open(io.BytesIO(png_bytes)) as im:
            self.assertEqual(im.format, "PNG")
            self.assertEqual(im.size, (960, 600))


if __name__ == "__main__":
    unittest.main()
