# -*- coding: utf-8 -*-
"""views/proposal_catalog_panel.py の純粋ロジック単体テスト（100%ダミーデータ）"""
import json
import os
import tempfile
import unittest

from views.proposal_catalog_panel import (
    filter_proposal_catalog_records,
    find_proposal_catalog_json,
    load_proposal_catalog_records,
)


class TestProposalCatalogPanel(unittest.TestCase):
    def _make_dummy_catalog(self, tmpdir: str) -> str:
        bkp = os.path.join(tmpdir, "_backups", "proposal_dryrun_20261228")
        os.makedirs(bkp, exist_ok=True)
        path = os.path.join(bkp, "proposal_ai_catalog.json")
        payload = {
            "PROP-AAA": {
                "proposal_id": "PROP-AAA",
                "source_file": "2026年12月/防災ライト商品提案.xlsx",
                "proposer": "山田",
                "status": "自動OK",
                "masked_logs": [{"cell": "C5", "reason": "原価"}],
                "protected_logs": [],
                "needs_review_logs": [],
                "manual_check_reasons": [],
                "img_candidates": [{"index": 0, "orig_w": 400, "orig_h": 300, "thumb_b64": "AAAA", "adopted": True}],
                "ai_prompt_clean_text": "超高輝度LED防災ライト 300ルーメン 防水IPX4",
                "ai_fields": {"title": "", "category": "", "msrp": "", "catch_default": "", "features": [], "channels": []},
                "processed_at": "2026-12-28 08:00:00",
                "elapsed_ms": 40,
            },
            "PROP-BBB": {
                "proposal_id": "PROP-BBB",
                "source_file": "2026年11月/簡易トイレ商品提案.xlsx",
                "proposer": "佐藤",
                "status": "要手動確認",
                "masked_logs": [],
                "protected_logs": [],
                "needs_review_logs": [{"cell": "D8", "val": "250"}],
                "manual_check_reasons": ["画像が抽出できませんでした"],
                "img_candidates": [],
                "ai_prompt_clean_text": "非常用簡易トイレ 50回分 抗菌消臭 10年保存",
                "ai_fields": {"title": "非常用トイレ50回", "category": "防災", "msrp": "3,980円", "catch_default": "", "features": ["抗菌"], "channels": ["法人"]},
                "processed_at": "2026-12-28 08:01:00",
                "elapsed_ms": 55,
            },
        }
        with open(path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        return path

    def test_find_and_load_and_filter(self):
        with tempfile.TemporaryDirectory() as td:
            created = self._make_dummy_catalog(td)
            found = find_proposal_catalog_json(base_dir=td)
            self.assertEqual(os.path.normpath(found), os.path.normpath(created))

            recs = load_proposal_catalog_records(found)
            self.assertEqual(len(recs), 2)

            # 要手動確認先頭ソート
            ordered = filter_proposal_catalog_records(recs, sort_mode="要手動確認を先頭")
            self.assertEqual(ordered[0]["proposal_id"], "PROP-BBB")

            # スペースAND検索（全角含む）
            hit = filter_proposal_catalog_records(recs, query="ＬＥＤ 防水")
            self.assertEqual([r["proposal_id"] for r in hit], ["PROP-AAA"])

            # 画像ありのみ
            img_only = filter_proposal_catalog_records(recs, only_with_image=True)
            self.assertEqual([r["proposal_id"] for r in img_only], ["PROP-AAA"])

            # ステータス絞り込み
            warn_only = filter_proposal_catalog_records(recs, status_filter="要手動確認")
            self.assertEqual([r["proposal_id"] for r in warn_only], ["PROP-BBB"])


if __name__ == "__main__":
    unittest.main()
