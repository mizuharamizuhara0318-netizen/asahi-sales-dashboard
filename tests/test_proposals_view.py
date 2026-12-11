import json
import os
import tempfile
import unittest

from views.proposals_view import (
    _get_proposal_stale_days,
    _get_proposal_ym,
    _infer_proposal_member_from_path,
    _infer_proposal_ym_from_path,
    _is_valid_proposal_drive_item,
    _merge_scanned_proposal_items,
    _parse_drive_extracted_proposals_cached,
    apply_proposals_mutations,
    build_proposals_notebook_markdown,
    extract_excel_sheet_preview_data,
)


class TestProposalsView(unittest.TestCase):
    def test_get_proposal_stale_days_and_ym(self):
        # クローズ済みステータスは滞留日数 None
        self.assertIsNone(_get_proposal_stale_days({"status": "採用・商品化", "updated_at": "2020/01/01 10:00"}))
        self.assertIsNone(_get_proposal_stale_days({"status": "起案中", "updated_at": ""}))
        # 過去日付は 0 以上の整数
        stale = _get_proposal_stale_days({"status": "起案中", "updated_at": "2025/01/01 10:00"})
        self.assertIsInstance(stale, int)
        self.assertGreaterEqual(stale, 0)

        # 年月抽出（target_date優先、updated_atフォールバック）
        self.assertEqual(_get_proposal_ym({"target_date": "2026-5", "updated_at": "2025/01/01"}), "2026-05")
        self.assertEqual(_get_proposal_ym({"target_date": "", "updated_at": "2026/12/09 15:00"}), "2026-12")
        self.assertEqual(_get_proposal_ym({"target_date": "", "updated_at": ""}), "年月不明")

    def test_apply_proposals_mutations_crud_and_tombstone(self):
        base = [
            {
                "prop_id": "P001", "prod_name": "手動提案A", "staff": "水原", "status": "起案中",
                "comments": [{"dt": "2026/12/01 10:00", "author": "水原", "text": "初回メモ"}],
                "likes": ["水原"], "updated_at": "2026/12/01 10:00",
            },
            {
                "prop_id": "2612-001", "prod_name": "ドライブ提案B", "staff": "西山", "status": "起案中",
                "comments": [], "likes": [], "drive_rel_path": "2026/b.xlsx", "from_drive_scan": True,
                "updated_at": "2026/12/02 10:00",
            },
        ]

        # 1) ステータス更新
        r1 = apply_proposals_mutations(base, status_update=("P001", "サンプル確認", "2026/12/10 10:00"))
        self.assertEqual(r1[0]["status"], "サンプル確認")
        self.assertEqual(r1[0]["updated_at"], "2026/12/10 10:00")

        # 2) いいねトグル（追加＆解除）
        r2 = apply_proposals_mutations(r1, like_toggle=("P001", "小泉"))
        self.assertEqual(r2[0]["likes"], ["水原", "小泉"])
        r2b = apply_proposals_mutations(r2, like_toggle=("P001", "水原"))
        self.assertEqual(r2b[0]["likes"], ["小泉"])

        # 3) コメント追加・削除
        cm_new = {"dt": "2026/12/10 11:00", "author": "西山", "text": "良さそう"}
        r3 = apply_proposals_mutations(r2, comment_add=("P001", cm_new))
        self.assertEqual(len(r3[0]["comments"]), 2)
        r3b = apply_proposals_mutations(r3, comment_delete=("P001", cm_new, 1))
        self.assertEqual(len(r3b[0]["comments"]), 1)

        # 4) upsert（既存更新時は未指定のcomments/likesを保持、新規insert_front=Trueで先頭挿入）
        r4 = apply_proposals_mutations(
            r3b,
            upsert_items=[
                {"prop_id": "P001", "memo": "更新メモ"},
                {"prop_id": "P002", "prod_name": "新提案C", "staff": "水原", "status": "起案中", "comments": [], "likes": []},
            ],
            insert_front=True,
        )
        self.assertEqual(r4[0]["prop_id"], "P002")
        p1_after = next(x for x in r4 if x["prop_id"] == "P001")
        self.assertEqual(p1_after["memo"], "更新メモ")
        self.assertEqual(len(p1_after["comments"]), 1)
        self.assertEqual(p1_after["likes"], ["水原", "小泉"])

        # 5) delete_ids（手動登録P002は完全削除、ドライブ由来2612-001はtombstone残存）
        r5 = apply_proposals_mutations(r4, delete_ids=["P002", "2612-001"], now_str="2026/12/10 12:00")
        ids5 = [x["prop_id"] for x in r5]
        self.assertNotIn("P002", ids5)
        self.assertIn("2612-001", ids5)
        tomb = next(x for x in r5 if x["prop_id"] == "2612-001")
        self.assertTrue(tomb.get("_deleted"))
        self.assertEqual(tomb.get("drive_rel_path"), "2026/b.xlsx")

    def test_parse_drive_extracted_proposals_cached_with_sheets(self):
        with tempfile.TemporaryDirectory() as tmpd:
            dummy_json = os.path.join(tmpd, "proposals_drive_cache.json")
            payload = {
                "updated_at": "2026/12/10 09:00",
                "items": [
                    {
                        "rel_path": "2026/新商品の提案資料はこのフォルダーに入れてください/企画書A.xlsx",
                        "file_name": "企画書A.xlsx",
                        "ext": "xlsx",
                        "ym": "2026-12",
                        "title": "防災ライト案",
                        "member": "水原",
                        "updated_at": "2026/12/09 14:00",
                        "sheets": ["案1_小型", "案2_大型"],
                    }
                ],
            }
            with open(dummy_json, "w", encoding="utf-8") as fp:
                json.dump(payload, fp, ensure_ascii=False)

            _parse_drive_extracted_proposals_cached.clear()
            items, up_at = _parse_drive_extracted_proposals_cached(
                dummy_json, os.path.getmtime(dummy_json), os.path.getsize(dummy_json)
            )
            self.assertEqual(up_at, "2026/12/10 09:00")
            self.assertEqual(len(items), 3)  # 親1 + 子シート2
            self.assertEqual([x["prop_id"] for x in items], ["2612-001", "2612-001-S01", "2612-001-S02"])
            self.assertEqual(items[1]["parent_id"], "2612-001")
            self.assertEqual(items[2]["sheet_name"], "案2_大型")

    def test_build_proposals_notebook_markdown(self):
        empty_md = build_proposals_notebook_markdown([])
        self.assertIn("※現在登録されている商品提案はありません。", empty_md)

        props = [
            {
                "prop_id": "P001", "prod_name": "テスト商品A", "staff": "水原", "status": "採用・商品化",
                "target_date": "2026-12", "memo": "省スペース設計", "likes": ["水原", "西山"],
                "comments": [{"dt": "2026/12/09 10:00", "author": "西山", "text": "高評価"}],
                "updated_at": "2026/12/09 10:00",
            },
            {
                "prop_id": "P002", "prod_name": "テスト商品B", "staff": "小泉", "status": "起案中",
                "target_date": "2026-12", "memo": "", "likes": [], "comments": [],
                "updated_at": "2026/12/08 10:00",
            },
        ]
        md = build_proposals_notebook_markdown(props, drive_cache_updated_at="2026/12/10 09:00")
        self.assertIn("テスト商品A", md)
        self.assertIn("省スペース設計", md)
        self.assertIn("高評価", md)
        self.assertIn("水原", md)

    def test_scan_ym_member_inference_and_order_preserving_merge(self):
        # 12月フォルダ・各命名パターンからの年月＆担当者推定（フォルダの6桁YYYYMMをファイル名2611より優先！）
        self.assertEqual(_infer_proposal_ym_from_path("2026年12月/水原_新防災トイレ.xlsx"), "2026-12")
        self.assertEqual(_infer_proposal_ym_from_path("2026年/12月/西山_企画書.pdf"), "2026-12")
        self.assertEqual(_infer_proposal_ym_from_path("2612/新企画案.xlsx"), "2026-12")
        self.assertEqual(_infer_proposal_ym_from_path("2026/202612/新商品の提案資料はこのフォルダーに入れてください/2611 新商品提案用紙(川村).xlsx"), "2026-12")
        self.assertEqual(_infer_proposal_member_from_path("2026年12月/水原_新防災トイレ.xlsx"), "水原")
        self.assertEqual(_infer_proposal_member_from_path("2026年12月/無記名案.xlsx"), "未設定")

        # 既存11月分の順序を100%保持しつつ、ドライブ削除済みは missing=True で非表示・12月新規追加分だけ末尾追記されること
        existing = [
            {"rel_path": "2026年11月/既存商品提案A.xlsx", "file_name": "既存商品提案A.xlsx", "ext": "xlsx", "ym": "2026-11", "title": "既存商品提案A", "member": "水原", "updated_at": "2026/11/10 10:00", "sheets": ["案1"]},
            {"rel_path": "2026年11月/削除済商品提案B.xlsx", "file_name": "削除済商品提案B.xlsx", "ext": "xlsx", "ym": "2026-11", "title": "削除済商品提案B", "member": "水原", "updated_at": "2026/11/11 10:00", "sheets": ["消去案"]},
        ]
        scanned = [
            {"rel_path": "2026年11月/既存商品提案A.xlsx", "file_name": "既存商品提案A.xlsx", "ext": "xlsx", "ym": "2026-11", "title": "既存商品提案A", "member": "水原", "updated_at": "2026/11/15 12:00", "sheets": ["案1", "案2"]},
            {"rel_path": "2026年12月/水原_12月新商品提案.xlsx", "file_name": "水原_12月新商品提案.xlsx", "ext": "xlsx", "ym": "2026-12", "title": "水原_12月新商品提案", "member": "水原", "updated_at": "2026/12/11 09:00", "sheets": ["防災LED"]},
        ]
        merged, added, updated = _merge_scanned_proposal_items(existing, scanned, mark_missing=True)
        self.assertEqual(added, 1)
        self.assertEqual(updated, 2)
        self.assertEqual(len(merged), 3)
        self.assertEqual(merged[0]["rel_path"], "2026年11月/既存商品提案A.xlsx")
        self.assertEqual(merged[0]["sheets"], ["案1", "案2"])
        self.assertTrue(merged[1].get("missing"))
        self.assertEqual(merged[2]["rel_path"], "2026年12月/水原_12月新商品提案.xlsx")
        self.assertEqual(merged[2]["ym"], "2026-12")

        # missing=True の項目は _parse_drive_extracted_proposals_cached で自動スキップされ、かつ3番目IDはズレないこと
        with tempfile.TemporaryDirectory() as tmpd:
            cp = os.path.join(tmpd, "proposals_drive_cache.json")
            with open(cp, "w", encoding="utf-8") as fp:
                json.dump({"updated_at": "2026/12/11 14:00", "items": merged}, fp, ensure_ascii=False)
            _parse_drive_extracted_proposals_cached.clear()
            parsed_items, _ = _parse_drive_extracted_proposals_cached(cp, os.path.getmtime(cp), os.path.getsize(cp))
            pids = [x["prop_id"] for x in parsed_items]
            self.assertNotIn("2611-002", pids)
            self.assertIn("2612-003", pids)

            # ネイティブExcelプレビュー抽出（新商品提案用紙テンプレートは専用2カラム1ページ帳票HTMLへ変換されること）
            import openpyxl
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "テスト提案"
            ws["A3"] = "●タイトル"
            ws["A4"] = "ダミー防災シューズラック"
            ws["A5"] = "●商品図（イラストなど）／改善課題の概要"
            ws["A6"] = "プラスチック製で軽量化"
            ws["M5"] = "●商品説明（セールスポイント・他社との差別化など）／改善策の説明"
            ws["M6"] = "組み立て簡単・8足収納"
            ws["M14"] = "●商品予想実売・販売個数（分かれば）"
            ws["M15"] = "2,980円 / 月500個"
            ws["M19"] = "●類似商品"
            ws["M20"] = "https://example.com/item/123"
            xl_p = os.path.join(tmpd, "dummy_prop.xlsx")
            wb.save(xl_p)
            wb.close()
            extract_excel_sheet_preview_data.clear()
            prev = extract_excel_sheet_preview_data(xl_p, os.path.getmtime(xl_p), "テスト提案")
            self.assertTrue(prev["is_proposal_form"])
            self.assertIn("ダミー防災シューズラック", prev["html_table"])
            self.assertIn("組み立て簡単・8足収納", prev["html_table"])
            self.assertIn("https://example.com/item/123", prev["html_table"])

    def test_is_valid_proposal_drive_item_filters_non_proposals(self):
        # ユーザー確定ルール：『商品提案』記載のExcel/PDF または 『新商品の提案資料は』フォルダ内のExcel/PDF のみ True
        self.assertTrue(_is_valid_proposal_drive_item("2026/202612/新商品の提案資料はこのフォルダーに入れてください/新商品提案用紙-2026-12（水原）.xlsx"))
        self.assertTrue(_is_valid_proposal_drive_item("2026/202610/20261009営業会議資料（西山)/新商品提案用紙（西山）202610.xls"))
        self.assertTrue(_is_valid_proposal_drive_item("2026/202610/新商品の提案資料はこのフォルダーに入れてください/穴山　KBO-2701C 商品企画書.xlsx"))
        self.assertTrue(_is_valid_proposal_drive_item("2026/202610/新商品の提案資料はこのフォルダーに入れてください/穴山　原価表 北区ﾄｲﾚ大口案件.xlsx"))
        self.assertTrue(_is_valid_proposal_drive_item("2026/202610/小泉/26.10新商品提案(小泉).pdf"))

        # 無関係ファイル（売上集計・営業会議資料・経営理念・画像・没フォルダ等）はすべて False
        self.assertFalse(_is_valid_proposal_drive_item("2026/202610/20261009営業会議資料（西山)/㊙取引先別売上集計リスト㊙202610.xlsx"))
        self.assertFalse(_is_valid_proposal_drive_item("2026/202610/ミニアメーバ　経営理念.pdf"))
        self.assertFalse(_is_valid_proposal_drive_item("2026/202610/小泉/営業会議資料5期.pdf"))
        self.assertFalse(_is_valid_proposal_drive_item("2026/202610/新商品の提案資料はこのフォルダーに入れてください/写真.png"))
        self.assertFalse(_is_valid_proposal_drive_item("2026/202604/sota/没/２０２６．２ 新商品提案　壯太.xlsx"))
        self.assertFalse(_is_valid_proposal_drive_item("2025/202507/壮太/botu/新商品提案壮太6月.xlsx"))


if __name__ == "__main__":
    unittest.main()
