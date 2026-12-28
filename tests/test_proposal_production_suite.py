# -*- coding: utf-8 -*-
"""
PROPOSAL & OEM STUDIO Phase 1 包括的自動テスト（100%ダミーデータ）
"""
from __future__ import annotations

import io
import json
import os
import tempfile
import threading
import unicodedata
import unittest
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from PIL import Image

from core.proposal_catalog_core import (
    analyze_market_seasonality,
    append_sent_history,
    atomic_write_json,
    build_clean_hybrid_catalog_payload,
    build_company_bestsellers_top50_from_df,
    build_empty_valid_zip_bytes,
    build_flipbook_catalog_html,
    build_hybrid_catalog_html,
    build_idea_lab_prompts,
    build_safe_mailto_payload,
    build_shuffle_topic_and_prompt,
    build_tray_mashup_prompt,
    compute_modal_nav_state,
    convert_image_to_clean_jpeg,
    count_active_detail_filters,
    detect_duplicate_proposals,
    encode_jpeg_b64_with_budget,
    extract_and_mask_worksheet,
    extract_sellersprite_market_data,
    extract_zip_to_versioned_tempdir,
    find_secret_hits,
    format_customer_honorific,
    is_proposal_form_noise_text,
    is_treasure_proposal,
    left_join_saved_and_catalog,
    make_proposal_sheet_key,
    make_sheet_join_key,
    mark_proposals_deleted,
    merge_and_save_ai_ideas,
    merge_and_save_rep_ai_ideas,
    merge_and_save_rep_catalog,
    merge_and_save_saved_proposals,
    promote_my_idea_to_saved_proposals_idempotent,
    reset_gallery_filters_in_state,
    resolve_gallery_page,
    resolve_item_image_bytes,
    restore_deleted_proposals,
    rule_based_polish_fields,
    run_locked_read_merge_write,
    sanitize_text_for_ai_prompt,
    strip_client_exclusive_tag,
    sync_miokuri_fields,
    write_empty_drive_init_files,
)
from scripts.extract_proposals_batch import (
    export_idea_seed_bundle,
    export_polish_batches,
    import_polished_batch,
    run_batch,
)


def _make_rgba_png_bytes(w: int = 240, h: int = 180) -> bytes:
    """四隅が完全透明・中央が緑のRGBA PNGバイト列を生成する。"""
    im = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    for x in range(60, w - 60):
        for y in range(40, h - 40):
            im.putpixel((x, y), (16, 185, 129, 255))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


class TestProposalProductionSuite(unittest.TestCase):
    def test_01_nfc_and_multi_sheet_key_uniqueness(self):
        nfd_path = unicodedata.normalize("NFD", "2026年12月\\防災ガジェット.xlsx")
        nfc_path = unicodedata.normalize("NFC", "2026年12月/防災ガジェット.xlsx")
        self.assertEqual(
            make_proposal_sheet_key(nfd_path, "ライト案"),
            make_proposal_sheet_key(nfc_path, "ライト案"),
        )
        self.assertNotEqual(
            make_proposal_sheet_key(nfc_path, "ライト案"),
            make_proposal_sheet_key(nfc_path, "トイレ案"),
        )
        self.assertIn("::", make_sheet_join_key(nfc_path, "ライト案"))

    def test_02_transparent_png_white_bg_no_blackout(self):
        rgba_b = _make_rgba_png_bytes(300, 200)
        jpg_b, ow, oh = convert_image_to_clean_jpeg(rgba_b, max_width=200, quality=85)
        self.assertEqual((ow, oh), (300, 200))
        out_im = Image.open(io.BytesIO(jpg_b))
        self.assertEqual(out_im.width, 200)
        # 四隅が白(255,255,255)付近であり黒塗り(0,0,0)にならないこと
        for pt in [(0, 0), (out_im.width - 1, 0), (0, out_im.height - 1), (out_im.width - 1, out_im.height - 1)]:
            r, g, b = out_im.getpixel(pt)
            self.assertGreaterEqual(min(r, g, b), 245)

    def test_03_empty_22byte_zip_and_versioned_tempdir_guards(self):
        empty_z = build_empty_valid_zip_bytes()
        self.assertEqual(len(empty_z), 22)
        with tempfile.TemporaryDirectory() as td:
            created = write_empty_drive_init_files(td)
            self.assertEqual(len(created), 5)
            for zname in ("proposal_thumbs_list.zip", "proposal_thumbs_out.zip"):
                zp = Path(created[zname])
                self.assertEqual(zp.stat().st_size, 22)
                self.assertTrue(zipfile.is_zipfile(zp))
                # 空ZIP展開でも絶対落ちない
                ext_d = extract_zip_to_versioned_tempdir(zp, kind="list", mtime_token="t1")
                self.assertTrue(ext_d.is_dir())
                self.assertIn("asahi_prop_thumbs_list_", ext_d.name)

            # 0バイト破損ZIPでも絶対落ちない
            broken = Path(td) / "broken.zip"
            broken.write_bytes(b"")
            ext_b = extract_zip_to_versioned_tempdir(broken, kind="out", mtime_token="broken_t")
            self.assertTrue(ext_b.is_dir())

            # 画像欠損時はプレースホルダPNGが返る
            ph = resolve_item_image_bytes({"title": "テスト企画", "category": "防災"}, thumbs_dir=ext_b, prefer_hd=False)
            self.assertGreater(len(ph), 200)
            self.assertEqual(ph[:4], b"\x89PNG")

    def test_04_merged_cell_secret_mask_and_safe_header_protection(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "企画案1"
        ws["A1"] = "商品名"
        ws["B1"] = "超高輝度LED防災ランタン"
        # 結合セル（A2:B2）に「仕入原価」、右隣 C2 に原価金額
        ws.merge_cells("A2:B2")
        ws["A2"] = "仕入原価"
        ws["C2"] = "420円"
        # 安全見出し「参考上代」は保護
        ws["A3"] = "参考上代"
        ws["B3"] = "2,980円"
        # 縦テーブル：A4「中国工場」、真下 A5「深センXX廠」
        ws["A4"] = "中国工場"
        ws["A5"] = "深センXX廠"

        res = extract_and_mask_worksheet(ws)
        ct = res["clean_text"]
        self.assertIn("超高輝度LED防災ランタン", ct)
        self.assertIn("参考上代", ct)
        self.assertIn("2,980円", ct)
        self.assertNotIn("仕入原価", ct)
        self.assertNotIn("420円", ct)
        self.assertNotIn("中国工場", ct)
        self.assertNotIn("深センXX廠", ct)
        self.assertGreaterEqual(len(res["masked_logs"]), 4)

    def test_05_batch_multi_sheet_external_jpeg_and_polish_io(self):
        with tempfile.TemporaryDirectory() as td:
            in_dir = Path(td) / "in"
            out_dir = Path(td) / "out"
            in_dir.mkdir()

            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "ライト企画"
            ws1["A1"] = "商品名"
            ws1["B1"] = "折りたたみソーラーランタン"
            ws1["A2"] = "参考上代"
            ws1["B2"] = "2,480円"
            ws1["A3"] = "仕入原価"
            ws1["B3"] = "590円"
            img_p = Path(td) / "sample.png"
            img_p.write_bytes(_make_rgba_png_bytes(220, 180))
            ws1.add_image(XLImage(str(img_p)), "D2")

            ws2 = wb.create_sheet("トイレ企画")
            ws2["A1"] = "商品名"
            ws2["B1"] = "消臭トイレ50回分"
            ws2["A2"] = "特長"
            ws2["B2"] = "15年長期保存・抗菌凝固剤"

            ws_secret = wb.create_sheet("原価計算シート")
            ws_secret["A1"] = "原価"
            ws_secret["B1"] = "999円"

            ws_hidden = wb.create_sheet("ボツ案")
            ws_hidden.sheet_state = "hidden"
            ws_hidden["A1"] = "非表示企画"

            wb.save(in_dir / "202612_防災商品提案.xlsx")

            summary = run_batch(in_dir, out_dir, limit=10, force=True)
            self.assertEqual(summary["sheets_total"], 2)  # 原価シート・非表示シートは除外
            self.assertEqual(summary["errors"], [])

            cat = json.loads((out_dir / "proposal_ai_catalog.json").read_text(encoding="utf-8"))
            self.assertEqual(len(cat), 2)
            # thumb_b64 がJSONに一切含まれないこと
            self.assertNotIn("thumb_b64", json.dumps(cat, ensure_ascii=False))
            self.assertTrue((out_dir / "proposal_thumbs_list.zip").is_file())
            self.assertTrue((out_dir / "proposal_thumbs_out.zip").is_file())
            self.assertTrue((out_dir / "extract_test_report.html").is_file())

            # --export-polish ＆ --import-polish（社外秘混入は自動隔離されること）
            pol_dir = Path(td) / "polish"
            exported = export_polish_batches(out_dir / "proposal_ai_catalog.json", pol_dir, batch_size=30)
            self.assertEqual(len(exported), 1)
            pids = list(cat.keys())
            pol_in = Path(td) / "polished_in.json"
            pol_in.write_text(
                json.dumps(
                    {
                        "items": [
                            {"proposal_id": pids[0], "ai_fields": {"catch_default": "停電時も安心のUSB充電ランタン"}},
                            {"proposal_id": pids[1], "ai_fields": {"catch_default": "原価300円・中国工場直仕入のトイレ"}},
                        ]
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            imp_res = import_polished_batch(out_dir / "proposal_ai_catalog.json", pol_in)
            self.assertEqual(imp_res["updated"], 1)
            self.assertEqual(imp_res["flagged"], 1)

    def test_06_two_stage_fallback_left_join(self):
        rel_single = "2026年12月/単一商品提案.xlsx"
        rel_multi = "2026年12月/複数商品提案.xlsx"
        rel_expanded = "2026年12月/展開済商品提案.xlsx"
        rel_sales_junk = "2025年01月/202501_売上実績昨対表.xlsx"

        saved = [
            {"prop_id": "P001", "parent_id": "", "drive_rel_path": rel_single, "sheet_name": "", "prod_name": "単一親", "staff": "水原", "status": "サンプル確認"},
            {"prop_id": "P002", "parent_id": "", "drive_rel_path": rel_multi, "sheet_name": "", "prod_name": "複数親", "staff": "佐藤", "status": "起案中"},
            {"prop_id": "P003", "parent_id": "", "drive_rel_path": rel_expanded, "sheet_name": "", "prod_name": "展開親", "staff": "田中", "status": "起案中"},
            {"prop_id": "P003-S01", "parent_id": "P003", "drive_rel_path": rel_expanded, "sheet_name": "案A", "prod_name": "案A", "staff": "田中", "status": "営業預かり"},
            {"prop_id": "P003-S02", "parent_id": "P003", "drive_rel_path": rel_expanded, "sheet_name": "案B", "prod_name": "案B", "staff": "田中", "status": "採用・商品化"},
            {"prop_id": "JUNK-1", "parent_id": "", "drive_rel_path": rel_sales_junk, "sheet_name": "売上数量", "prod_name": "売上数量", "staff": "西山", "status": "起案中"},
            {"prop_id": "JUNK-2", "parent_id": "", "drive_rel_path": rel_single, "sheet_name": "202501", "prod_name": "202501", "staff": "西山", "status": "起案中"},
        ]
        cat = {
            make_proposal_sheet_key(rel_single, "Sheet1"): {"source_file": rel_single, "sheet_name": "Sheet1", "ai_fields": {"title": "単一タイトル"}},
            make_proposal_sheet_key(rel_multi, "S1"): {"source_file": rel_multi, "sheet_name": "S1", "img_candidates": [{"list_jpg_rel": "a.jpg", "adopted": True}], "ai_fields": {"title": "代表シート"}},
            make_proposal_sheet_key(rel_multi, "S2"): {"source_file": rel_multi, "sheet_name": "S2", "ai_fields": {"title": "2枚目シート"}},
            make_proposal_sheet_key(rel_expanded, "案A"): {"source_file": rel_expanded, "sheet_name": "案A", "ai_fields": {"title": "展開A"}},
            make_proposal_sheet_key(rel_expanded, "案B"): {"source_file": rel_expanded, "sheet_name": "案B", "ai_fields": {"title": "展開B"}},
        }
        joined = left_join_saved_and_catalog(saved, cat)
        ids = [j["prop_id"] for j in joined]
        # 展開親 P003 は子があるため非表示、P001/P002/P003-S01/P003-S02 の4件になること
        self.assertEqual(ids, ["P001", "P002", "P003-S01", "P003-S02"])
        j_map = {j["prop_id"]: j for j in joined}
        self.assertEqual(j_map["P001"]["title"], "単一タイトル")
        self.assertEqual(j_map["P002"]["title"], "代表シート")
        self.assertEqual(len(j_map["P002"]["extra_sheets"]), 1)
        self.assertEqual(j_map["P003-S02"]["title"], "展開B")

    def test_07_whitelist_clean_html_zero_secrets_and_budget_compress(self):
        items = [
            {
                "prop_id": "P999",
                "title": "A4スリム防災トイレ50回",
                "category": "防災トイレ",
                "msrp_int": 3280,
                "catch_default": "本棚に収まる長期保存トイレ",
                "features_text": "抗菌凝固剤／透けない黒袋",
                "moq_text": "100個〜",
                "staff": "社内提案者XYZ",
                "status": "上長確認",
                "push_point": "社内推しポイント：原価400円・粗利率65%",
                "memo": "中国工場ABC仕入・下代1100円",
            }
        ]
        payload = build_clean_hybrid_catalog_payload(items, ["P999"], {"P999": "春特集におすすめです"}, price_mode="retail_only")
        html_doc, size_b = build_hybrid_catalog_html("テスト生協", "バイヤー", "営業佐藤", "春カタログ", "ご挨拶", payload)
        self.assertGreater(size_b, 1000)
        for forbidden in ("原価", "粗利", "中国工場", "下代1100", "社内提案者XYZ", "上長確認", "社内推しポイント"):
            self.assertNotIn(forbidden, html_doc)
        self.assertIn("scroll-snap-type", html_doc)
        self.assertIn("@media print", html_doc)
        self.assertIn("mailto:", html_doc)

        fb_html = build_flipbook_catalog_html("テスト生協", "バイヤー", "営業佐藤", "春カタログ", "ご挨拶", payload)
        self.assertNotIn("中国工場", fb_html)
        self.assertIn("toggleHeart", fb_html)

        # 予算超過時の自動再圧縮テスト
        big_jpg, _, _ = convert_image_to_clean_jpeg(_make_rgba_png_bytes(1600, 1200), max_width=1600, quality=95)
        b64_out = encode_jpeg_b64_with_budget([big_jpg, big_jpg], total_budget_bytes=100)
        self.assertEqual(len(b64_out), 2)

    def test_08_concurrent_merge_save_and_miokuri_sync(self):
        with tempfile.TemporaryDirectory() as td:
            sp = Path(td) / "saved_proposals.json"
            rp = Path(td) / "rep_catalogs.json"
            hp = Path(td) / "catalog_sent_history.json"
            atomic_write_json(sp, [{"prop_id": "P100", "status": "起案中", "action_tag": "🔥 優先提案", "comments": [], "likes": []}])

            # ユーザーA：ステータスを「見送り」へ変更 → action_tag も自動同期
            merge_and_save_saved_proposals(
                lambda: json.loads(sp.read_text(encoding="utf-8")),
                lambda d: atomic_write_json(sp, d),
                "P100",
                field_updates={"status": "見送り"},
            )
            # ユーザーB：コメント追加＋いいね → Aのステータスを消さない
            merge_and_save_saved_proposals(
                lambda: json.loads(sp.read_text(encoding="utf-8")),
                lambda d: atomic_write_json(sp, d),
                "P100",
                append_comment={"user": "佐藤", "text": "価格改定待ち"},
                toggle_like_user="佐藤",
            )
            saved_now = json.loads(sp.read_text(encoding="utf-8"))[0]
            self.assertEqual(saved_now["status"], "見送り")
            self.assertEqual(saved_now["action_tag"], "🗃️ 見送り")
            self.assertEqual(len(saved_now["comments"]), 1)
            self.assertIn("佐藤", saved_now["likes"])

            # 逆方向同期：action_tag を通常に戻したら status も起案中へ復帰
            rec_sync = sync_miokuri_fields({"status": "見送り", "action_tag": "🔥 優先提案"}, "action_tag")
            self.assertEqual(rec_sync["status"], "起案中")

            # 営業別マイカタログ同時保存保護
            merge_and_save_rep_catalog(
                lambda: json.loads(rp.read_text(encoding="utf-8")) if rp.exists() else {},
                lambda d: atomic_write_json(rp, d),
                "水原",
                ["P100"],
            )
            merge_and_save_rep_catalog(
                lambda: json.loads(rp.read_text(encoding="utf-8")),
                lambda d: atomic_write_json(rp, d),
                "佐藤",
                ["P200", "P300"],
            )
            rep_now = json.loads(rp.read_text(encoding="utf-8"))
            self.assertEqual(rep_now["水原"]["items"], ["P100"])
            self.assertEqual(rep_now["佐藤"]["items"], ["P200", "P300"])

            # 送付履歴重複防止
            ent = {"date": "2026-12-28", "staff": "水原", "customer": "テスト社", "proposal_ids": ["P100"]}
            append_sent_history(lambda: json.loads(hp.read_text(encoding="utf-8")) if hp.exists() else [], lambda d: atomic_write_json(hp, d), ent)
            append_sent_history(lambda: json.loads(hp.read_text(encoding="utf-8")), lambda d: atomic_write_json(hp, d), ent)
            self.assertEqual(len(json.loads(hp.read_text(encoding="utf-8"))), 1)

    def test_09_duplicate_detection_and_soft_delete_restore(self):
        with tempfile.TemporaryDirectory() as td:
            sp = Path(td) / "saved_proposals.json"
            atomic_write_json(
                sp,
                [
                    {"prop_id": "P1", "prod_name": "防災ライト 300lm", "status": "採用・商品化", "updated_at": "2026-12-20"},
                    {"prop_id": "P2", "prod_name": "防災ライト　300lm", "status": "起案中", "updated_at": "2026-12-10"},
                    {"prop_id": "P3", "prod_name": "別商品トイレ", "status": "起案中", "updated_at": "2026-12-15"},
                ],
            )
            joined1 = left_join_saved_and_catalog(json.loads(sp.read_text(encoding="utf-8")), {})
            dups = detect_duplicate_proposals(joined1)
            self.assertEqual(len(dups), 1)
            self.assertEqual(dups[0]["keep"]["prop_id"], "P1")
            self.assertEqual([x["prop_id"] for x in dups[0]["duplicates"]], ["P2"])

            # P2 を論理削除 → Left Join から消える
            del_n = mark_proposals_deleted(
                lambda: json.loads(sp.read_text(encoding="utf-8")),
                lambda d: atomic_write_json(sp, d),
                ["P2"],
            )
            self.assertEqual(del_n, 1)
            joined2 = left_join_saved_and_catalog(json.loads(sp.read_text(encoding="utf-8")), {})
            self.assertEqual([x["prop_id"] for x in joined2], ["P1", "P3"])

            # 復元 → P2 が元に戻る
            res_n = restore_deleted_proposals(
                lambda: json.loads(sp.read_text(encoding="utf-8")),
                lambda d: atomic_write_json(sp, d),
                ["P2"],
            )
            self.assertEqual(res_n, 1)
            joined3 = left_join_saved_and_catalog(json.loads(sp.read_text(encoding="utf-8")), {})
            self.assertEqual([x["prop_id"] for x in joined3], ["P1", "P2", "P3"])

    def test_10_sellersprite_market_data_extraction_and_html_isolation(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "浸け置き洗い キャップ"
        ws["A1"] = "商品名"
        ws["B1"] = "浸け置き洗い キャップ"
        # C52〜C58 に水原さん企画書と同じ複数競合のセラースプライト月別表を配置
        ws.cell(4, 52, "山崎実業")
        ws.cell(5, 52, "月")
        ws.cell(5, 53, "販売数")
        ws.cell(5, 54, "販売額(￥)")
        ws.cell(4, 56, "パール金属")
        ws.cell(5, 56, "月")
        ws.cell(5, 57, "販売数")
        ws.cell(5, 58, "販売額(￥)")
        for i in range(12):
            ym = f"2026-{12 - i:02d}"
            ws.cell(6 + i, 52, ym)
            ws.cell(6 + i, 53, 300)
            ws.cell(6 + i, 54, 390000)
            ws.cell(6 + i, 56, ym)
            ws.cell(6 + i, 57, 200)
            ws.cell(6 + i, 58, 150000)

        md = extract_sellersprite_market_data(ws)
        self.assertTrue(md.get("has_data"))
        self.assertEqual(md["table_count"], 2)
        self.assertEqual(md["primary_label"], "山崎実業")
        self.assertEqual(md["avg_monthly_qty"], 300)
        self.assertEqual(md["annual_qty"], 3600)
        self.assertEqual(md["annual_sales"], 4680000)
        self.assertEqual(md["avg_unit_price"], 1300)

        # お客様HTMLへはセラースプライト社内参考情報を一切混ぜないこと
        payload = build_clean_hybrid_catalog_payload(
            [{"prop_id": "P77", "title": "浸け置き洗い キャップ", "category": "キッチン雑貨", "catch_default": "便利キャップ", "features_text": "ステンレス製", "market_data": md}],
            ["P77"],
            {},
        )
        html_doc, _ = build_hybrid_catalog_html("テスト社", "担当", "営業", "企画書", "", payload)
        self.assertNotIn("山崎実業", html_doc)
        self.assertNotIn("セラースプライト", html_doc)

    def test_11_p0_locked_drive_pull_concurrent_merge(self):
        """P0-1: Drive最新Pullモック＋threading.LockでスタッフAのステータス変更とBのコメント追加が両方残ること"""
        with tempfile.TemporaryDirectory() as td:
            local_p = Path(td) / "saved_proposals.json"
            # リモート（Googleドライブ側）を模擬する共有ストア
            remote_store = {
                "saved_proposals.json": [
                    {"prop_id": "P500", "status": "起案中", "action_tag": "🔥 優先提案", "comments": [], "likes": []}
                ]
            }
            # ローカルには古いキャッシュしかない状態を作る
            atomic_write_json(local_p, [{"prop_id": "P500", "status": "起案中", "comments": []}])
            lock = threading.Lock()

            def pull_fn(fn: str):
                return json.loads(json.dumps(remote_store.get(fn), ensure_ascii=False))

            def push_fn(p: Path):
                remote_store[p.name] = json.loads(p.read_text(encoding="utf-8"))

            errs = []

            def worker_a():
                try:
                    run_locked_read_merge_write(
                        lock=lock,
                        local_path=local_p,
                        default_factory=list,
                        pull_remote_fn=pull_fn,
                        merge_op=lambda lf, sf: merge_and_save_saved_proposals(
                            lf, sf, "P500", field_updates={"status": "採用・商品化"}
                        ),
                        post_write_fn=push_fn,
                    )
                except Exception as e:
                    errs.append(e)

            def worker_b():
                try:
                    run_locked_read_merge_write(
                        lock=lock,
                        local_path=local_p,
                        default_factory=list,
                        pull_remote_fn=pull_fn,
                        merge_op=lambda lf, sf: merge_and_save_saved_proposals(
                            lf, sf, "P500", append_comment={"user": "佐藤", "text": "サンプル確認済"}
                        ),
                        post_write_fn=push_fn,
                    )
                except Exception as e:
                    errs.append(e)

            ta = threading.Thread(target=worker_a)
            tb = threading.Thread(target=worker_b)
            ta.start()
            tb.start()
            ta.join()
            tb.join()

            self.assertEqual(errs, [])
            final_rec = remote_store["saved_proposals.json"][0]
            self.assertEqual(final_rec["status"], "採用・商品化")
            self.assertEqual(len(final_rec["comments"]), 1)
            self.assertEqual(final_rec["comments"][0]["text"], "サンプル確認済")

    def test_12_p0_mailto_1800_char_guard_with_10_long_japanese_items(self):
        """P0-2: 日本語の長い商品名10件でもエンコード後 len(mailto_url) <= 1800 かつ was_truncated=True"""
        items = [
            {"企画ID": f"P-{i:02d}", "企画名": f"超高輝度ソーラー＆手回し充電式防災多機能ランタン特別仕様モデル第{i}弾"}
            for i in range(1, 11)
        ]
        full_body = "テスト株式会社 ご担当者様\n\n" + "\n".join(f"{i}. [{x['企画ID']}] {x['企画名']}" for i, x in enumerate(items, 1))
        res = build_safe_mailto_payload(
            to="buyer@example.co.jp",
            subject="【ご提案カタログ】2027年春 先行企画ご提案（全10案のご案内）",
            items=items,
            full_body=full_body,
            customer_name="テスト株式会社",
            buyer_name="ご担当者様",
            sales_rep="旭電機化成 水原",
            max_url_len=1800,
        )
        self.assertLessEqual(len(res["mailto_url"]), 1800)
        self.assertTrue(res["was_truncated"])
        for x in items:
            self.assertIn(x["企画名"], res["full_body"])

    def test_13_p1_tmp_old_versioned_zip_dir_cleanup(self):
        """P1-1: 同一 kind で異なるハッシュのZIPを2回展開すると旧フォルダが自動削除され最新のみ残る"""
        with tempfile.TemporaryDirectory() as td:
            z1 = Path(td) / "v1.zip"
            z2 = Path(td) / "v2.zip"
            with zipfile.ZipFile(z1, "w") as zf:
                zf.writestr("a.jpg", b"jpg-v1")
            with zipfile.ZipFile(z2, "w") as zf:
                zf.writestr("b.jpg", b"jpg-v2")

            kind_tok = "unittest_cleanup"
            d1 = extract_zip_to_versioned_tempdir(z1, kind=kind_tok, mtime_token="ver_100")
            self.assertTrue(d1.is_dir())
            self.assertTrue((d1 / "a.jpg").is_file())

            d2 = extract_zip_to_versioned_tempdir(z2, kind=kind_tok, mtime_token="ver_200")
            self.assertTrue(d2.is_dir())
            self.assertTrue((d2 / "b.jpg").is_file())
            self.assertFalse(d1.exists())

            # 後始末
            import shutil as _sh_clean
            _sh_clean.rmtree(d2, ignore_errors=True)

    def test_14_p1_gallery_page_reset_on_filter_change(self):
        """P1-2: ページ5の状態から検索/フィルタ変更でページ1へリセット、不変ならページ5維持・範囲クランプ"""
        sig_a = ("", "すべての年月", "全部署", "全販路", False, False, False, False, False, False, "📅 新着・更新順")
        sig_b = ("防災", "すべての年月", "全部署", "全販路", False, False, False, False, False, False, "📅 新着・更新順")

        # 条件不変ならページ5を維持（全200件・18件/頁＝12頁）
        pg_keep, tot1 = resolve_gallery_page(5, 200, 18, sig_a, sig_a)
        self.assertEqual((pg_keep, tot1), (5, 12))

        # 検索語変更でページ1へ自動リセット
        pg_reset, tot2 = resolve_gallery_page(5, 200, 18, sig_b, sig_a)
        self.assertEqual((pg_reset, tot2), (1, 12))

        # 条件不変でも総件数が減ったら最終ページへクランプ（全25件＝2頁）
        pg_clamp, tot3 = resolve_gallery_page(5, 25, 18, sig_a, sig_a)
        self.assertEqual((pg_clamp, tot3), (2, 2))

    def test_15_detail_filter_active_count(self):
        """UI磨き上げ①: 詳細絞り込み適用件数カウント（デフォルト=0、2条件ON=2）"""
        self.assertEqual(count_active_detail_filters(), 0)
        self.assertEqual(
            count_active_detail_filters(f_ym="2026-12", only_with_img=True),
            2,
        )
        self.assertEqual(
            count_active_detail_filters(
                f_ym="2026-12",
                f_dept="1課",
                only_hot=True,
                show_archived=True,
                only_stale30=True,
                only_mine=True,
                only_with_img=True,
                only_with_mkt=True,
            ),
            8,
        )

    def test_16_gallery_filter_full_and_detail_reset(self):
        """UI磨き上げ③: フィルタ全リセットで全条件初期化＆ページ1へ戻る（詳細のみリセットも検証）"""
        state = {
            "gal_kw_prod": "存在しないキーワード",
            "gal_ym_prod": "2026-12",
            "gal_dept_prod": "2課",
            "gal_ch_prod": "Amazon・EC",
            "gal_hot_prod": True,
            "gal_arch_prod": True,
            "gal_stale_prod": True,
            "gal_mine_prod": True,
            "gal_img_only_prod": True,
            "gal_mkt_only_prod": True,
            "gal_sort_prod": "🛒 Amazon売れ数順",
            "pcs_page": 7,
            "_pcs_gal_filter_sig": ("dummy",),
        }
        # まず詳細条件のみクリア：検索語・販路・並び順は維持し、詳細8項目初期化＋ページ1へ
        s_detail = dict(state)
        reset_gallery_filters_in_state(s_detail, detail_only=True)
        self.assertEqual(s_detail["gal_kw_prod"], "存在しないキーワード")
        self.assertEqual(s_detail["gal_ch_prod"], "Amazon・EC")
        self.assertEqual(s_detail["gal_sort_prod"], "🛒 Amazon売れ数順")
        self.assertEqual(s_detail["gal_ym_prod"], "すべての年月")
        self.assertEqual(s_detail["gal_dept_prod"], "全部署")
        self.assertFalse(s_detail["gal_hot_prod"])
        self.assertFalse(s_detail["gal_mkt_only_prod"])
        self.assertEqual(s_detail["pcs_page"], 1)

        # 全リセット：全11条件初期化＋ページ1＋シグネチャリセット
        s_all = dict(state)
        reset_gallery_filters_in_state(s_all, detail_only=False)
        self.assertEqual(s_all["gal_kw_prod"], "")
        self.assertEqual(s_all["gal_ym_prod"], "すべての年月")
        self.assertEqual(s_all["gal_dept_prod"], "全部署")
        self.assertEqual(s_all["gal_ch_prod"], "全販路")
        self.assertFalse(s_all["gal_hot_prod"])
        self.assertFalse(s_all["gal_arch_prod"])
        self.assertFalse(s_all["gal_stale_prod"])
        self.assertFalse(s_all["gal_mine_prod"])
        self.assertFalse(s_all["gal_img_only_prod"])
        self.assertFalse(s_all["gal_mkt_only_prod"])
        self.assertEqual(s_all["gal_sort_prod"], "📅 新着・更新順")
        self.assertEqual(s_all["pcs_page"], 1)
        self.assertIsNone(s_all["_pcs_gal_filter_sig"])

    def test_17_modal_nav_state_boundaries(self):
        """UI磨き上げ③: 詳細モーダル前後移動計算が先頭・中間・末尾・単一・空で境界エラーを出さないこと"""
        ids = ["P-01", "P-02", "P-03", "P-04"]

        # 先頭
        first = compute_modal_nav_state(ids, "P-01")
        self.assertIsNone(first["prev_id"])
        self.assertEqual(first["next_id"], "P-02")
        self.assertEqual(first["pos_label"], "1 / 4")

        # 中間
        mid = compute_modal_nav_state(ids, "P-03")
        self.assertEqual(mid["prev_id"], "P-02")
        self.assertEqual(mid["next_id"], "P-04")
        self.assertEqual(mid["pos_label"], "3 / 4")

        # 末尾
        last = compute_modal_nav_state(ids, "P-04")
        self.assertEqual(last["prev_id"], "P-03")
        self.assertIsNone(last["next_id"])
        self.assertEqual(last["pos_label"], "4 / 4")

        # 単一要素
        single = compute_modal_nav_state(["ONLY-1"], "ONLY-1")
        self.assertIsNone(single["prev_id"])
        self.assertIsNone(single["next_id"])
        self.assertEqual(single["pos_label"], "1 / 1")

        # 空リスト・未知ID
        empty = compute_modal_nav_state([], "P-99")
        self.assertIsNone(empty["prev_id"])
        self.assertIsNone(empty["next_id"])
        self.assertEqual(empty["pos_label"], "0 / 0")

    def test_18_honorific_dedup_and_form_noise_removal(self):
        """AI発想①: 敬称二重付与防止（ご提案先企業様様ゼロ）＋帳票ヘッダ＆氏名ノイズ除去"""
        self.assertEqual(format_customer_honorific("ご提案先企業様"), "ご提案先企業様")
        self.assertEqual(format_customer_honorific("ご担当者様"), "ご担当者様")
        self.assertEqual(format_customer_honorific("テスト株式会社 御中"), "テスト株式会社 御中")
        self.assertEqual(format_customer_honorific("テスト商事"), "テスト商事 様")

        self.assertTrue(is_proposal_form_noise_text("新商品企画用紙"))
        self.assertTrue(is_proposal_form_noise_text("横浜 鈴木一弘"))
        self.assertTrue(is_proposal_form_noise_text("タイトル"))
        self.assertFalse(is_proposal_form_noise_text("片手で簡単に貼れる軽量しっぷ補助具"))

        raw_txt = "新商品企画用紙 / 横浜 鈴木一弘 / タイトル\nコンパクト折りたたみ式非常用トイレセット / 10年長期保存対応\n仕入原価：380円"
        ai_f, _ = rule_based_polish_fields("2026/商品提案.xlsx", "提案1", raw_txt.splitlines())
        joined = " ".join([ai_f["title"], ai_f["catch_default"], *ai_f["features"]])
        self.assertNotIn("新商品企画用紙", joined)
        self.assertNotIn("鈴木一弘", joined)
        self.assertNotIn("380", joined)
        san = sanitize_text_for_ai_prompt(raw_txt)
        self.assertNotIn("新商品企画用紙", san)
        self.assertNotIn("鈴木一弘", san)
        self.assertNotIn("原価", san)

    def test_19_treasure_filter_and_seasonality_peak_prep(self):
        """AI発想②: 💎お宝発掘（市場大×未商品化）判定と📈3〜5ヶ月後ピーク仕込み時判定"""
        md_apr = {
            "tables": [{
                "monthly_rows": [
                    {"ym": "2026-01", "qty": 200},
                    {"ym": "2026-04", "qty": 1800},
                    {"ym": "2026-08", "qty": 400},
                ]
            }]
        }
        seas_dec = analyze_market_seasonality(md_apr, now_month=12)
        self.assertEqual(seas_dec["peak_month"], 4)
        self.assertEqual(seas_dec["months_until_peak"], 4)
        self.assertTrue(seas_dec["is_prep_season"])
        self.assertEqual(seas_dec["badge_label"], "📈 4月ピーク（仕込み時）")

        seas_mar = analyze_market_seasonality(md_apr, now_month=3)
        self.assertFalse(seas_mar["is_prep_season"])

        self.assertTrue(is_treasure_proposal({"status": "起案中", "market_monthly_qty": 450, "market_annual_qty": 5400, "stale_days": 10}))
        self.assertTrue(is_treasure_proposal({"status": "見送り", "market_monthly_qty": 320, "market_annual_qty": 3840, "stale_days": 5}))
        self.assertFalse(is_treasure_proposal({"status": "採用・商品化", "market_monthly_qty": 900, "market_annual_qty": 10800, "stale_days": 90}))
        self.assertFalse(is_treasure_proposal({"status": "起案中", "market_monthly_qty": 50, "market_annual_qty": 600, "stale_days": 90}))

    def test_20_bestsellers_top50_recent_12m_and_strict_whitelist(self):
        """AI発想④: 自社売れ筋TOP50が直近12ヶ月基準で旧廃番品を除外しホワイトリスト4項目のみ返すこと"""
        import pandas as pd
        df_dummy = pd.DataFrame([
            {"日付_dt": pd.Timestamp("2022-05-01"), "商品コード": "OLD-99", "商品名": "昔の廃番メガヒット品", "数量": 999999, "販売金額": 50000000, "原価": 100, "得意先名": "秘密商事"},
            {"日付_dt": pd.Timestamp("2026-11-15"), "商品コード": "ABO-3500", "商品名": "リュック防災セット35点", "数量": 5200, "販売金額": 10000000, "原価": 1164, "得意先名": "A社"},
            {"日付_dt": pd.Timestamp("2026-12-10"), "商品コード": "ASH-10BL", "商品名": "しっぷ貼りひとりでペッタンコ", "数量": 3100, "販売金額": 2400000, "原価": 265, "得意先名": "B社"},
        ])
        res = build_company_bestsellers_top50_from_df(df_dummy, top_n=50, months=12)
        self.assertEqual(len(res), 2)
        self.assertEqual(res[0]["sku"], "ABO-3500")
        self.assertEqual(res[0]["rank"], 1)
        self.assertEqual(set(res[0].keys()), {"rank", "sku", "name", "category"})
        # 昔の廃番品や原価・得意先名が含まれないこと
        blob = json.dumps(res, ensure_ascii=False)
        self.assertNotIn("OLD-99", blob)
        self.assertNotIn("秘密商事", blob)
        self.assertNotIn("1164", blob)

    def test_21_idea_lab_mashup_and_shuffle_prompts_zero_secrets(self):
        """AI発想③④: 発想ラボ3種・掛け合わせ・シャッフルの全プロンプトに社外秘・個人名が0文字であること"""
        item = {
            "prop_id": "P-LAB-1",
            "title": "防臭緊急トイレ50回分セット",
            "category": "防災トイレ",
            "channels": ["生協", "Amazon・EC"],
            "features_text": "新商品企画用紙／横浜 鈴木一弘／10年長期保存の防臭袋付き",
            "clean_text": "仕入原価：420円\n中国工場A製\n省スペースA4サイズ収納",
            "memo": "下代が合わず見送り。サイズを薄型化すれば生協向き",
            "status": "見送り",
            "market_monthly_qty": 850,
            "market_annual_qty": 10200,
            "market_data": {"tables": [{"avg_unit_price": 2980, "monthly_rows": [{"ym": "2026-09", "qty": 1500}]}]},
        }
        prompts = build_idea_lab_prompts(item)
        mashup = build_tray_mashup_prompt([item, dict(item, prop_id="P-LAB-2", title="薄型LEDランタン")], customer_name="ご提案先企業様")
        shuf = build_shuffle_topic_and_prompt([{"rank": 1, "sku": "ABO-3500", "name": "リュック防災セット35点", "category": "防災セット"}], [item], seed=42)

        all_texts = list(prompts.values()) + [mashup, shuf["prompt"]]
        for txt in all_texts:
            self.assertEqual(find_secret_hits(txt), [])
            self.assertNotIn("420", txt)
            self.assertNotIn("中国工場", txt)
            self.assertNotIn("鈴木一弘", txt)
            self.assertNotIn("ご提案先企業様様", txt)
        self.assertIn("850個", prompts["arm"])
        self.assertIn("2,980", prompts["arm"])

    def test_22_export_idea_seed_archive_years_rejected_and_redaction(self):
        """AI発想④: --export-idea-seed が2024年以前フォルダと没フォルダを安全検閲して種JSON化すること"""
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            arch_dir = root / "old_proposals" / "2023"
            rej_dir = root / "old_proposals" / "没"
            arch_dir.mkdir(parents=True)
            rej_dir.mkdir(parents=True)

            # 2023年の過去企画（ファイル名に「商品提案」なし）
            wb1 = openpyxl.Workbook()
            ws1 = wb1.active
            ws1.title = "シニア傘ホルダー"
            ws1["A1"] = "新商品企画用紙"
            ws1["A2"] = "横浜 鈴木一弘"
            ws1["A3"] = "商品名"
            ws1["B3"] = "片手ワンタッチ傘ホルダー"
            ws1["A4"] = "特長"
            ws1["B4"] = "玄関ドアにマグネットでピタッと固定"
            ws1["A5"] = "仕入原価"
            ws1["B5"] = "210円"
            wb1.save(arch_dir / "2023_umbrella_idea.xlsx")

            # 没フォルダ内のボツ企画
            wb2 = openpyxl.Workbook()
            ws2 = wb2.active
            ws2.title = "車載ミニトイレ"
            ws2["A1"] = "商品名"
            ws2["B1"] = "渋滞用ワンタッチ車載トイレ"
            ws2["A2"] = "工場名"
            ws2["B2"] = "秘密工場X"
            wb2.save(rej_dir / "car_toilet.xlsx")

            out_seed = root / "idea_seed_bundle.json"
            cat_empty = root / "proposal_ai_catalog.json"
            cat_empty.write_text("{}", encoding="utf-8")

            res = export_idea_seed_bundle(
                catalog_json_path=cat_empty,
                extra_dirs=[root / "old_proposals"],
                include_archive_years=True,
                include_rejected=True,
                output_seed_path=out_seed,
            )
            self.assertEqual(res["proposals_count"], 2)
            self.assertEqual(res["rejected_included"], 1)
            raw_s = out_seed.read_text(encoding="utf-8")
            self.assertIn("片手ワンタッチ傘ホルダー", raw_s)
            self.assertIn("渋滞用ワンタッチ車載トイレ", raw_s)
            self.assertNotIn("210円", raw_s)
            self.assertNotIn("秘密工場X", raw_s)
            self.assertNotIn("鈴木一弘", raw_s)

    def test_23_ai_ideas_concurrent_like_and_comment_merge(self):
        """AI発想④: ai_generated_ideas.json への同時いいね＆コメント追記が競合で消えないこと"""
        with tempfile.TemporaryDirectory() as td:
            ideas_p = Path(td) / "ai_generated_ideas.json"
            initial = [{"idea_id": "AI-01", "title": "テスト新商品", "likes": [], "comments": []}]
            atomic_write_json(ideas_p, initial)
            lock = threading.Lock()
            remote = {"ai_generated_ideas.json": json.loads(json.dumps(initial))}

            def _pull(fn):
                return json.loads(json.dumps(remote[fn]))

            def _push(p):
                remote[p.name] = json.loads(p.read_text(encoding="utf-8"))

            def worker_like():
                run_locked_read_merge_write(
                    lock=lock,
                    local_path=ideas_p,
                    default_factory=list,
                    pull_remote_fn=_pull,
                    post_write_fn=_push,
                    merge_op=lambda lf, sf: merge_and_save_ai_ideas(lf, sf, "AI-01", toggle_like_user="水原"),
                )

            def worker_cmt():
                run_locked_read_merge_write(
                    lock=lock,
                    local_path=ideas_p,
                    default_factory=list,
                    pull_remote_fn=_pull,
                    post_write_fn=_push,
                    merge_op=lambda lf, sf: merge_and_save_ai_ideas(lf, sf, "AI-01", append_comment={"user": "鈴木", "text": "生協で売れそう"}),
                )

            t1 = threading.Thread(target=worker_like)
            t2 = threading.Thread(target=worker_cmt)
            t1.start()
            t2.start()
            t1.join()
            t2.join()

            final = remote["ai_generated_ideas.json"][0]
            self.assertEqual(final["likes"], ["水原"])
            self.assertEqual(len(final["comments"]), 1)
            self.assertEqual(final["comments"][0]["text"], "生協で売れそう")

    def test_24_rep_ai_ideas_concurrent_merge_dedup_and_6000_trim(self):
        """マイ案①: rep_ai_ideas.json 営業キー単位同時保存・ai_clip重複防止・6,000文字切り詰め"""
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "rep_ai_ideas.json"
            atomic_write_json(p, {})
            lock = threading.Lock()
            remote = {"rep_ai_ideas.json": {}}

            def _pull(fn):
                return json.loads(json.dumps(remote[fn]))

            def _push(fp):
                remote[fp.name] = json.loads(fp.read_text(encoding="utf-8"))

            long_ans = "あ" * 6500
            res_holder: dict[str, dict] = {}

            def worker_mizuhara():
                res_holder["m"] = run_locked_read_merge_write(
                    lock=lock,
                    local_path=p,
                    default_factory=dict,
                    pull_remote_fn=_pull,
                    post_write_fn=_push,
                    merge_op=lambda lf, sf: merge_and_save_rep_ai_ideas(
                        lf,
                        sf,
                        "水原",
                        add_entry={
                            "source_type": "shuffle_gemini",
                            "title": "防滴タフケース（こもり専用）",
                            "gemini_answer": long_ans,
                            "memo": "生協年末枠",
                        },
                    ),
                )

            def worker_suzuki():
                res_holder["s1"] = run_locked_read_merge_write(
                    lock=lock,
                    local_path=p,
                    default_factory=dict,
                    pull_remote_fn=_pull,
                    post_write_fn=_push,
                    merge_op=lambda lf, sf: merge_and_save_rep_ai_ideas(
                        lf,
                        sf,
                        "鈴木",
                        add_entry={
                            "source_type": "ai_clip",
                            "ref_idea_id": "AI-01",
                            "title": "車載防災4in1",
                            "concept_snapshot": "車載特化",
                        },
                    ),
                )

            t1 = threading.Thread(target=worker_mizuhara)
            t2 = threading.Thread(target=worker_suzuki)
            t1.start()
            t2.start()
            t1.join()
            t2.join()

            # 鈴木さんが同じ AI-01 を2重クリップしても重複しないこと
            res_dup = run_locked_read_merge_write(
                lock=lock,
                local_path=p,
                default_factory=dict,
                pull_remote_fn=_pull,
                post_write_fn=_push,
                merge_op=lambda lf, sf: merge_and_save_rep_ai_ideas(
                    lf,
                    sf,
                    "鈴木",
                    add_entry={
                        "source_type": "ai_clip",
                        "ref_idea_id": "AI-01",
                        "title": "車載防災4in1",
                    },
                ),
            )

            self.assertTrue(res_holder["m"]["trimmed"])
            self.assertEqual(len(res_holder["m"]["saved_entry"]["gemini_answer"]), 6000)
            self.assertNotIn("こもり専用", res_holder["m"]["saved_entry"]["title"])
            self.assertTrue(res_dup["duplicate"])
            self.assertEqual(len(remote["rep_ai_ideas.json"]["水原"]), 1)
            self.assertEqual(len(remote["rep_ai_ideas.json"]["鈴木"]), 1)

    def test_25_promote_my_idea_idempotent_two_phase(self):
        """マイ案②: 同一 my_idea_id で2回昇格しても saved_proposals に1件のみ作成され promoted_prop_id が紐づくこと"""
        with tempfile.TemporaryDirectory() as td:
            saved_p = Path(td) / "saved_proposals.json"
            rep_p = Path(td) / "rep_ai_ideas.json"
            atomic_write_json(saved_p, [])
            atomic_write_json(rep_p, {
                "水原": [{
                    "my_idea_id": "MIA-20261228-abc123",
                    "source_type": "shuffle_gemini",
                    "title": "テスト昇格新商品",
                    "promoted_prop_id": "",
                }]
            })
            lock = threading.Lock()

            def _do_promote():
                r1 = run_locked_read_merge_write(
                    lock=lock,
                    local_path=saved_p,
                    default_factory=list,
                    merge_op=lambda lf, sf: promote_my_idea_to_saved_proposals_idempotent(
                        saved_load_fn=lf,
                        saved_save_fn=sf,
                        my_idea_id="MIA-20261228-abc123",
                        title="テスト昇格新商品（こもり専用）",
                        staff="水原",
                        dept="1課",
                        memo="テストメモ",
                        push_point="イチオシ",
                        channels=["生協"],
                    ),
                )
                run_locked_read_merge_write(
                    lock=lock,
                    local_path=rep_p,
                    default_factory=dict,
                    merge_op=lambda lf, sf: merge_and_save_rep_ai_ideas(
                        lf, sf, "水原", promote_update=("MIA-20261228-abc123", r1["prop_id"])
                    ),
                )
                return r1

            first = _do_promote()
            second = _do_promote()

            self.assertTrue(first["created"])
            self.assertFalse(second["created"])
            self.assertEqual(first["prop_id"], second["prop_id"])

            saved_all = json.loads(saved_p.read_text(encoding="utf-8"))
            self.assertEqual(len(saved_all), 1)
            rec = saved_all[0]
            # views/proposals_view.py 互換必須フィールド検証
            for req_k in ("prop_id", "prod_name", "staff", "status", "target_date", "memo", "comments", "likes", "updated_at", "origin_my_idea_id"):
                self.assertIn(req_k, rec)
            self.assertEqual(rec["status"], "起案中")
            self.assertNotIn("こもり専用", rec["prod_name"])

            rep_all = json.loads(rep_p.read_text(encoding="utf-8"))
            self.assertEqual(rep_all["水原"][0]["promoted_prop_id"], first["prop_id"])

    def test_26_strip_client_exclusive_tag_and_bestseller_dedup(self):
        """マイ案③: （〇〇専用）の安全除去（機能説明のみ保持・取引先名は除去＋TOP50ベース名集約）"""
        self.assertEqual(
            strip_client_exclusive_tag("燭台付き安心のろうそく小　茶　箱入（こもり専用）"),
            "燭台付き安心のろうそく小　茶　箱入",
        )
        self.assertEqual(strip_client_exclusive_tag("非常用ライト（山田防災専用）"), "非常用ライト")
        self.assertEqual(strip_client_exclusive_tag("防災トイレ（A社様向け）"), "防災トイレ")
        # 機能説明の完全一致は保持されること
        self.assertEqual(strip_client_exclusive_tag("LEDセンサーライト（屋内専用）"), "LEDセンサーライト（屋内専用）")
        self.assertEqual(strip_client_exclusive_tag("防災ランタン（乾電池専用）"), "防災ランタン（乾電池専用）")
        self.assertEqual(strip_client_exclusive_tag("非常用パック（防災専用）"), "非常用パック（防災専用）")

        import pandas as pd
        df_bs = pd.DataFrame([
            {"日付_dt": pd.Timestamp("2026-12-01"), "商品コード": "A-1", "商品名": "安心のろうそく小（こもり専用）", "数量": 500},
            {"日付_dt": pd.Timestamp("2026-12-05"), "商品コード": "A-2", "商品名": "安心のろうそく小（ルーツ専用）", "数量": 700},
            {"日付_dt": pd.Timestamp("2026-12-10"), "商品コード": "B-1", "商品名": "LEDライト（屋内専用）", "数量": 900},
        ])
        top = build_company_bestsellers_top50_from_df(df_bs, top_n=50, months=12)
        self.assertEqual(len(top), 2)
        self.assertEqual(top[0]["name"], "安心のろうそく小")
        self.assertEqual(top[1]["name"], "LEDライト（屋内専用）")

    def test_27_studio_view_save_helpers_end_to_end(self):
        """結合回帰: proposal_studio_view の3保存ヘルパーが NameError なく実ファイル保存＆昇格まで通ること"""
        from views.proposal_studio_view import (
            _promote_my_idea_two_phase_locked,
            _save_ai_idea_interaction,
            _save_rep_ai_ideas_locked,
        )

        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            sync_d = root / "sync"
            sync_d.mkdir()
            paths = {
                "saved_proposals": root / "saved_proposals.json",
                "ai_ideas": root / "ai_generated_ideas.json",
                "rep_ai_ideas": root / "rep_ai_ideas.json",
                "sync_dir": sync_d,
                "share_dir": root / "missing_share",
            }
            atomic_write_json(paths["saved_proposals"], [])
            atomic_write_json(paths["ai_ideas"], [{"idea_id": "AI-01", "title": "テスト案", "likes": [], "comments": []}])
            atomic_write_json(paths["rep_ai_ideas"], {})

            _save_ai_idea_interaction(paths, "AI-01", toggle_like_user="水原", append_comment={"user": "水原", "text": "良い"})
            r_add = _save_rep_ai_ideas_locked(
                paths,
                "水原",
                add_entry={"source_type": "shuffle_gemini", "title": "実結合テスト案", "gemini_answer": "回答本文"},
            )
            mid = r_add["saved_entry"]["my_idea_id"]
            r_prom = _promote_my_idea_two_phase_locked(
                paths,
                owner_staff="水原",
                my_idea_id=mid,
                title="実結合テスト案",
                staff="水原",
                dept="1課",
                memo="テスト",
                push_point="推し",
                channels=["生協"],
            )
            self.assertTrue(r_prom["created"])
            self.assertTrue((sync_d / "ai_generated_ideas.json").is_file())
            self.assertTrue((sync_d / "rep_ai_ideas.json").is_file())
            self.assertTrue((sync_d / "saved_proposals.json").is_file())


if __name__ == "__main__":
    unittest.main()
