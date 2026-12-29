# -*- coding: utf-8 -*-
"""
OEM防災セット＆部材BOMパズル v3（5回壁打ち確定版）の自動テスト。
・Round 3 防災トイレ50回分×1,000セット 実数値検算（A=¥1,113.92 / B=¥932.92 / C=¥1,254.52）
・Round 4 必須・社外秘ホワイトリスト境界テスト 8本全網羅
・過去案最新単価再計算（値上げ・廃盤代替・後継なし・単位変更）
・quote_rev / schedule_rev 2系統同時マージ＆7日超過ゾンビ自動退避
"""
from __future__ import annotations

import copy
import io
import unittest
import zipfile
from datetime import date, timedelta

import openpyxl
from PIL import Image, ImageDraw

from tests.oem_bom_studio_v3_proto import (
    ClientLeakError,
    SET_STANDARD_ITEMS,
    _load_catalog_image_index,
    _parts_index,
    build_client_payload,
    build_default_evidences,
    build_default_master_bundle,
    build_default_proposals,
    build_default_set_plans,
    build_default_single_proposal,
    build_green_shelf_payload,
    build_schedule_board,
    build_set_visual_catalog_payload,
    build_single_catalog_payload,
    calc_bom_plan,
    dhash64,
    generate_three_bom_plans,
    hamming_dist,
    is_duplicate_product_image,
    merge_proposal_patch,
    recalculate_past_proposal,
    render_client_a4_html,
    render_client_excel_bytes,
    render_client_follow_email,
    render_client_zip_bytes,
    render_multi_set_catalog_html,
    render_set_catalog_png_bytes,
    render_single_catalog_html,
    render_single_catalog_png_bytes,
)


class TestOemBomStudioV3Proto(unittest.TestCase):
    def setUp(self) -> None:
        self.mb = build_default_master_bundle()
        self.pmap = _parts_index(self.mb)
        self.evs = build_default_evidences()
        self.deliv = {"mode": "per_carton", "rate": 900.0, "max_cartons_per_truck": 100, "fallback_sets_per_carton": 12}

    # --- Round 3 実数値検算 ---
    def test_round3_exact_math_and_lt_detection(self) -> None:
        plans = generate_three_bom_plans("RCP-TOILET-50", 1000, 1600, 0.35, self.mb)
        base_d = date(2027, 1, 12)  # 火
        fin_d = date(2027, 2, 15)   # 月

        ca = calc_bom_plan(plans["A"]["lines"], 1000, 1600, 60000, "separate", self.deliv, self.pmap, self.evs, fin_d, base_d)
        cb = calc_bom_plan(plans["B"]["lines"], 1000, 1480, 10000, "separate", self.deliv, self.pmap, self.evs, fin_d, base_d)
        cc = calc_bom_plan(plans["C"]["lines"], 1000, 1950, 60000, "separate", self.deliv, self.pmap, self.evs, fin_d, base_d)

        # 原価検算（Round 3 表と完全一致）
        self.assertAlmostEqual(ca["amortized_cost_per_set"], 1113.92, places=2)
        self.assertAlmostEqual(cb["amortized_cost_per_set"], 932.92, places=2)
        self.assertAlmostEqual(cc["amortized_cost_per_set"], 1254.52, places=2)

        # A案は特注箱MOQ買切警告＋発注リミット過去日検知、B案は両方クリア
        self.assertTrue(any(w["is_dedicated"] for w in ca["moq_warnings"]))
        self.assertTrue(ca["schedule_preview"]["is_past_due_order"])
        self.assertFalse(cb["moq_warnings"])
        self.assertFalse(cb["schedule_preview"]["is_past_due_order"])

        # C案のみ10年保存複合試験（combo_required）が一致
        self.assertIn("EV-10YR-TOILET", [e["evidence_id"] for e in cc["matched_evidences"]])
        self.assertNotIn("EV-10YR-TOILET", [e["evidence_id"] for e in ca["matched_evidences"]])
        self.assertNotIn("EV-10YR-TOILET", [e["evidence_id"] for e in cb["matched_evidences"]])

    # --- Round 4 境界テスト① カナリア文字列漏洩テスト ---
    def test_boundary_1_canary_leak_zero_across_all_outputs(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        prop["lost_memo"] = "CANARY_LOST_SECRET"
        prop["plans"]["B"]["lines"].append(
            {
                "line_id": "SP-CAN",
                "is_spot": True,
                "part_id": "SPOT",
                "public_name": "専用オリジナル防災シール",
                "internal_memo": "CANARY_FACTORY_XX",
                "qty_per_set": 1,
                "unit_cost": 987654.0,
                "setup_cost": 77777.0,
                "lead_time_days": 10,
            }
        )
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        payload = build_client_payload(prop, calcs, self.pmap, self.evs)
        html_out = render_client_a4_html(payload)
        subj, body = render_client_follow_email(payload)
        xlsx_bytes = render_client_excel_bytes(payload)
        zip_bytes = render_client_zip_bytes(payload)

        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        xlsx_text = " ".join(
            str(cell.value) for ws in wb.worksheets for row in ws.iter_rows() for cell in row if cell.value is not None
        )
        with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
            zip_names = " ".join(zf.namelist())
            zip_html = zf.read([n for n in zf.namelist() if n.endswith(".html")][0]).decode("utf-8")

        all_out = " ".join([html_out, subj, body, xlsx_text, zip_names, zip_html])
        for canary in ("987654", "77777", "CANARY_LOST_SECRET", "CANARY_FACTORY_XX", "CANARY_TIP_SECRET", "粗利率", "買切", "余剰2,000個"):
            self.assertNotIn(canary, all_out)

    # --- Round 4 境界テスト② スポット部材NGワードブロック ---
    def test_boundary_2_spot_ng_word_blocks_export(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        prop["plans"]["B"]["lines"].append(
            {
                "line_id": "SP-BAD",
                "is_spot": True,
                "part_id": "SPOT",
                "public_name": "化粧箱（〇〇工場 原価45円）",
                "internal_memo": "",
                "qty_per_set": 1,
                "unit_cost": 45.0,
                "setup_cost": 0.0,
                "lead_time_days": 10,
            }
        )
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        with self.assertRaises(ClientLeakError):
            build_client_payload(prop, calcs, self.pmap, self.evs)

    # --- Round 4 境界テスト③ internal_only 試験書遮断 ---
    def test_boundary_3_internal_only_evidence_blocked(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        payload = build_client_payload(prop, calcs, self.pmap, self.evs)
        html_out = render_client_a4_html(payload)
        self.assertNotIn("協力工場 社内品質監査レポート", html_out)
        self.assertNotIn("internal_qc_secret", str(payload["zip_evidence_files"]))

    # --- Round 4 境界テスト④ masked_required 未登録ガード ---
    def test_boundary_4_masked_required_guard(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        # file_ref_masked が空のとき原本がZIPに入らず警告が返る
        payload1 = build_client_payload(prop, calcs, self.pmap, self.evs)
        self.assertTrue(any("黒塗り版未登録" in w for w in payload1["excluded_evidence_warnings"]))
        self.assertNotIn("ev_odor_supplier_raw", str(payload1["zip_evidence_files"]))

        # file_ref_masked を登録すると黒塗り版のみ入る
        evs2 = copy.deepcopy(self.evs)
        for ev in evs2:
            if ev["evidence_id"] == "EV-ODOR-MASKED":
                ev["file_ref_masked"] = "drive://ev_odor_masked_ok.pdf"
        calcs2 = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, evs2)
            for pk, pl in prop["plans"].items()
        }
        payload2 = build_client_payload(prop, calcs2, self.pmap, evs2)
        self.assertTrue(any("ev_odor_masked_ok.pdf" in f["ref"] for f in payload2["zip_evidence_files"]))
        self.assertNotIn("ev_odor_supplier_raw", str(payload2["zip_evidence_files"]))

    # --- Round 4 境界テスト⑤ combo_required 解除テスト ---
    def test_boundary_5_combo_required_evidence_removed_when_bag_downgraded(self) -> None:
        plans = generate_three_bom_plans("RCP-TOILET-50", 1000, 1600, 0.35, self.mb)
        c_lines = copy.deepcopy(plans["C"]["lines"])
        calc_before = calc_bom_plan(c_lines, 1000, 1950, 60000, "separate", self.deliv, self.pmap, self.evs)
        self.assertIn("EV-10YR-TOILET", [e["evidence_id"] for e in calc_before["matched_evidences"]])

        # 高バリア袋→汎用袋へ差し替えた瞬間に10年保存試験が消える
        for ln in c_lines:
            if ln["part_id"] == "PRT-ODOR-BAR":
                ln["part_id"] = "PRT-ODOR-STD"
        calc_after = calc_bom_plan(c_lines, 1000, 1950, 60000, "separate", self.deliv, self.pmap, self.evs)
        self.assertNotIn("EV-10YR-TOILET", [e["evidence_id"] for e in calc_after["matched_evidences"]])

    # --- Round 4 境界テスト⑥ setup_sell_price 独立性＆None拒否 ---
    def test_boundary_6_setup_sell_price_independence_and_none_guard(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        prop["fixed_fee_mode"] = "separate"
        prop["plans"]["A"]["setup_sell_price"] = 80000.0
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        payload = build_client_payload(prop, calcs, self.pmap, self.evs)
        plan_a = next(p for p in payload["plans"] if p["key"] == "A")
        self.assertEqual(plan_a["initial_fee_price"], 80000)

        # None のとき原価50,000へ勝手にフォールバックせず ClientLeakError で停止
        prop["plans"]["A"]["setup_sell_price"] = None
        with self.assertRaises(ClientLeakError):
            build_client_payload(prop, calcs, self.pmap, self.evs)

    # --- Round 4 境界テスト⑦ 特注MOQ買切の社外秘数値遮断 ---
    def test_boundary_7_dedicated_moq_surplus_excluded_from_client_output(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        self.assertTrue(calcs["A"]["moq_warnings"])  # 社内には余剰¥110,000警告が出る
        payload = build_client_payload(prop, calcs, self.pmap, self.evs)
        html_out = render_client_a4_html(payload)
        self.assertNotIn("買切", html_out)
        self.assertNotIn("余剰2,000個", html_out)
        self.assertNotIn("110,000", html_out)

    # --- Round 4 境界テスト⑧ 敬称二重付与防止＆XSSエスケープ ---
    def test_boundary_8_honorific_and_xss_escape(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        prop = copy.deepcopy(props["OEM-202612-001"])
        prop["customer_name"] = "〇〇自治体様"
        prop["title"] = '<script>alert("xss")</script>トイレ'
        calcs = {
            pk: calc_bom_plan(pl["lines"], 1000, pl["sell_price"], pl["setup_sell_price"], "separate", self.deliv, self.pmap, self.evs)
            for pk, pl in prop["plans"].items()
        }
        payload = build_client_payload(prop, calcs, self.pmap, self.evs)
        html_out = render_client_a4_html(payload)
        self.assertIn("〇〇自治体様", html_out)
        self.assertNotIn("〇〇自治体様様", html_out)
        self.assertNotIn("<script>", html_out)
        self.assertIn("&lt;script&gt;", html_out)

    # --- 過去案再計算（廃盤代替＆不変スナップショット） ---
    def test_past_proposal_recalculation_and_deprecated_fallback(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        old_prop = props["OEM-202606-004"]
        before_snap = copy.deepcopy(old_prop["plans"]["B"]["lines"])
        res = recalculate_past_proposal(old_prop, self.pmap)
        # 旧凝固剤X(¥7.5) → 代替 凝固剤S(¥8.0) 等で最新原価が上昇していること
        self.assertGreater(res["latest_cost_per_set"], res["orig_cost_per_set"])
        self.assertTrue(any("代替品" in b for b in res["badges"]))
        # 元スナップショットは不変
        self.assertEqual(old_prop["plans"]["B"]["lines"], before_snap)

    # --- 2系統同時保存（quote_rev vs schedule_rev）＆ 7日超過ゾンビ退避 ---
    def test_two_lane_merge_and_zombie_retirement(self) -> None:
        props = build_default_proposals(self.mb, self.evs)
        pid = "OEM-202611-002"
        q_rev = props[pid]["quote_rev"]
        s_rev = props[pid]["schedule_rev"]

        # 生産管理が schedule_rev を更新した後でも、営業の quote_rev 保存は衝突せず両方残る
        merge_proposal_patch(props, pid, {"status": "in_progress", "lost_memo": ""}, lane="schedule", expected_rev=s_rev)
        merge_proposal_patch(props, pid, {"target_sell_price": 1580}, lane="quote", expected_rev=q_rev)
        self.assertEqual(props[pid]["target_sell_price"], 1580)
        self.assertEqual(props[pid]["schedule_rev"], s_rev + 1)
        self.assertEqual(props[pid]["quote_rev"], q_rev + 1)

        # 7日超過ゾンビ商談の自動退避
        board = build_schedule_board(props)
        self.assertTrue(any(z["proposal_id"] == "OEM-202611-003" for z in board["submission_zombie"]))
        self.assertFalse(any(a["proposal_id"] == "OEM-202611-003" for a in board["submission_active"]))

    # --- 防災セット・グリーン編集ホワイトリスト境界テスト ---
    def test_green_shelf_whitelist_no_secret_fields(self) -> None:
        shelf = build_green_shelf_payload(SET_STANDARD_ITEMS, self.mb["bom_set_catalog"])
        self.assertGreaterEqual(len(shelf), len(SET_STANDARD_ITEMS) + 1)
        forbidden_keys = {"cost", "sell", "stock", "margin", "unit_cost", "setup_cost", "internal_memo"}
        for item in shelf:
            self.assertTrue(forbidden_keys.isdisjoint(item.keys()))
            self.assertIn("public_name", item)

    # --- 防災セット・ビジュアルカタログ動的グリッド＆シークレットドット＆NG遮断 ---
    def test_set_visual_catalog_dynamic_grid_balance_and_secret_guard(self) -> None:
        set_plans = build_default_set_plans()
        # 13点（5列・特長非表示）を検証するためD案を追加
        set_plans["D"] = {
            "key": "D",
            "label": "D案：大型13点フルセット",
            "target_note": "自治体備蓄フル装備",
            "storage_note": "大型防水リュック",
            "items": [
                {
                    "sku": s["sku"],
                    "name": s["name"],
                    "public_name": s["public_name"],
                    "short_feature": s["short_feature"],
                    "cost": float(s["cost"]),
                    "sell": float(s["sell"]),
                    "qty": 1,
                    "is_bom": False,
                    "base_lot": 0,
                    "cat": s["cat"],
                    "bal": s["bal"],
                }
                for s in SET_STANDARD_ITEMS[:13]
            ],
        }
        # A案にBOM自作トイレ（基準ロット1000）を混ぜて小ロット300時の極小オレンジドット検知を確認
        set_plans["A"]["items"].append(
            {
                "sku": "BOM-SET-TOILET50-B",
                "name": "オリジナル防災トイレ50回分",
                "public_name": "オリジナル防災トイレ50回分（白無地箱＋帯）",
                "short_feature": "御社仕様のオリジナル帯対応",
                "cost": 933.0,
                "sell": 1480.0,
                "qty": 1,
                "is_bom": True,
                "base_lot": 1000,
                "cat": "🚽 トイレ",
                "bal": "toilet",
            }
        )
        payload_small = build_set_visual_catalog_payload(set_plans, "A", "〇〇生協", "佐藤", 300, 35.0, 220.0)
        pmap = {p["key"]: p for p in payload_small["plans"]}
        self.assertEqual(pmap["B"]["grid_cols"], 3)
        self.assertTrue(pmap["B"]["show_feature"])
        self.assertEqual(pmap["C"]["grid_cols"], 4)
        self.assertFalse(pmap["C"]["show_feature"])
        self.assertEqual(pmap["D"]["grid_cols"], 5)
        self.assertFalse(pmap["D"]["show_feature"])
        self.assertTrue(pmap["A"]["has_secret_risk_dot"])

        # 5カテゴリバランス＆個別単体売価・原価の完全排除を確認
        a_bal = {b["code"]: b["covered"] for b in pmap["A"]["balance"]}
        self.assertTrue(all(a_bal.values()))
        for card in pmap["A"]["cards"]:
            self.assertTrue({"cost", "sell", "stock", "unit_price"}.isdisjoint(card.keys()))

        # ロット1000に戻すとドットが消える
        payload_ok = build_set_visual_catalog_payload(set_plans, "A", "〇〇生協", "佐藤", 1000, 35.0, 220.0)
        self.assertFalse(next(p for p in payload_ok["plans"] if p["key"] == "A")["has_secret_risk_dot"])

        # NG語混入時は即ブロック
        bad_plans = copy.deepcopy(set_plans)
        bad_plans["B"]["items"][0]["public_name"] = "非常用ライト（〇〇工場 原価120円）"
        with self.assertRaises(ClientLeakError):
            build_set_visual_catalog_payload(bad_plans, "B", "〇〇生協", "佐藤", 500, 35.0, 220.0)

    # --- 1枚カタログPNG＆複数案A4横HTML出力テスト ---
    def test_set_catalog_png_and_multi_set_a4_html_outputs(self) -> None:
        set_plans = build_default_set_plans()
        set_plans["A"]["items"].append(
            {
                "sku": "BOM-SET-TOILET50-B",
                "name": "オリジナル防災トイレ50回分",
                "public_name": "オリジナル防災トイレ50回分（白無地箱＋帯）",
                "short_feature": "御社仕様のオリジナル帯対応",
                "cost": 933.0,
                "sell": 1480.0,
                "qty": 1,
                "is_bom": True,
                "base_lot": 1000,
                "cat": "🚽 トイレ",
                "bal": "toilet",
            }
        )
        payload = build_set_visual_catalog_payload(set_plans, "A", "〇〇法人様", "佐藤", 500, 35.0, 220.0)
        plan_a = next(p for p in payload["plans"] if p["key"] == "A")

        png_bytes = render_set_catalog_png_bytes(plan_a, payload["customer_display"], payload["staff"], payload["lots"])
        self.assertGreater(len(png_bytes), 15000)
        with Image.open(io.BytesIO(png_bytes)) as im:
            self.assertEqual(im.format, "PNG")
            self.assertEqual(im.width, 1200)

        html_out = render_multi_set_catalog_html(payload)
        self.assertIn("190mm", html_out)
        self.assertIn("break-after: page", html_out)
        self.assertIn("✨ オリジナル仕様", html_out)
        self.assertIn("A案：オフィス帰宅困難", html_out)
        self.assertIn("B案：車載コンパクト", html_out)
        self.assertIn("C案：女性・シニア安心", html_out)
        self.assertIn("ADL-006", html_out)
        self.assertIn("ABO-3410", html_out)
        self.assertIn("https://asahi-electro-chemical.com/products/smile-kids/light/adl-006/", html_out)
        self.assertIn("採用アイテム詳細カタログ", html_out)
        self.assertIn("hide-detail-print", html_out)
        # 後半ユニーク詳細カタログにより全3案含めても軽量（900KB未満）に収まること
        self.assertLess(len(html_out.encode("utf-8")), 900_000)
        # 黒ラベル（商品正面）は廃止済み
        self.assertNotIn("商品正面", html_out)
        adl_card = next(c for c in plan_a["cards"] if c.get("sku") == "ADL-006")
        self.assertGreaterEqual(len(adl_card["gallery_b64s"]), 2)
        self.assertNotIn("〇〇法人様様", html_out)
        for secret_word in ("原価", "粗利", "仕入先", "買切"):
            self.assertNotIn(secret_word, html_out)

    # --- 白・淡グレー余白トリム＋64bit dHash重複検知＆画像インデックスJSON検証 ---
    def test_studio_trim_dhash_dedup_and_index_json(self) -> None:
        # 同じ図形でも白余白幅が異なる2枚は重複(True)と判定されること
        im1 = Image.new("RGB", (200, 200), (255, 255, 255))
        d1 = ImageDraw.Draw(im1)
        d1.rectangle([40, 40, 160, 160], fill=(15, 118, 110))
        d1.rectangle([60, 60, 140, 100], fill=(245, 158, 11))

        im2 = Image.new("RGB", (240, 240), (235, 236, 238))  # 淡グレースタジオ背景＋余白違い
        d2 = ImageDraw.Draw(im2)
        d2.rectangle([65, 65, 175, 175], fill=(15, 118, 110))
        d2.rectangle([83, 83, 157, 120], fill=(245, 158, 11))

        im_diff = Image.new("RGB", (200, 200), (255, 255, 255))
        d3 = ImageDraw.Draw(im_diff)
        d3.ellipse([30, 80, 170, 180], fill=(30, 41, 59))
        d3.polygon([(100, 20), (160, 90), (40, 90)], fill=(220, 38, 38))

        self.assertTrue(is_duplicate_product_image(im1, im2))
        self.assertFalse(is_duplicate_product_image(im1, im_diff))
        self.assertLessEqual(hamming_dist(dhash64(im1), dhash64(im2)), 16)

        # バッチ生成済みインデックスJSONが読み込め、重複除去済みusageが返ること
        idx = _load_catalog_image_index()
        self.assertIn("ABO-3410", idx)
        self.assertEqual(len(idx["ABO-3410"]["usage"]), 2)
        self.assertEqual(len(idx["ADH-100"]["usage"]), 0)

    # --- 単品ピックアップ・商品提案カタログ（セット価格なし＆社外秘遮断＆PNG/HTML） ---
    def test_single_pickup_catalog_payload_png_html_and_leak_guard(self) -> None:
        sp = build_default_single_proposal("rain")
        payload = build_single_catalog_payload(sp, "〇〇生協", "水原")
        self.assertEqual(payload["item_count"], 6)
        self.assertNotIn("unit_price", payload)
        self.assertNotIn("total_price", payload)
        for cd in payload["cards"]:
            self.assertTrue({"cost", "sell", "stock", "unit_price"}.isdisjoint(cd.keys()))

        png_bytes = render_single_catalog_png_bytes(payload)
        self.assertGreater(len(png_bytes), 15000)
        with Image.open(io.BytesIO(png_bytes)) as im:
            self.assertEqual(im.format, "PNG")
            self.assertEqual(im.width, 1200)

        html_out = render_single_catalog_html(payload)
        self.assertIn("梅雨・台風・停電対策", html_out)
        self.assertIn("ADL-006", html_out)
        self.assertIn("https://asahi-electro-chemical.com/products/smile-kids/light/adl-006/", html_out)
        self.assertIn("hide-detail-print", html_out)
        self.assertLess(len(html_out.encode("utf-8")), 500_000)
        for secret_word in ("原価", "粗利", "仕入先", "買切", "参考ご提供単価"):
            self.assertNotIn(secret_word, html_out)

        # おすすめ一言メモに社外秘NG語が入ったら即ブロック
        bad_sp = copy.deepcopy(sp)
        bad_sp["items"][0]["rep_note"] = "この商品は粗利45%取れます"
        with self.assertRaises(ClientLeakError):
            build_single_catalog_payload(bad_sp, "〇〇生協", "水原")


if __name__ == "__main__":
    unittest.main()
