# -*- coding: utf-8 -*-
"""
完全無料コンシェルジュ（🧭 3秒ナビ＆AI相談）自動テストスイート
================================================================
Round 4 確定：必須自動テスト10本
  1〜8: 純Pythonユニットテスト（Streamlit不要・1秒以内）
  9〜10: AppTest画面統合テスト（Step 4 で追記）
"""
from __future__ import annotations

import copy
import sys
import unittest
from datetime import date

from core.ai_concierge import (
    ConciergeApplyBundle,
    ConciergeApplyItem,
    apply_candidate_sku_to_drafts,
    build_gemini_bridge_seed,
    evaluate_cross_warnings,
    execute_apply_bundle,
    fuzzy_search_catalog,
    parse_free_memo_slots,
    parse_gemini_response,
    rehydrate_text,
)

SAMPLE_CATALOG = [
    {
        "sku": "ABO-3410",
        "name": "スマイルキッズ LED防滴ランタン（丸型）",
        "cat": "ライト",
        "short_feature": "丸くて明るい防滴LEDライト・単3電池対応",
        "case_qty": 12,
    },
    {
        "sku": "ALA-4308",
        "name": "スマイルキッズ 丸型センサーライト",
        "cat": "ライト",
        "short_feature": "丸くて光る常夜灯・停電自動点灯",
        "case_qty": 24,
    },
    {
        "sku": "ABT-050",
        "name": "非常用抗菌トイレ50回セット（10年保存）",
        "cat": "トイレ",
        "short_feature": "10年保存・抗菌凝固剤・消臭袋付",
        "case_qty": 10,
    },
]

SAMPLE_CUSTOMERS = [
    "生協",
    "関西生協",
    "△△ホームセンター",
    "〇〇自治体",
]


class TestAiConciergeCore(unittest.TestCase):
    """必須テスト 1〜8：純Pythonコア（import streamlit ゼロ保証）"""

    def test_0_pure_python_no_streamlit_import(self):
        # core.ai_concierge 単体で streamlit をインポートしていないことをASTで厳密確認
        import ast
        import core.ai_concierge as mod
        self.assertTrue(hasattr(mod, "route_concierge_turn"))
        with open(mod.__file__, encoding="utf-8") as fh:
            tree = ast.parse(fh.read())
        imported = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    imported.add(alias.name.split(".")[0])
            elif isinstance(node, ast.ImportFrom) and node.module:
                imported.add(node.module.split(".")[0])
        self.assertNotIn("streamlit", imported)

    def test_1_memo_sequential_mask_and_price_roles(self):
        """① 逐次マスキング＆金額役割判定：50回トイレの50を数量に誤認せず、1450円採用/1600円却下を分離"""
        text = "〇〇自治体、50回トイレ1600円は高いって言われた。白無地箱＋帯なら1450円でいけそう。来週火曜までにサンプルと抗菌試験書"
        res = parse_free_memo_slots(
            text,
            SAMPLE_CATALOG,
            customer_names=SAMPLE_CUSTOMERS,
            base_date=date(2026, 12, 31),
        )
        # 50回はスペック語へ退避され、数量スロットは未指定(None)になる
        self.assertIn("50回", res["spec_hints"])
        self.assertIsNone(res["qty_info"]["converted_pcs"])
        # 金額役割判定
        self.assertEqual(res["target_price"], 1450)
        self.assertEqual(res["rejected_price"], 1600)
        self.assertEqual(res["alt_price_choices"], [1450, 1600])
        # 得意先抽出
        self.assertEqual(res["customer"], "〇〇自治体")
        # 仮カードのうち add_deadline に qty 未入力の必須マークが立っていること
        due_cards = [d for d in res["draft_actions"] if d.action_type == "add_deadline"]
        self.assertTrue(len(due_cards) >= 1)
        self.assertIn("qty", due_cards[0].missing_fields)
        self.assertEqual(due_cards[0].fields["target_price"], 1450)
        self.assertEqual(due_cards[0].alt_choices.get("target_price"), [1450, 1600])

    def test_2_relative_dates_negation_and_uncertain(self):
        """② 相対日付・年越し・土日繰上・否定除外・推測オフ"""
        base = date(2026, 12, 31)  # 木曜日（今週月曜=2026-12-28）
        # 来週金曜 = 2027-01-08 / 来月頭 = 2027-01-01(金) / 1/5 = 2027-01-05 / 1/9(土)→1/8(金)前倒し
        r_fri = parse_free_memo_slots("来週金曜までにサンプル提出", SAMPLE_CATALOG, base_date=base)
        self.assertEqual(r_fri["dates"][0]["iso"], "2027-01-08")

        r_head = parse_free_memo_slots("来月頭までに確認", SAMPLE_CATALOG, base_date=base)
        self.assertEqual(r_head["dates"][0]["iso"], "2027-01-01")

        r_nextyr = parse_free_memo_slots("1/5発送で確保", SAMPLE_CATALOG, base_date=base)
        self.assertEqual(r_nextyr["dates"][0]["iso"], "2027-01-05")

        r_wknd = parse_free_memo_slots("1/9までに提出", SAMPLE_CATALOG, base_date=base)
        self.assertEqual(r_wknd["dates"][0]["orig_iso"], "2027-01-09")
        self.assertEqual(r_wknd["dates"][0]["iso"], "2027-01-08")
        self.assertTrue(r_wknd["dates"][0]["shifted"])

        # 否定表現はカード除外
        r_neg = parse_free_memo_slots("来週金曜までに提出。抗菌試験書は不要", SAMPLE_CATALOG, base_date=base)
        self.assertNotIn("check_evidence", [d.action_type for d in r_neg["draft_actions"]])

        # 推測表現は checked_default=False
        r_unc = parse_free_memo_slots("来週金曜までに提出。試験書いるかも", SAMPLE_CATALOG, base_date=base)
        ev_cards = [d for d in r_unc["draft_actions"] if d.action_type == "check_evidence"]
        self.assertEqual(len(ev_cards), 1)
        self.assertFalse(ev_cards[0].checked_default)

    def test_3_synonym_disambiguation_and_case_conv(self):
        """③ 同義語曖昧検索＋複数候補時はケース未換算→SKU確定後に2ケース=24個へ自動換算"""
        text = "丸くて光るやつ2ケース、△△ホームセンターへ確保"
        res = parse_free_memo_slots(
            text,
            SAMPLE_CATALOG,
            customer_names=SAMPLE_CUSTOMERS,
            base_date=date(2026, 12, 31),
        )
        # 2候補以上ヒットして disambiguation に並ぶこと
        self.assertGreaterEqual(len(res["disambiguation"]), 2)
        self.assertIsNone(res["matched_sku_item"])
        # この段階ではケース未換算（qty=None かつ missing_fields に sku と qty が入る）
        rsv = [d for d in res["draft_actions"] if d.action_type == "reserve_stock"][0]
        self.assertIsNone(rsv.fields["qty"])
        self.assertIn("sku", rsv.missing_fields)
        self.assertIn("qty", rsv.missing_fields)
        self.assertEqual(rsv.fields["customer"], "△△ホームセンター")

        # 1タップで ABO-3410（入数12）を確定 → 2ケース = 24個へ自動換算され欠損が消える
        updated = apply_candidate_sku_to_drafts(
            res["draft_actions"],
            sku="ABO-3410",
            item_name="スマイルキッズ LED防滴ランタン（丸型）",
            case_qty=12,
        )
        rsv2 = updated[0]
        self.assertEqual(rsv2.fields["sku"], "ABO-3410")
        self.assertEqual(rsv2.fields["qty"], 24)
        self.assertNotIn("sku", rsv2.missing_fields)
        self.assertNotIn("qty", rsv2.missing_fields)

    def test_4_cross_warnings_priority_cap_and_snooze(self):
        """④ 横断お節介警告：P1〜P4同時ヒット時は上位2件キャップ＆スヌーズで次点繰上"""
        signals = {
            "stockout_risks": [{"sku": "ABO-3410", "name": "LEDランタン", "days_left": 8, "free_stock": 20, "reserved_qty": 50, "has_recent_or_reserved": True}],
            "zombie_prices": [{"id": "Z1", "customer": "関西生協", "sku": "ABO-3410", "cur_margin_pct": 12.0, "margin_drop_pt": 5.5}],
            "stagnant_matches": [{"sku": "ALA-9999", "name": "滞留ライト", "idle_days": 140, "stock_months": 8.0, "cost_delta": -35}],
            "seasonal_peaks": [{"id": "SP1", "label": "防災月間", "months_ahead": 4}],
        }
        vis, ov = evaluate_cross_warnings("dashboard", signals)
        self.assertEqual(len(vis), 2)
        self.assertEqual([w.priority for w in vis], [1, 2])
        self.assertEqual(len(ov), 2)

        # P1(stockout, ABO-3410) をスヌーズ → P2 と P3 が上位2件に繰り上がる
        vis2, ov2 = evaluate_cross_warnings(
            "dashboard",
            signals,
            dismissed_keys={("stockout", "ABO-3410")},
        )
        self.assertEqual(len(vis2), 2)
        self.assertEqual([w.priority for w in vis2], [2, 3])
        self.assertEqual(len(ov2), 1)

    def test_5_bridge_mask_nda_lock_and_leak_block(self):
        """⑤ 柱②安全ブリッジ：nda_strict物理ロック・カナリア値0件漏洩・自由入力NG語ブロック"""
        # 5-1: NDA物理ロック
        nda_blocked, seed_nda = build_gemini_bridge_seed(
            "client_email",
            {"nda_strict": True, "customer_name": "関西生協株式会社", "staff": "水原"},
        )
        self.assertTrue(nda_blocked)
        self.assertIsNone(seed_nda)

        # 5-2: カナリア値（実原価・粗利・仕入先・特値・実売上・実品番）が1文字も出ないこと
        canary_ctx = {
            "nda_strict": False,
            "customer_name": "関西生協株式会社",
            "staff": "水原",
            "item_category_label": "ABO-3410 防滴ランタン",
            "target_sell_price": 1620,
            "target_sets": 1000,
            "issue_tags": ["納期調整"],
            # わざと危険キーを混入
            "unit_cost": 777,
            "supplier_name": "CANARY_FACTORY_SHENZHEN",
            "margin_pct": 41.2,
            "special_price": 888,
            "real_sales_yen": 9999999,
        }
        nda_ok, seed = build_gemini_bridge_seed("client_email", canary_ctx, user_extra_note="納期のご相談です")
        self.assertFalse(nda_ok)
        self.assertIsNotNone(seed)
        assert seed is not None
        self.assertEqual(seed.blocked_reasons, [])
        for canary in ("関西生協", "水原", "ABO-3410", "777", "CANARY_FACTORY_SHENZHEN", "41.2", "888", "9999999"):
            self.assertNotIn(canary, seed.masked_prompt)
        self.assertIn("{{CLIENT_A}}", seed.masked_prompt)

        # 5-3: 自由入力欄へのNG語混入は blocked_reasons で物理ロック
        _, seed_ng = build_gemini_bridge_seed(
            "ideation",
            canary_ctx,
            user_extra_note="〇〇工場 原価420円 / 090-1234-5678 に確認済",
        )
        assert seed_ng is not None
        self.assertIn("工場", seed_ng.blocked_reasons)
        self.assertIn("原価", seed_ng.blocked_reasons)
        self.assertIn("電話番号", seed_ng.blocked_reasons)

    def test_6_rehydrate_brackets_and_honorific_dedup(self):
        """⑥ 復元＆敬称重複除去：CLIENT_1/CLIENT_10部分一致防止・括弧揺れ吸収・敬称単一化"""
        mask_map = {
            "CLIENT_1": {"base": "関西生協", "honorific": "様", "is_client": True},
            "CLIENT_10": {"base": "大阪防災商事", "honorific": "御中", "is_client": True},
            "STAFF_A": {"base": "水原", "honorific": "", "is_client": False},
        }
        raw = "【CLIENT_10】様へご案内。CLIENT_1様様および{{CLIENT_1}} 御中様への提案担当はSTAFF_Aです。"
        out = rehydrate_text(raw, mask_map)
        self.assertIn("大阪防災商事御中へご案内", out)
        self.assertIn("関西生協様および関西生協様への提案担当は水原です", out)
        for leftover in ("CLIENT_1", "CLIENT_10", "STAFF_A", "様様", "御中様", "{{", "}}", "【", "】"):
            self.assertNotIn(leftover, out)

    def test_7_three_stage_tolerant_parser(self):
        """⑦ 3段寛容パーサー：3モード×3段階（固定タグ/Markdown/自由文）全9通りで例外ゼロ"""
        mm = {"CLIENT_A": {"base": "関西生協", "honorific": "様", "is_client": True}, "STAFF_A": {"base": "水原", "honorific": "", "is_client": False}}

        # ideation: Stage 1 / 2 / 3
        p_id1 = parse_gemini_response("===案1===\nタイトル: 玄関防災セット\n想定販路: 生協\nキャッチコピー: 5秒で持ち出せる\n===案2===\nタイトル: 車載防災\n想定販路: 法人", "ideation", mm)
        self.assertEqual(p_id1["parse_stage"], 1)
        self.assertEqual(len(p_id1["items"]), 2)

        p_id2 = parse_gemini_response("## 案1 玄関ライト\nすぐ使える設計です\n## 案2 停電トイレ\n10年保存です", "ideation", mm)
        self.assertEqual(p_id2["parse_stage"], 2)
        self.assertEqual(len(p_id2["items"]), 2)

        p_id3 = parse_gemini_response("{{CLIENT_A}}様向けにはコンパクト構成がおすすめです。", "ideation", mm)
        self.assertEqual(p_id3["parse_stage"], 3)
        self.assertIn("関西生協様", p_id3["items"][0]["body"])

        # client_email: Stage 1 / 2 / 3
        p_em1 = parse_gemini_response("===メール===\n件名: ご提案の件\n本文:\n{{CLIENT_A}}様\n担当の{{STAFF_A}}です。\n===END===", "client_email", mm)
        self.assertEqual(p_em1["parse_stage"], 1)
        self.assertEqual(p_em1["items"][0]["subject"], "ご提案の件")
        self.assertIn("水原", p_em1["items"][0]["body"])

        p_em2 = parse_gemini_response("件名：納期調整のお願い\n{{CLIENT_A}}様、お世話になっております。", "client_email", mm)
        self.assertEqual(p_em2["parse_stage"], 2)
        self.assertEqual(p_em2["items"][0]["subject"], "納期調整のお願い")

        p_em3 = parse_gemini_response("いつもお世話になっております。{{CLIENT_A}}様へお送りします。", "client_email", mm)
        self.assertEqual(p_em3["parse_stage"], 3)
        self.assertIn("関西生協様", p_em3["items"][0]["body"])

        # copywriting: Stage 1 / 2 / 3
        p_cp1 = parse_gemini_response("===コピー一覧===\n1. 10年安心の備え\n2. 省スペースで導入ラクラク", "copywriting", mm)
        self.assertEqual(p_cp1["parse_stage"], 1)
        self.assertEqual(len(p_cp1["items"]), 2)

        p_cp2 = parse_gemini_response("- 家族を守る光\n- 停電時も自動点灯", "copywriting", mm)
        self.assertEqual(p_cp2["parse_stage"], 2)
        self.assertEqual(len(p_cp2["items"]), 2)

        p_cp3 = parse_gemini_response("停電の夜もすぐに見つかる安心のランタンです。", "copywriting", mm)
        self.assertEqual(p_cp3["parse_stage"], 3)
        self.assertEqual(len(p_cp3["items"]), 1)

    def test_8_apply_bundle_partial_failure_and_idempotent(self):
        """⑧ 非破壊Apply＆部分失敗分離＆bundle_id冪等ガード"""
        applied_log: list[str] = []
        should_fail = {"flag": True}

        def _ok(item: ConciergeApplyItem) -> None:
            applied_log.append(item.draft_id)

        def _flaky(item: ConciergeApplyItem) -> None:
            if should_fail["flag"]:
                raise ValueError("数量が未入力です")
            applied_log.append(item.draft_id)

        bundle = ConciergeApplyBundle(
            bundle_id="bnd_test_001",
            screen_key="oem_parts",
            created_at="2026-12-31T10:00:00",
            items=[
                ConciergeApplyItem(draft_id="d1", action_type="add_tip", target_app="oem_studio", fields={"tip": "A"}),
                ConciergeApplyItem(draft_id="d2", action_type="add_deadline", target_app="oem_studio", fields={"due": "2027-01-08"}),
                ConciergeApplyItem(draft_id="d3", action_type="reserve_stock", target_app="ops_counter", fields={"qty": None}),
            ],
        )
        applied_bundles: list[str] = []
        applied_drafts: set[str] = set()
        handlers = {"add_tip": _ok, "add_deadline": _ok, "reserve_stock": _flaky}

        # 1回目：3件中2件成功・1件失敗
        rep1 = execute_apply_bundle(bundle, handlers, applied_bundles, applied_drafts)
        self.assertFalse(rep1.skipped_duplicate)
        self.assertEqual(len(rep1.applied_items), 2)
        self.assertEqual(len(rep1.failed_items), 1)
        self.assertEqual(rep1.failed_items[0].item.draft_id, "d3")
        self.assertEqual(applied_log, ["d1", "d2"])
        self.assertEqual(applied_bundles, [])  # 全件成功していないので完了登録されない

        # 2回目（失敗分だけ修正して再挑戦）：d1/d2 はスキップされ、d3 のみ適用！2重登録ゼロ
        should_fail["flag"] = False
        rep2 = execute_apply_bundle(bundle, handlers, applied_bundles, applied_drafts)
        self.assertFalse(rep2.skipped_duplicate)
        self.assertEqual([x.draft_id for x in rep2.applied_items], ["d3"])
        self.assertEqual(len(rep2.failed_items), 0)
        self.assertEqual(applied_log, ["d1", "d2", "d3"])
        self.assertIn("bnd_test_001", applied_bundles)

        # 3回目（ブラウザ更新等での再送）：bundle_id 冪等ガードで完全スキップ
        rep3 = execute_apply_bundle(bundle, handlers, applied_bundles, applied_drafts)
        self.assertTrue(rep3.skipped_duplicate)
        self.assertEqual(applied_log, ["d1", "d2", "d3"])


class TestAiConciergeAppIntegration(unittest.TestCase):
    """必須テスト 9〜10：実Streamlit画面（AppTest）統合テスト"""

    def test_9_apptest_oem_concierge_drilldown_and_apply(self):
        """⑨ OEMパズル v3：コンシェルジュ2往復（診断→白無地箱＋帯試算）→元画面へ安全Apply＆ゾンビ防止"""
        from pathlib import Path
        from streamlit.testing.v1 import AppTest

        at = AppTest.from_file(str(Path(__file__).resolve().parent / "oem_bom_studio_v3_proto.py"), default_timeout=25)
        at.run()
        self.assertFalse(at.exception, f"初期起動エラー: {at.exception}")

        # 初期状態：A案に PRT-BOX-OEM が含まれている（A案へ切替して赤帯・MOQ買切状態の動的チップを確認）
        props_copy = copy.deepcopy(at.session_state["oem3_proposals"])
        pid = at.session_state["oem3_active_prop_id"]
        a_pids_before = [l.get("part_id") for l in props_copy[pid]["plans"]["A"]["lines"]]
        self.assertIn("PRT-BOX-OEM", a_pids_before)
        props_copy[pid]["active_plan_key"] = "A"
        at.session_state["oem3_proposals"] = props_copy
        at.session_state["oem3_cart_ver"] = int(at.session_state["oem3_cart_ver"]) + 1
        at.run()
        self.assertFalse(at.exception, f"A案切替エラー: {at.exception}")

        # 1往復目：動的チップ「🔥 原価・納期を一発改善する」押下
        improve_btns = [b for b in at.button if "原価・納期を一発改善" in b.label]
        self.assertTrue(improve_btns, "動的チップ『🔥 原価・納期を一発改善する』が表示されていません")
        improve_btns[0].click().run()
        self.assertFalse(at.exception, f"1往復目エラー: {at.exception}")
        # 1回消費トリガーが pop 済でゾンビ化しないこと
        self.assertNotIn("_cng_open_req", at.session_state)

        # 2往復目：ダイアログ内の「⚡ 白無地箱＋帯へ差替試算」押下
        swap_btns = [b for b in at.button if "白無地箱＋帯へ差替試算" in b.label]
        self.assertTrue(swap_btns, "2往復目チップ『⚡ 白無地箱＋帯へ差替試算』が表示されていません")
        swap_btns[0].click().run()
        self.assertFalse(at.exception, f"2往復目エラー: {at.exception}")

        # 3往復目：Applyボタン押下で元画面のA案BOMへ反映
        apply_btns = [b for b in at.button if "元画面へ反映" in b.label]
        self.assertTrue(apply_btns, "Applyボタンが表示されていません")
        self.assertFalse(apply_btns[0].disabled)
        apply_btns[0].click().run()
        self.assertFalse(at.exception, f"Apply反映エラー: {at.exception}")

        prop_after = at.session_state["oem3_proposals"][at.session_state["oem3_active_prop_id"]]
        a_pids_after = [l.get("part_id") for l in prop_after["plans"]["A"]["lines"]]
        self.assertIn("PRT-BOX-WHT", a_pids_after)
        self.assertIn("PRT-OBI-OEM", a_pids_after)
        self.assertNotIn("PRT-BOX-OEM", a_pids_after)

    def test_10_apptest_quick_counter_line_memo_reserve(self):
        """⑩ 電話口3秒即答＆確保カレンダー：在庫照会→確保予約カード→元画面カレンダーへ安全追加"""
        from pathlib import Path
        from streamlit.testing.v1 import AppTest

        at = AppTest.from_file(str(Path(__file__).resolve().parent / "quick_counter_calendar_proto.py"), default_timeout=25)
        at.run()
        self.assertFalse(at.exception, f"初期起動エラー: {at.exception}")
        before_cnt = len(at.session_state["qc3_reservations"])

        # 1往復目：「📝 LINEから確保予約」チップを押下してダイアログ起動
        memo_btns = [b for b in at.button if "LINEから確保予約" in b.label]
        self.assertTrue(memo_btns, "LINEから確保予約チップが見つかりません")
        memo_btns[0].click().run()
        self.assertFalse(at.exception, f"ダイアログ起動エラー: {at.exception}")

        # 2往復目：LINE雑メモを送信（ABO-3410 は1ケース24入 → 2ケース=48個へ自動換算）
        q_inputs = [ti for ti in at.text_input if "雑メモ" in ti.label]
        self.assertTrue(q_inputs, "ダイアログ内の自由入力欄が見つかりません")
        q_inputs[0].set_value("来週金曜にテスト防災生協へABO-3410を2ケース確保しといて")
        submit_btns = [b for b in at.button if b.label == "送信"]
        self.assertTrue(submit_btns, "送信ボタンが見つかりません")
        submit_btns[0].click().run()
        self.assertFalse(at.exception, f"雑メモ解析エラー: {at.exception}")

        # 全必須項目が自動充足され、Applyボタンが有効化されていること → 押下でカレンダーへ反映
        apply_btns = [b for b in at.button if "元画面へ反映" in b.label]
        self.assertTrue(apply_btns, "Applyボタンが見つかりません")
        self.assertFalse(apply_btns[0].disabled, "自動抽出後にApplyボタンが無効のままです")
        apply_btns[0].click().run()
        self.assertFalse(at.exception, f"確保予約Applyエラー: {at.exception}")

        after_list = at.session_state["qc3_reservations"]
        self.assertEqual(len(after_list), before_cnt + 1)
        self.assertEqual(after_list[-1]["customer"], "テスト防災生協")
        self.assertEqual(after_list[-1]["sku"], "ABO-3410")
        self.assertEqual(after_list[-1]["qty"], 48)


if __name__ == "__main__":
    unittest.main()
