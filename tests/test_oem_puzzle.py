# -*- coding: utf-8 -*-
"""
OEM防災セット＆部材組み合わせパズル 自動テスト（100%ダミーデータ専用）
- 実マスター・実在庫CSV・認証情報には一切アクセスしない。
- 一時ディレクトリ上でダミーの order_r.xlsx / ロジザードCSV / 在庫確保.xlsx / b2b_orders_cache.json
  を生成し、実データ読込アダプター・99999除外ガード・フリー在庫計算・部材BOM計算・
  A/B差し替え差額試算・セットパズル連携・社外Excel生成を網羅検証する。
"""
import io
import json
import os
import tempfile
import unittest

import openpyxl

from core.oem_calc import (
    DEFAULT_PROPOSAL_META,
    DEFAULT_SPEC_EVIDENCE_SEED,
    calc_set_metrics_pro,
    collect_plan_evidences,
    is_evidence_stale,
    match_tender_requirements,
    normalize_evidence_rec,
)
from core.oem_data_loader import (
    DUMMY_CATALOG,
    DUMMY_COMPANIES,
    apply_set_comparison_qty_edits,
    build_company_price_cache,
    build_real_oem_dataset,
    calc_set_metrics,
    check_cloud_real_data_policy,
    classify_item_category,
    extract_drive_creds_from_mapping,
    extract_oem_password_from_mapping,
    get_company_unit_price,
    load_free_stock_map,
    load_json_safe,
    load_order_r_for_oem,
    make_duplicated_set_plan,
    parse_oem_set_natural_text,
    save_json_safe,
    save_record_with_rev_lock,
    select_oem_drive_targets,
    verify_oem_password,
)
from core.oem_export import (
    build_a4_proposal_html,
    build_client_proposal_excel_bytes,
    build_followup_email_texts,
    build_multi_plan_excel_bytes,
    build_ringi_draft_text,
    build_submission_zip_bytes,
)
from core.oem_parts_logic import (
    DEFAULT_BOM_PLANS,
    DEFAULT_DUMMY_PARTS,
    bom_plan_to_catalog_item,
    build_bom_client_excel_bytes,
    calc_bom_metrics,
    compute_auto_qty,
    make_duplicated_bom_plan,
    parse_natural_bom_text,
    simulate_part_swap_delta,
)


def _create_dummy_order_r_xlsx(path: str):
    wb = openpyxl.Workbook()
    # 新原価
    ws_cost = wb.active
    ws_cost.title = "新原価"
    ws_cost.append(["商品コード", "原価", "備考", "下限単価"])
    ws_cost.append(["TST-3050", 1200, "", 2200])
    ws_cost.append(["TST-9999", 0, "", 99999])  # 99999異常単価＆原価0のガード検証用
    ws_cost.append(["TST-LT01", 400, "", 750])

    # item
    ws_item = wb.create_sheet("item")
    hdr_item = [f"c{i}" for i in range(18)]
    ws_item.append(hdr_item)
    r1 = [""] * 18
    r1[1] = "TST-3050"
    r1[4] = "TST-3050"
    r1[5] = "【防災】緊急トイレ50回分 10年保存"
    r1[8] = 2200
    r1[9] = 3500
    r1[14] = "4900000003050"
    r1[16] = 1200
    ws_item.append(r1)

    r2 = [""] * 18
    r2[1] = "TST-9999"
    r2[4] = "TST-9999"
    r2[5] = "未確定テスト商品"
    r2[8] = 99999
    r2[9] = 99999
    r2[16] = 0
    ws_item.append(r2)

    r3 = [""] * 18
    r3[1] = "TST-LT01"
    r3[4] = "TST-LT01"
    r3[5] = "LED懐中電灯テスト"
    r3[8] = 750
    r3[9] = 1200
    r3[16] = 400
    ws_item.append(r3)

    # 加盟店価格（14列以上）
    ws_mem = wb.create_sheet("加盟店価格")
    ws_mem.append([f"m{i}" for i in range(15)])
    rm = [""] * 15
    rm[3] = "TST-3050"
    rm[4] = "TST-3050"
    rm[9] = 1950  # 得意先特値
    rm[12] = "ダミー商事株式会社"
    rm[13] = 2200
    ws_mem.append(rm)

    # ランク価格
    ws_rk = wb.create_sheet("ランク価格")
    ws_rk.append(["ランク名", "商品番号", "ロット単価"])
    ws_rk.append(["1.1倍", "TST-LT01", 820])
    ws_rk.append(["1.1倍", "TST-9999", 99999])  # 除外されるべき

    # 注文者会社名
    ws_cust = wb.create_sheet("注文者会社名")
    ws_cust.append(["注文者会社名", "加盟店ランク"])
    ws_cust.append(["ダミー商事株式会社", "1.1倍"])
    ws_cust.append(["テスト防災株式会社", "1.2倍"])

    wb.save(path)


def _create_dummy_logizard_csv(path: str, warehouse_id: int, warehouse_name: str, rows: list[tuple[str, str, int]]):
    lines = ["商品ID,商品名,倉庫ID,倉庫名,品質区分ID,品質区分,在庫数(引当数を含む),出荷予定数,出荷可能数,入荷予定数,出庫禁止数"]
    for sku, name, avail in rows:
        lines.append(f"{sku},{name},{warehouse_id},{warehouse_name},1,良品,{avail},0,{avail},0,0")
    with open(path, "w", encoding="utf-8-sig", newline="\n") as f:
        f.write("\n".join(lines) + "\n")


class TestOemDataLoader(unittest.TestCase):
    def test_dummy_fallback_when_no_files(self):
        with tempfile.TemporaryDirectory() as td:
            ds = build_real_oem_dataset(search_dirs=[td])
            self.assertEqual(ds["source"], "dummy")
            self.assertEqual(len(ds["catalog"]), len(DUMMY_CATALOG))
            self.assertEqual(len(ds["companies"]), len(DUMMY_COMPANIES))

    def test_real_adapter_parsing_and_guards(self):
        with tempfile.TemporaryDirectory() as td:
            order_r = os.path.join(td, "order_r（マスター）.xlsx")
            _create_dummy_order_r_xlsx(order_r)

            ao_csv = os.path.join(td, "20261225_ロジザード在庫_青山.csv")
            ng_csv = os.path.join(td, "20261225_ロジザード在庫_名古屋.csv")
            _create_dummy_logizard_csv(ao_csv, 1, "青山", [("TST-3050", "緊急トイレ50回分", 120), ("TST-LT01", "LED懐中電灯", 50)])
            _create_dummy_logizard_csv(ng_csv, 2, "名古屋", [("TST-3050", "緊急トイレ50回分", 80)])

            # 在庫確保.xlsx（弥生確保：TST-3050を30個確保）
            kk_path = os.path.join(td, "在庫確保.xlsx")
            wb_k = openpyxl.Workbook()
            ws_k = wb_k.active
            ws_k.append(["商品コード", "商品名/摘要", "受注残数"])
            ws_k.append(["TST-3050", "緊急トイレ50回分", 30])
            wb_k.save(kk_path)

            # b2b_orders_cache.json（スマレジ在庫確保ID=17：TST-3050を20個確保）
            b2b_path = os.path.join(td, "b2b_orders_cache.json")
            with open(b2b_path, "w", encoding="utf-8") as f:
                json.dump({
                    "orders": [
                        {
                            "order_status": "17",
                            "order_status_name": "在庫確保",
                            "group_order_type": "0",
                            "commit_date": "",
                            "order_details": [{"product_code": "TST-3050", "quantity": 20}],
                        }
                    ]
                }, f)

            parsed = load_order_r_for_oem(order_r)
            self.assertEqual(parsed["cost_dict"]["TST-3050"], 1200)
            self.assertNotIn("TST-9999", parsed["default_min_map"])  # 99999は除外
            self.assertNotIn(("TST-9999", "1.1倍"), parsed["rank_price_map"])
            self.assertEqual(parsed["rank_price_map"][("TST-LT01", "1.1倍")], 820)

            stock_map, diag = load_free_stock_map(ao_csv, ng_csv, kk_path, b2b_path)
            self.assertTrue(diag["loaded"])
            # 青山120 + 名古屋80 - 弥生30 - スマレジ20 = 150
            self.assertEqual(stock_map["TST-3050"], 150)
            self.assertEqual(stock_map["TST-LT01"], 50)

            ds = build_real_oem_dataset(search_dirs=[td])
            self.assertEqual(ds["source"], "real")
            cmap = {x["sku"]: x for x in ds["catalog"]}
            self.assertEqual(cmap["TST-3050"]["stock"], 150)
            self.assertEqual(cmap["TST-3050"]["cat"], "hygiene")
            self.assertTrue(cmap["TST-9999"]["cost_unconfirmed"])
            self.assertTrue(cmap["TST-9999"]["price_unconfirmed"])

            # 得意先特値・ランク価格の優先順位検証
            comp_dummy = next(c for c in ds["companies"] if c["name"] == "ダミー商事株式会社")
            p_sp, basis_sp = get_company_unit_price(cmap["TST-3050"], comp_dummy, ds["rank_price_map"])
            self.assertEqual((p_sp, basis_sp), (1950, "特値"))
            p_rk, basis_rk = get_company_unit_price(cmap["TST-LT01"], comp_dummy, ds["rank_price_map"])
            self.assertEqual((p_rk, basis_rk), (820, "ランク(1.1倍)"))
            p_un, basis_un = get_company_unit_price(cmap["TST-9999"], comp_dummy, ds["rank_price_map"])
            self.assertEqual((p_un, basis_un), (0, "単価未確定"))

            # calc_set_metrics で未確定アイテム検知＆在庫不足検知が働くこと
            test_set = {
                "id": "S1",
                "name": "テストセット",
                "pack_cost": 100,
                "labor_cost": 50,
                "ship_cost": 300,
                "shipping_included": True,
                "price_mode": "company_stack",
                "items": [{"sku": "TST-3050", "qty": 1}, {"sku": "TST-9999", "qty": 1}],
            }
            m = calc_set_metrics(test_set, comp_dummy, cmap, order_qty=200, rank_price_map=ds["rank_price_map"])
            self.assertEqual(len(m["unconfirmed_items"]), 1)
            self.assertEqual(m["unconfirmed_items"][0]["sku"], "TST-9999")
            self.assertEqual(len(m["shortages"]), 2)
            short_by_name = {s["name"]: s["short"] for s in m["shortages"]}
            self.assertEqual(short_by_name["緊急トイレ50回分 10年保存"], 50)
            self.assertEqual(short_by_name["未確定テスト商品"], 200)

    def test_category_classification_and_json_persistence(self):
        self.assertEqual(classify_item_category("ABO-3050", "災害時の緊急トイレ50回分"), "hygiene")
        self.assertEqual(classify_item_category("ASL-3302", "防雨LEDセンサーライト"), "light")
        self.assertEqual(classify_item_category("DMY-001", "アルミ防寒ブランケット"), "warmth")
        self.assertEqual(classify_item_category("KDH-001", "車脱出用ハンマー"), "security")
        self.assertEqual(classify_item_category("FD-01", "5年保存水500ml"), "food")
        self.assertEqual(classify_item_category("ETC-01", "一般文具クリップ"), "other")

        with tempfile.TemporaryDirectory() as td:
            jp = os.path.join(td, "sub", "test.json")
            self.assertTrue(save_json_safe(jp, {"ok": [1, 2, 3]}))
            self.assertEqual(load_json_safe(jp, {}), {"ok": [1, 2, 3]})


class TestOemPartsLogic(unittest.TestCase):
    def setUp(self):
        self.parts_map = {p["id"]: p for p in DEFAULT_DUMMY_PARTS}

    def test_auto_qty_scaling(self):
        self.assertEqual(compute_auto_qty("per_use", 50), 50)
        self.assertEqual(compute_auto_qty("per_10_uses", 50), 5)
        self.assertEqual(compute_auto_qty("per_10_uses", 15), 2)
        self.assertEqual(compute_auto_qty("fixed", 50), 1)
        self.assertEqual(compute_auto_qty("per_use", 50, qty_override=42), 42)

    def test_bom_metrics_and_swap_delta(self):
        plan_a = DEFAULT_BOM_PLANS[0]  # 50回高品質: 凝固剤A(18)*50 + 袋A(14)*50 + 防臭A(28)*5 + 箱(155) + 取説(14) + 工賃(85) + 物流(45)
        bm_a = calc_bom_metrics(plan_a, self.parts_map)
        expected_cost = 18 * 50 + 14 * 50 + 28 * 5 + 155 + 14 + 85 + 45
        self.assertAlmostEqual(bm_a["unit_cost_total"], expected_cost, places=1)
        self.assertGreater(bm_a["sell_price"], bm_a["unit_cost_total"])
        self.assertGreaterEqual(bm_a["margin_pct"], 34.0)

        # 凝固剤A(¥18) → 凝固剤B(¥12) に差し替えると 50回分で -¥300/個
        delta = simulate_part_swap_delta(plan_a, self.parts_map, 0, "PT-COAG-B", lot_qty=500)
        self.assertAlmostEqual(delta["delta_unit_cost"], -300.0, places=1)
        self.assertEqual(delta["delta_lot_cost"], -150000)

    def test_bom_to_set_catalog_and_client_excel_hides_costs(self):
        plan_b = DEFAULT_BOM_PLANS[1]
        bm_b = calc_bom_metrics(plan_b, self.parts_map)
        cat_item = bom_plan_to_catalog_item(plan_b, bm_b)
        self.assertTrue(cat_item["is_bom_built"])
        self.assertEqual(cat_item["cost"], bm_b["unit_cost_int"])
        self.assertEqual(cat_item["std_price"], bm_b["sell_price"])

        # 防災セットパズル側でそのまま計算できること
        u_p, basis = get_company_unit_price(cat_item, DUMMY_COMPANIES[1])
        self.assertEqual((u_p, basis), (bm_b["sell_price"], "部材自作"))

        # 社外提出Excelに「原価」「工賃」「物流」等の社内項目が漏れないこと
        xlsx_bytes = build_bom_client_excel_bytes(plan_b, bm_b, "ダミー物産株式会社")
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        ws = wb.active
        all_texts = " ".join(str(v) for row in ws.iter_rows(values_only=True) for v in row if v is not None)
        self.assertIn("ダミー物産株式会社", all_texts)
        self.assertIn("凝固剤B", all_texts)
        self.assertNotIn("工賃", all_texts)
        self.assertNotIn("原価", all_texts)
        self.assertNotIn("粗利", all_texts)


class TestOemCloudDriveAndSecurity(unittest.TestCase):
    def test_cloud_real_data_policy_blocks_without_password(self):
        self.assertEqual(check_cloud_real_data_policy(True, False, ""), "local_real")
        self.assertEqual(check_cloud_real_data_policy(True, True, ""), "local_real")
        self.assertEqual(check_cloud_real_data_policy(False, False, ""), "dummy_only")
        # クラウドにDrive設定があってもOEM_APP_PASSWORD未設定なら必ずブロック！
        self.assertEqual(check_cloud_real_data_policy(False, True, ""), "cloud_blocked_no_password")
        self.assertEqual(check_cloud_real_data_policy(False, True, "   "), "cloud_blocked_no_password")
        # パスワード設定済みなら認証必須モード
        self.assertEqual(check_cloud_real_data_policy(False, True, "secret123"), "cloud_require_password")

    def test_extract_drive_creds_and_password(self):
        info1, fid1 = extract_drive_creds_from_mapping({
            "folder_id": "FLD_1",
            "gcp_service_account_json": json.dumps({"client_email": "a@example.com"}),
        })
        self.assertEqual(fid1, "FLD_1")
        self.assertEqual(info1["client_email"], "a@example.com")

        info2, fid2 = extract_drive_creds_from_mapping({
            "folder_id": "FLD_2",
            "gcp_service_account": {"client_email": "b@example.com"},
        })
        self.assertEqual(fid2, "FLD_2")
        self.assertEqual(info2["client_email"], "b@example.com")

        self.assertEqual(extract_oem_password_from_mapping({"OEM_APP_PASSWORD": "pw1"}, {}), "pw1")
        self.assertEqual(extract_oem_password_from_mapping({"OEM_APP_PASSWORD": "pw1"}, {"OEM_APP_PASSWORD": "pw_env"}), "pw_env")
        self.assertTrue(verify_oem_password("pw1", "pw1"))
        self.assertFalse(verify_oem_password("wrong", "pw1"))
        self.assertFalse(verify_oem_password("", ""))

    def test_select_oem_drive_targets_picks_latest_minimal_5_only(self):
        items = [
            {"id": "pq", "name": "sales_cache.parquet", "mimeType": "application/octet-stream", "modifiedTime": "2026-12-25T10:00:00Z"},
            {"id": "yy", "name": "yayoi_202612.csv", "mimeType": "text/csv", "modifiedTime": "2026-12-25T10:00:00Z"},
            {"id": "hv", "name": "自動見積書原紙.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "modifiedTime": "2026-12-25T10:00:00Z"},
            {"id": "or1", "name": "order_r_old.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "modifiedTime": "2026-12-20T00:00:00Z"},
            {"id": "or2", "name": "order_r（マスター）", "mimeType": "application/vnd.google-apps.spreadsheet", "modifiedTime": "2026-12-25T08:00:00Z"},
            {"id": "ao1", "name": "20261224_ロジザード在庫_青山.csv", "mimeType": "text/csv", "modifiedTime": "2026-12-24T08:00:00Z"},
            {"id": "ao2", "name": "20261225_ロジザード在庫_青山.csv", "mimeType": "text/csv", "modifiedTime": "2026-12-25T08:00:00Z"},
            {"id": "ng1", "name": "20261225_ロジザード在庫_名古屋.csv", "mimeType": "text/csv", "modifiedTime": "2026-12-25T08:00:00Z"},
            {"id": "kk1", "name": "在庫確保.xlsx", "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "modifiedTime": "2026-12-25T07:00:00Z"},
            {"id": "b2b", "name": "b2b_orders_cache.json", "mimeType": "application/json", "modifiedTime": "2026-12-25T09:00:00Z"},
        ]
        selected = select_oem_drive_targets(items)
        self.assertEqual(selected["order_r"]["id"], "or2")
        self.assertEqual(selected["logi_aoyama"]["id"], "ao2")
        self.assertEqual(selected["logi_nagoya"]["id"], "ng1")
        self.assertEqual(selected["kakuho"]["id"], "kk1")
        self.assertEqual(selected["b2b_cache"]["id"], "b2b")


class TestOemNaturalInputAndPlanCompare(unittest.TestCase):
    def test_parse_oem_set_natural_text_and_duplicate(self):
        res = parse_oem_set_natural_text(
            "ダミー物産 予算4500円 250セット DMY-LT02 1個、DMY-HY01 2個",
            DUMMY_CATALOG,
            DUMMY_COMPANIES,
        )
        self.assertEqual(res["company_id"], "COMP-A")
        self.assertEqual(res["budget"], 4500)
        self.assertEqual(res["order_qty"], 250)
        qty_map = {x["sku"]: x["qty"] for x in res["items"]}
        self.assertEqual(qty_map.get("DMY-LT02"), 1)
        self.assertEqual(qty_map.get("DMY-HY01"), 2)

        # 個数なし・品番なしの日本語キーワード＆「予算」なしの金額でもヒットすること
        res_jp = parse_oem_set_natural_text(
            "3000円 ランタン、ブランケット、簡易トイレ",
            DUMMY_CATALOG,
            DUMMY_COMPANIES,
        )
        self.assertEqual(res_jp["budget"], 3000)
        jp_skus = {x["sku"] for x in res_jp["items"]}
        self.assertIn("DMY-LT03", jp_skus)  # ソーラー＆手回し充電ランタン（一意ヒット）
        self.assertIn("DMY-WM01", jp_skus)  # 静音アルミ防寒ブランケット（一意ヒット）
        # 「簡易トイレ」は10回分/30回分の2件あるため候補選択(variant_choices)に出ること
        self.assertTrue(any("DMY-HY01" in vc["candidates"] for vc in res_jp["variant_choices"]))

        src = {
            "id": "SET-1",
            "name": "A案：標準防災セット",
            "tags": ["在宅用"],
            "items": [{"sku": "DMY-LT02", "qty": 1}],
        }
        dup = make_duplicated_set_plan(src, [src])
        self.assertTrue(dup["name"].startswith("B案："))
        self.assertNotEqual(dup["id"], src["id"])
        self.assertEqual(dup["items"], src["items"])

        # 見比べ表での個数変更（0で削除、1→3で変更、未収録→2で追加）
        sets_pair = [
            {"id": "A", "name": "A案", "items": [{"sku": "DMY-LT02", "qty": 1}, {"sku": "DMY-HY01", "qty": 1}]},
            {"id": "B", "name": "B案", "items": [{"sku": "DMY-LT02", "qty": 1}]},
        ]
        changed = apply_set_comparison_qty_edits(
            sets_pair,
            {"A案": "A", "B案": "B"},
            [
                {"品番": "DMY-LT02", "A案": 0, "B案": 3},
                {"品番": "DMY-HY01", "A案": 1, "B案": 2},
            ],
        )
        self.assertTrue(changed)
        self.assertEqual(sets_pair[0]["items"], [{"sku": "DMY-HY01", "qty": 1}])
        self.assertEqual(sets_pair[1]["items"], [{"sku": "DMY-LT02", "qty": 3}, {"sku": "DMY-HY01", "qty": 2}])

    def test_parse_natural_bom_text_and_duplicate(self):
        base = DEFAULT_BOM_PLANS[0]  # 50回高品質(凝固剤A・処理袋A・フルカラー箱)
        bp = parse_natural_bom_text(
            "100回分 300個 予算4200円 凝固剤B 処理袋B 100回箱 モノクロ取説",
            DEFAULT_DUMMY_PARTS,
            base_plan=base,
        )
        self.assertEqual(bp["use_count"], 100)
        self.assertEqual(bp["lot_qty"], 300)
        self.assertEqual(bp["sell_price"], 4200)
        pids = {x["part_id"] for x in bp["merged_lines"]}
        self.assertIn("PT-COAG-B", pids)
        self.assertIn("PT-BAG-B", pids)
        self.assertIn("PT-BOX-100", pids)
        self.assertIn("PT-MAN-B", pids)
        self.assertIn("PT-LAB-100", pids)  # 100回分に連動して100回工賃へ自動追従

        dup_b = make_duplicated_bom_plan(base, DEFAULT_BOM_PLANS)
        self.assertTrue(dup_b["name"].startswith("D案："))
        self.assertNotEqual(dup_b["id"], base["id"])


class TestOemPhase1ProFeatures(unittest.TestCase):
    def test_rev_optimistic_lock_and_read_merge_write(self):
        with tempfile.TemporaryDirectory() as td:
            jp = os.path.join(td, "oem_proposals.json")
            # 1人目が保存 → rev=1
            ok1, st1, lst1 = save_record_with_rev_lock(jp, {"id": "P1", "rev": 0, "name": "案件A"})
            self.assertTrue(ok1)
            self.assertEqual(st1, "saved")
            self.assertEqual(lst1[0]["rev"], 1)

            # 2人目が別案件を保存 → P1を消さずにマージされる
            ok2, st2, lst2 = save_record_with_rev_lock(jp, {"id": "P2", "rev": 0, "name": "案件B"})
            self.assertTrue(ok2)
            self.assertEqual({r["id"] for r in lst2}, {"P1", "P2"})

            # P1を rev=1 で正常更新 → rev=2
            ok3, st3, lst3 = save_record_with_rev_lock(jp, {"id": "P1", "rev": 1, "name": "案件A改"})
            self.assertTrue(ok3)
            self.assertEqual(next(r for r in lst3 if r["id"] == "P1")["rev"], 2)

            # 古い rev=1 で上書きしようとすると conflict でブロック！
            ok4, st4, _ = save_record_with_rev_lock(jp, {"id": "P1", "rev": 1, "name": "古い上書き"})
            self.assertFalse(ok4)
            self.assertEqual(st4, "conflict")

    def test_target_skus_evidence_guards_and_exports(self):
        cmap = {it["sku"]: it for it in DUMMY_CATALOG}
        comp = DUMMY_COMPANIES[1]
        pcache, _ = build_company_price_cache(DUMMY_CATALOG, comp)

        ev_list = list(DEFAULT_SPEC_EVIDENCE_SEED) + [
            # 社内確認専用（誤流出防止で除外されるべき）
            normalize_evidence_rec({
                "id": "EV-INT-ONLY", "sku": "DMY-HY01", "target_skus": ["DMY-HY01", "DMY-HY02"],
                "product_name": "工場名入り試験書", "spec_cat": "toilet",
                "field_key": "absorption", "field_label": "凝固試験", "judge": "◎",
                "value": "工場A秘密データ", "external_share_ok": False, "needs_recheck": False,
            }),
            # 要再確認ブレーキON（社外除外＆適合表は△へ降格）
            normalize_evidence_rec({
                "id": "EV-RECHK", "sku": "DMY-WM02", "target_skus": ["DMY-WM02"],
                "product_name": "エアマット防炎", "spec_cat": "air_mat",
                "field_key": "flame_insul", "field_label": "防炎・断熱", "judge": "◎",
                "value": "仕様変更中", "external_share_ok": True, "needs_recheck": True,
                "alt_sku": "DMY-WM01へ切替推奨",
            }),
        ]

        # DMY-HY02（target_skusの2番目）でもEV-SEED-01/02がヒットし、EV-INT-ONLYは社外除外されること
        set_obj = {
            "id": "S-PRO", "name": "A案：法人5000円", "is_recommended": True,
            "pack_name": "A4ファイル型 備蓄BOX", "pack_cost": 280, "labor_cost": 150, "ship_cost": 400,
            "shipping_included": True, "price_mode": "company_stack", "price_adjust": 0,
            "items": [{"sku": "DMY-HY02", "qty": 1}, {"sku": "DMY-WM02", "qty": 1}, {"sku": "DMY-FD01", "qty": 1}],
        }
        m = calc_set_metrics_pro(set_obj, comp, cmap, order_qty=100, price_cache=pcache)
        self.assertGreater(m["price_inc_tax"], m["price"])
        self.assertGreater(m["storage_cases"], 0)

        share_ok = collect_plan_evidences(m["items_detail"], ev_list, only_shareable=True)
        share_ids = {e["id"] for e in share_ok}
        self.assertIn("EV-SEED-01", share_ids)
        self.assertNotIn("EV-INT-ONLY", share_ids)
        self.assertNotIn("EV-RECHK", share_ids)

        # 全角入力（NFKC正規化）の入札要件照合
        tres = match_tender_requirements("抗菌試験あり、エアマット耐荷重１５０ｋｇ以上、防炎性能必須", DUMMY_CATALOG, ev_list)
        self.assertTrue(len(tres["rows"]) >= 2)
        self.assertTrue(any("DMY-WM01" in s for s in tres["alt_suggestions"]))

        # A4 HTML・複数案Excel・フォローメール・稟議・提出ZIPに原価・工場秘密データが漏れないこと
        pmeta = {**DEFAULT_PROPOSAL_META, "proposal_name": "テスト法人案件", "channel": "direct"}
        a4_html = build_a4_proposal_html(pmeta, [(set_obj, m)], comp, evidence_list=ev_list)
        self.assertIn("ご提供単価", a4_html)
        self.assertNotIn("工場A秘密データ", a4_html)
        self.assertNotIn("総原価", a4_html)

        xl_b = build_multi_plan_excel_bytes([(set_obj, m)], comp, cmap, channel="direct", evidence_list=ev_list)
        zip_b = build_submission_zip_bytes("テスト法人案件", a4_html.encode("utf-8"), xl_b, "test.xlsx", share_ok)
        import zipfile
        with zipfile.ZipFile(io.BytesIO(zip_b), "r") as zf:
            names = zf.namelist()
            self.assertTrue(any(n.startswith("00_A4企画提案書_") for n in names))
            self.assertTrue(any(n.endswith(".xlsx") for n in names))
            self.assertFalse(any("工場名入り" in n for n in names))

        subj, body = build_followup_email_texts([(set_obj, m)], comp, channel="direct")
        self.assertIn("ご提供単価", body)
        self.assertNotIn("原価", body)
        ringi = build_ringi_draft_text(pmeta, [(set_obj, m)], comp)
        self.assertIn("稟議起案書ドラフト", ringi)
        self.assertTrue(is_evidence_stale("2020-01"))
        self.assertFalse(is_evidence_stale("2026-01"))


if __name__ == "__main__":
    unittest.main()
