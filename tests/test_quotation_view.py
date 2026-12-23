# -*- coding: utf-8 -*-
"""
views/quotation_view.py のダミーデータ単体テスト（Step 3-8）
※実データCSV/Parquet・認証情報は一切読み取らない
"""
from datetime import date, datetime
import io
import re
import unicodedata
import unittest

import openpyxl
import pandas as pd

from views.chat_datagen_panels import (
    apply_quote_natural_parse_to_state,
    confirm_quote_company_modal_state,
    dismiss_quote_company_modal_state,
    dismiss_quote_variant_modal_state,
)
from views.quotation_view import (
    EST_MANUAL_LABEL,
    EST_UNREGISTERED_LABEL,
    EST_UNREGISTERED_PRICE,
    build_simulator_master_maps,
    resolve_customer_rank_for_comp,
    resolve_lot_price_for_comp_sku,
    resolve_rank_price_for_sku,
    resolve_sku_details,
    generate_quote_excel_bytes,
    format_quote_address_expander_label,
    format_inventory_freshness_badge,
)


def _dummy_norm_comp(s):
    return re.sub(r'[\s\u3000\xa0]+', '', unicodedata.normalize("NFKC", str(s or "")))


def _dummy_norm_rank(s):
    t = str(s or "").strip()
    return t if t in ("1.05倍", "1.1倍", "1.2倍") else ""


class TestQuotationView(unittest.TestCase):
    def test_build_simulator_master_maps_excludes_parent_and_aba40(self):
        df = pd.DataFrame([
            {"商品コード": "AAA-10", "商品名": "旧名A"},
            {"商品コード": "AAA-100", "商品名": "子品番A"},
            {"商品コード": "ABA-40", "商品名": "除外対象"},
            {"商品コード": "ABA-507", "商品名": "除外対象507"},
            {"商品コード": "ABA-507WH", "商品名": "正規507WH"},
            {"商品コード": "BBB-1", "商品名": "実SKU親"},
            {"商品コード": "BBB-10", "商品名": "実SKU子"},
        ])
        jan_title = {"AAA-100": "正規タイトルA100", "ABA-507WH": "正規507WH", "EMPTY-1": "nan"}
        cost = {"AAA-100": 300, "ABA-507": 100, "ABA-507WH": 150, "BBB-1": 200, "BBB-10": 250}
        jan = {"AAA-100": "4962644000001"}
        min_map = {"BBB-1": 400}
        lot_meta = {}

        name_map, calc_codes = build_simulator_master_maps(df, jan_title, cost, jan, min_map, lot_meta)
        self.assertEqual(name_map["AAA-100"], "正規タイトルA100")
        self.assertNotIn("ABA-40", calc_codes)
        self.assertNotIn("ABA-507", calc_codes)
        self.assertIn("ABA-507WH", calc_codes)
        # AAA-10 は valid_real_skus になく AAA-100 の接頭辞なので除外される
        self.assertNotIn("AAA-10", calc_codes)
        self.assertIn("AAA-100", calc_codes)
        # BBB-1 は valid_real_skus にあるので残る
        self.assertIn("BBB-1", calc_codes)
        self.assertIn("BBB-10", calc_codes)

        # 空DFでも安全動作
        n_empty, c_empty = build_simulator_master_maps(pd.DataFrame(), {"X-1": "商品X"}, {"X-1": 100}, {}, {}, {})
        self.assertEqual(n_empty["X-1"], "商品X")
        self.assertEqual(c_empty, ["X-1"])

    def test_resolve_rank_price_for_sku(self):
        mults = {"1.05倍": 1.05, "1.1倍": 1.10, "1.2倍": 1.20}
        rank_master = {("SKU-1", "1.1倍"): 580}

        # マスタ登録優先
        self.assertEqual(
            resolve_rank_price_for_sku("SKU-1", "1.1倍", 500, rank_master, mults, _dummy_norm_rank),
            580,
        )
        # 未登録は min_p * mult
        self.assertEqual(
            resolve_rank_price_for_sku("SKU-1", "1.2倍", 500, rank_master, mults, _dummy_norm_rank),
            600,
        )
        # 無効ランク・min_p=0 は 0
        self.assertEqual(
            resolve_rank_price_for_sku("SKU-1", "不明ランク", 500, rank_master, mults, _dummy_norm_rank),
            0,
        )
        self.assertEqual(
            resolve_rank_price_for_sku("SKU-2", "1.2倍", 0, rank_master, mults, _dummy_norm_rank),
            0,
        )

    def test_resolve_sku_details_priority_and_modes(self):
        mults = {"1.05倍": 1.05, "1.1倍": 1.10, "1.2倍": 1.20}
        common_kw = dict(
            jan_title_dict={"SKU-100": "防災ライト", "SKU-200": "電池セット"},
            code_to_name_map={"SKU-100": "防災ライト(売)"},
            jan_master_dict={"SKU-100": "4962644111111"},
            cost_master_dict={"SKU-100": 250, "SKU-200": 150},
            member_default_min_map={"SKU-100": 500},
            member_cust_sku_map={("テスト商事", "SKU-100"): 480},
            est_cust_rank_map={"テスト商事": "1.1倍", "ランク社": "1.2倍"},
            rank_price_master_map={("SKU-100", "1.1倍"): 560},
            rank_multipliers=mults,
            norm_comp_fn=_dummy_norm_comp,
            normalize_rank_fn=_dummy_norm_rank,
        )

        # 1) AUTO: ロット単価が最優先（空白揺れ含む会社名でもヒット）
        self.assertEqual(resolve_lot_price_for_comp_sku("テスト　商事", "SKU-100", common_kw["member_cust_sku_map"], _dummy_norm_comp), 480)
        self.assertEqual(resolve_customer_rank_for_comp("ランク 社", common_kw["est_cust_rank_map"], _dummy_norm_comp), "1.2倍")
        nm, jn, prc, cst, mp, rk = resolve_sku_details("SKU-100", "AUTO", "テスト 商事", **common_kw)
        self.assertEqual((nm, jn, prc, cst, mp, rk), ("防災ライト", "4962644111111", 480, 250, 500, "ロット単価"))

        # 2) AUTO: ロット無しの会社はランク価格（1.2倍 × 500 = 600）
        _, _, prc2, _, _, rk2 = resolve_sku_details("SKU-100", "AUTO", "ランク社", **common_kw)
        self.assertEqual((prc2, rk2), (600, "1.2倍"))

        # 3) AUTO: どちらも未登録 -> 99999 / 登録無し
        _, _, prc3, _, _, rk3 = resolve_sku_details("SKU-200", "AUTO", "新規社", **common_kw)
        self.assertEqual((prc3, rk3), (EST_UNREGISTERED_PRICE, EST_UNREGISTERED_LABEL))

        # 4) 手動入力モード -> 0 / 手動入力
        _, _, prc4, _, _, rk4 = resolve_sku_details("SKU-100", EST_MANUAL_LABEL, "テスト商事", **common_kw)
        self.assertEqual((prc4, rk4), (0, EST_MANUAL_LABEL))

        # 5) ロット単価指定だが未登録の会社 -> 99999 / 登録無し
        _, _, prc5, _, _, rk5 = resolve_sku_details("SKU-100", "ロット単価", "ランク社", **common_kw)
        self.assertEqual((prc5, rk5), (EST_UNREGISTERED_PRICE, EST_UNREGISTERED_LABEL))

        # 6) 明示ランク指定（マスタ優先）
        _, _, prc6, _, _, rk6 = resolve_sku_details("SKU-100", "1.1倍", "", **common_kw)
        self.assertEqual((prc6, rk6), (560, "1.1倍"))

    def test_generate_quote_excel_bytes(self):
        df_calc = pd.DataFrame([
            {"商品コード": "SKU-100", "商品名": "防災ライト", "JANコード": "4962644111111", "数量": 10, "見積単価": 500, "合計金額": 5000},
            {"商品コード": "SKU-200", "商品名": "電池セット", "JANコード": "4962644222222", "数量": 5, "見積単価": 200, "合計金額": 1000},
        ])
        meta = {
            "q_cust_post": "530-0001",
            "q_cust_addr": "大阪府大阪市北区1-1-1",
            "q_cust_comp": "テスト商事株式会社 御中",
            "q_cust_person": "山田 様",
            "q_grand_total": 7260,
            "q_payment": "掛売",
            "ship_cust_post": "530-0001",
            "ship_cust_addr": "大阪府大阪市北区1-1-1",
            "ship_cust_comp": "テスト商事倉庫",
            "ship_cust_person": "配送担当 様",
            "ship_cust_tel": "06-0000-0000",
            "q_date": date(2026, 12, 10),
            "q_no": "Q-20261210-01",
            "q_exp_date": date(2027, 1, 9),
            "q_tot_qty": 15,
            "q_tot_unit_price": 700,
            "q_tot_sales": 6000,
            "q_shipping_fee": 600,
            "q_tax": 660,
        }
        xlsx_bytes = generate_quote_excel_bytes(df_calc, meta, hanko_bytes=None)
        self.assertTrue(len(xlsx_bytes) > 1000)

        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
        self.assertIn("見積書", wb.sheetnames)
        ws = wb["見積書"]
        self.assertEqual(ws["A2"].value, "見 積 書")
        self.assertEqual(ws["A7"].value, "テスト商事株式会社 御中")
        self.assertEqual(ws["E20"].value, ": Q-20261210-01")
        self.assertEqual(ws["B26"].value, "防災ライト (SKU-100)")
        self.assertEqual(ws["F26"].value, 5000)
        self.assertEqual(ws["F27"].value, 1000)
        # 小計行 (row 28)
        self.assertEqual(ws["D28"].value, 15)
        self.assertEqual(ws["F28"].value, 6000)
        # 税込合計金額行 (row 32)
        self.assertEqual(ws["D32"].value, "税込合計金額")
        self.assertEqual(ws["F32"].value, 7260)

    def test_format_quote_address_expander_label(self):
        self.assertEqual(
            format_quote_address_expander_label("アスクル株式会社（NB口座）"),
            "📮 宛先・お届け先（アスクル株式会社（NB口座））",
        )
        self.assertEqual(
            format_quote_address_expander_label("  株式会社テスト  "),
            "📮 宛先・お届け先（株式会社テスト）",
        )
        self.assertEqual(
            format_quote_address_expander_label(""),
            "📮 宛先・お届け先を確認・編集（未入力）",
        )
        self.assertEqual(
            format_quote_address_expander_label(None),
            "📮 宛先・お届け先を確認・編集（未入力）",
        )

    def test_format_inventory_freshness_badge(self):
        now = datetime(2026, 12, 16, 14, 0, 0)
        # ロジザード（青山・名古屋のうち古い方）＋同日B2B
        s_same = format_inventory_freshness_badge(
            {"aoyama_ts": "2026-12-16 08:30:00", "nagoya_ts": "2026-12-16 08:35:00"},
            {"updated_at": "2026-12-16 13:00:00"},
            now_dt=now,
        )
        self.assertEqual(s_same, "在庫更新: **12/16 08:30** (B2B 13:00)")

        # ロジザードと別日B2B
        s_diff = format_inventory_freshness_badge(
            {"aoyama_ts": "2026-12-15 08:30:00", "nagoya_ts": "2026-12-15 08:30:00"},
            {"updated_at": "2026-12-16 13:00:00"},
            now_dt=now,
        )
        self.assertEqual(s_diff, "在庫更新: **12/15 08:30** (B2B 12/16 13:00)")

        # ロジザードのみ
        s_logi_only = format_inventory_freshness_badge(
            {"aoyama_ts": "2026-12-16 08:30:00"},
            {},
            now_dt=now,
        )
        self.assertEqual(s_logi_only, "在庫更新: **12/16 08:30**")

        # B2Bのみ
        s_b2b_only = format_inventory_freshness_badge(
            {},
            {"updated_at": "2026-12-16 13:00:00"},
            now_dt=now,
        )
        self.assertEqual(s_b2b_only, "在庫更新: **12/16 13:00** (B2B)")

        # 未取得・異常値でもエラーにならず安全表示
        self.assertEqual(format_inventory_freshness_badge({}, {}, now_dt=now), "在庫更新: 未取得")
        self.assertEqual(format_inventory_freshness_badge(None, None, now_dt=now), "在庫更新: 未取得")
        self.assertEqual(format_inventory_freshness_badge("invalid", "invalid", now_dt=now), "在庫更新: 未取得")

    def test_popup_modal_flag_retained_dismiss_and_sequential_variant_handoff(self):
        """
        1) 一括セット後に候補POP表示フラグ (_open_modal=True) が消えず保持されること
        2) 得意先POPとカラー選択POP (和気産業 + ABO-08) が競合せず順番に遷移すること
        3) ×閉じ (dismiss) 後は _open_modal=False になり再表示され続けないこと
        4) 0件一致時は未一致案内メッセージ用状態がセットされること
        """
        state = {}
        s_key = "テスト担当"
        k_items = f"quotation_items_{s_key}"
        k_ver = f"editor_version_{s_key}"

        def _fake_build_rows(items_in, comp_nm):
            return [{"商品コード": it["sku"], "数量": it["qty"], "見積単価": 500, "適用先": comp_nm} for it in items_in]

        # ケースA：複数拠点ヒット（「和気産業」）＋カラー選択品番（「ABO-08 5個」）
        parsed_multi_and_var = {
            "company": "",
            "company_matches": ["和気産業株式会社｜大阪本館配送", "和気産業株式会社｜福岡店"],
            "company_hint": "",
            "items": [],
            "variant_choices": [{"base_code": "ABO-08", "candidates": ["ABO-08BL", "ABO-08PK"], "qty": 5, "price": None}],
            "unresolved_lines": [],
        }
        trans = apply_quote_natural_parse_to_state(
            state,
            s_key=s_key,
            parsed=parsed_multi_and_var,
            action_mode="replace",
            current_comp="",
            k_items=k_items,
            k_ver=k_ver,
            build_rows_fn=_fake_build_rows,
        )
        self.assertEqual(trans["action"], "open_company_modal")
        self.assertTrue(trans["needs_rerun"])
        # 候補POP表示フラグが True のまま保持され、カラーPOPはまだ同時起動していないこと（競合ゼロ）
        self.assertIn(f"_qnat_comp_choices_{s_key}", state)
        self.assertTrue(state[f"_qnat_comp_choices_{s_key}"]["_open_modal"])
        self.assertNotIn(f"_qnat_variants_{s_key}", state)

        # ×ボタン閉じ（dismiss）時は _open_modal が False へ落ちること
        dismiss_quote_company_modal_state(state, s_key)
        self.assertFalse(state[f"_qnat_comp_choices_{s_key}"]["_open_modal"])

        # 再オープンして「和気産業株式会社｜福岡店」で確定 → 得意先POPが消え、順番にカラー選択POP (_open_modal=True) が開くこと
        state[f"_qnat_comp_choices_{s_key}"]["_open_modal"] = True
        confirm_quote_company_modal_state(
            state,
            s_key=s_key,
            picked_comp="和気産業株式会社｜福岡店",
            k_items=k_items,
            k_ver=k_ver,
            build_rows_fn=_fake_build_rows,
        )
        self.assertNotIn(f"_qnat_comp_choices_{s_key}", state)
        self.assertEqual(state[f"_pending_quote_comp_{s_key}"], "和気産業株式会社｜福岡店")
        self.assertIn(f"_qnat_variants_{s_key}", state)
        self.assertTrue(state[f"_qnat_variants_{s_key}"]["_open_modal"])
        self.assertEqual(state[f"_qnat_variants_{s_key}"]["company"], "和気産業株式会社｜福岡店")

        # カラーPOPの×閉じ（dismiss）も _open_modal が False になること
        dismiss_quote_variant_modal_state(state, s_key)
        self.assertFalse(state[f"_qnat_variants_{s_key}"]["_open_modal"])

        # ケースB：0件一致社名＋確定品番 → (手動入力) 仮セット＆未一致案内メッセージ状態が残ること
        state2 = {}
        parsed_unmatched = {
            "company": "",
            "company_matches": [],
            "company_hint": "未登録テスト販売",
            "items": [{"sku": "ABO-2830A", "qty": 10, "price": None}],
            "variant_choices": [],
            "unresolved_lines": [],
        }
        trans2 = apply_quote_natural_parse_to_state(
            state2,
            s_key=s_key,
            parsed=parsed_unmatched,
            action_mode="replace",
            current_comp="既存別会社",
            k_items=k_items,
            k_ver=k_ver,
            build_rows_fn=_fake_build_rows,
        )
        self.assertEqual(trans2["action"], "applied_items")
        self.assertTrue(trans2["needs_rerun"])
        self.assertEqual(state2[f"_pending_quote_comp_manual_{s_key}"], "未登録テスト販売")
        self.assertEqual(state2[f"_qnat_last_msg_{s_key}"]["unmatched_company"], "未登録テスト販売")
        # 前の別会社の単価を引きずらず空社名として計算されること
        self.assertEqual(state2[k_items][0]["適用先"], "")

    def test_multi_branch_key_backward_compatibility_for_pricing_and_expander(self):
        rank_map = {
            "和気産業株式会社": "1.1倍",
            "和気産業株式会社｜東京店": "1.2倍",
        }
        lot_map = {
            ("和気産業株式会社", "SKU-100"): 450,
            ("和気産業株式会社｜福岡店", "SKU-100"): 430,
        }
        # 拠点別登録があれば拠点優先、無ければ元会社名へ自動フォールバックすること
        self.assertEqual(resolve_customer_rank_for_comp("和気産業株式会社｜東京店", rank_map, _dummy_norm_comp), "1.2倍")
        self.assertEqual(resolve_customer_rank_for_comp("和気産業株式会社｜福岡店（福岡県／コード:128340）", rank_map, _dummy_norm_comp), "1.1倍")
        self.assertEqual(resolve_lot_price_for_comp_sku("和気産業株式会社｜福岡店", "SKU-100", lot_map, _dummy_norm_comp), 430)
        self.assertEqual(resolve_lot_price_for_comp_sku("和気産業株式会社｜大阪本館配送（大阪府／コード:128370）", "SKU-100", lot_map, _dummy_norm_comp), 450)

        # 折りたたみラベルに会社名＋拠点名が表示されること
        cust_lk = {
            "和気産業株式会社｜福岡店": {
                "_raw_comp_name": "和気産業株式会社",
                "_base_comp_name": "和気産業株式会社",
                "_branch_name": "福岡店",
            },
            "和気産業株式会社　大阪本館配送": {
                "_raw_comp_name": "和気産業株式会社　大阪本館配送",
                "_base_comp_name": "和気産業株式会社",
                "_branch_name": "大阪本館配送",
            },
        }
        self.assertEqual(
            format_quote_address_expander_label("和気産業株式会社 福岡店", "和気産業株式会社｜福岡店", cust_lk),
            "📮 宛先・お届け先（和気産業株式会社｜福岡店）",
        )
        self.assertEqual(
            format_quote_address_expander_label("和気産業株式会社　大阪本館配送", "和気産業株式会社　大阪本館配送", cust_lk),
            "📮 宛先・お届け先（和気産業株式会社｜大阪本館配送）",
        )

    def test_quote_save_guard_blocks_overwrite_on_drive_fetch_error(self):
        """クラウドでDrive取得エラー時に空リストで既存見積を上書きしない保護ロジックを検証"""
        import ast, os
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "app.py"), encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src)
        wanted = {"_estimate_uid", "get_last_quote_save_status", "upsert_saved_quote", "delete_saved_quote"}
        called_save = []
        ns = {
            "os": os,
            "SAVED_QUOTES_FILE": "/nonexistent_cloud_dir/saved_estimates.json",
            "_LAST_QUOTE_SAVE_OK": True,
            "_LAST_QUOTE_SAVE_ERR": "",
            "_LAST_GDRIVE_FETCH_STATUS": "error",
            "load_saved_quotes": lambda prefer_drive=False: [],
            "save_quotes_list": lambda q_list, prev_snapshot=None: called_save.append(q_list),
            "_now_jst_safe": lambda: __import__("datetime").datetime(2026, 12, 22, 12, 0, 0),
        }
        for node in tree.body:
            if isinstance(node, ast.FunctionDef) and node.name in wanted:
                exec(ast.get_source_segment(src, node), ns)

        out_up = ns["upsert_saved_quote"]({"q_no": "20261222-01", "cust_comp": "ダミー商事"})
        self.assertEqual(out_up, [])
        self.assertEqual(called_save, [])
        ok, err = ns["get_last_quote_save_status"]()
        self.assertFalse(ok)
        self.assertIn("上書きを中止", err)

        out_del = ns["delete_saved_quote"]({"q_no": "20261222-01", "cust_comp": "ダミー商事"})
        self.assertEqual(out_del, [])
        self.assertEqual(called_save, [])

    def test_find_file_multidir_ignores_drive_mtime_sidecar(self):
        """order_r（マスター）.xlsx.drive_mtime が本体より新しい時刻でも本体.xlsxのみ返すことを検証"""
        import ast, glob, os, tempfile
        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "app.py"), encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src)
        with tempfile.TemporaryDirectory() as td:
            real_xlsx = os.path.join(td, "order_r（マスター）.xlsx")
            sidecar = os.path.join(td, "order_r（マスター）.xlsx.drive_mtime")
            with open(real_xlsx, "wb") as fp:
                fp.write(b"dummy")
            os.utime(real_xlsx, (1700000000, 1700000000))
            with open(sidecar, "w", encoding="utf-8") as fp:
                fp.write("2026-12-21T08:00:00Z")
            os.utime(sidecar, (1800000000, 1800000000))

            class _DummySt:
                @staticmethod
                def cache_data(**kwargs):
                    return lambda fn: fn

            ns = {
                "st": _DummySt,
                "os": os,
                "glob": glob,
                "LOCAL_MEETING_MODE": False,
                "BASE_SHARE": "/nonexistent_share",
                "GDRIVE_SYNC_DIR": td,
                "BASE_DIR": td,
                "OTHER_DATA_DIR": "/nonexistent_other",
            }
            for node in tree.body:
                if isinstance(node, ast.FunctionDef) and node.name == "find_file_multidir":
                    exec(ast.get_source_segment(src, node), ns)
                    break

            picked, mt = ns["find_file_multidir"]("*order_r*マスター*.xls*")
            self.assertEqual(picked, real_xlsx)
            self.assertEqual(int(mt), 1700000000)

    def test_create_smaregi_order_csv_bytes_uses_group_no_and_select_specs(self):
        """
        スマレジ注文CSV出力の回帰テスト（ダミーデータのみ）:
        1) 22列目「注文者職種」に『注文者会社名』17列目の「グループ番号」が入り、18列目「加盟店コード」が誤混入しないこと
        2) selectシート由来商品に「ご購入明細規格名(横軸選択肢)」「ご購入明細規格名(縦軸選択肢)」が出力され、単品商品は空欄になること
        """
        import ast, csv, os
        from datetime import datetime, timedelta
        from core.normalizers import ORDER_CSV_COLUMNS, clean_code_str, clean_num

        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "app.py"), encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src)

        wanted_funcs = {"_fmt_zip_hyphen", "_split_pref_and_addr", "_norm_comp_key_strict", "create_smaregi_order_csv_bytes"}
        order_cols = list(ORDER_CSV_COLUMNS)

        self.assertIsInstance(order_cols, list)
        self.assertIn("注文者職種", order_cols)
        self.assertIn("ご購入明細規格名(横軸選択肢)", order_cols)

        ns = {
            "pd": pd,
            "re": re,
            "unicodedata": unicodedata,
            "datetime": datetime,
            "timedelta": timedelta,
            "clean_code_str": clean_code_str,
            "clean_num": clean_num,
            "ORDER_CSV_COLUMNS": order_cols,
            "get_next_smaregi_order_id": lambda: "61223801",
            "jan_master_dict": {"DMY-ITEM": "4962644000001", "DMY-SELBE": "4962644000002"},
            "est_cust_lookup": {
                "ダミーベンダー社": {
                    "加盟店名": "ダミーベンダー社",
                    "責任者姓": "山田",
                    "責任者名": "太郎",
                    "マチダ": "ヤマダ",
                    "責任者名カナ": "タロウ",
                    "メールアドレス": "dummy-v@example.com",
                    "電話番号": "06-0000-0000",
                    "郵便番号": "537-0003",
                    "都道府県": "大阪府",
                    "住所１": "大阪市東成区1-1-1",
                    "グループ番号": "8007",
                    "加盟店コード": "1189",
                    "加盟店ランク": "オ－プン価格",
                },
                "ダミー諸口社": {
                    "加盟店名": "ダミー諸口社",
                    "責任者姓": "佐藤",
                    "責任者名": "花子",
                    "メールアドレス": "dummy-s@example.com",
                    "電話番号": "06-0000-0001",
                    "郵便番号": "537-0003",
                    "都道府県": "大阪府",
                    "住所１": "大阪市東成区2-2-2",
                    "グループ番号": "",
                    "加盟店コード": "140",
                    "加盟店ランク": "オ－プン価格",
                },
            },
            "est_cust_lookup_norm": {},
            "customer_master_df": pd.DataFrame(),
            "member_group_master_dict": {
                "ダミーベンダー社": {"group_no": "8007", "member_code": "1189"},
            },
            "lookup_group_info_by_comp": lambda comp, m: m.get(comp, {}),
            "select_spec_map": {
                "DMY-SELBE": ("ベージュ（4962644000002）", "Mサイズ"),
            },
        }
        for node in tree.body:
            if isinstance(node, ast.FunctionDef) and node.name in wanted_funcs:
                exec(ast.get_source_segment(src, node), ns)

        est_v = {
            "cust_comp": "ダミーベンダー社",
            "payment": "銀行振込",
            "items": [
                {"商品コード": "DMY-ITEM", "商品名": "単品テスト", "数量": 5, "見積単価": 300},
                {"商品コード": "DMY-SELBE", "商品名": "規格テスト", "数量": 10, "見積単価": 200},
            ],
        }
        raw_titles = {"DMY-ITEM": "【DMY-ITEM】単品テスト", "DMY-SELBE": "【DMY-SEL】規格テスト"}
        std_prices = {"DMY-ITEM": 800, "DMY-SELBE": 600}

        csv_bytes = ns["create_smaregi_order_csv_bytes"](est_v, raw_titles, std_prices, override_ec_order_id="61223899")
        rows = list(csv.DictReader(io.StringIO(csv_bytes.decode("cp932"))))
        self.assertEqual(len(rows), 2)
        # グループ番号(8007)が入り、加盟店コード(1189)ではないこと
        self.assertEqual(rows[0]["注文者職種"], "8007")
        self.assertEqual(rows[1]["注文者職種"], "8007")
        # 4列目見出しが「マチダ」でも姓カナが「ゴタントウシャ」にならず正しく出力されること
        self.assertEqual(rows[0]["注文者お名前(フリガナ・姓)"], "ヤマダ")
        self.assertEqual(rows[0]["注文者お名前(フリガナ名)"], "タロウ")
        # 単品商品は規格空欄、select商品は横軸・縦軸選択肢がそのまま入ること
        self.assertEqual(rows[0]["ご購入明細規格名(横軸選択肢)"], "")
        self.assertEqual(rows[0]["ご購入明細規格名(縦軸選択肢)"], "")
        self.assertEqual(rows[1]["ご購入明細規格名(横軸選択肢)"], "ベージュ（4962644000002）")
        self.assertEqual(rows[1]["ご購入明細規格名(縦軸選択肢)"], "Mサイズ")

        # グループ番号が空の諸口社では加盟店コード(140)が誤混入しないこと
        est_s = {
            "cust_comp": "ダミー諸口社",
            "payment": "銀行振込",
            "items": [{"商品コード": "DMY-ITEM", "商品名": "単品テスト", "数量": 2, "見積単価": 300}],
        }
        csv_bytes_s = ns["create_smaregi_order_csv_bytes"](est_s, raw_titles, std_prices, override_ec_order_id="61223900")
        rows_s = list(csv.DictReader(io.StringIO(csv_bytes_s.decode("cp932"))))
        self.assertEqual(rows_s[0]["注文者職種"], "")

    def test_build_order_r_parsed_dict_extracts_select_specs(self):
        """order_r の select シートから横軸・縦軸選択肢を select_spec_dict に抽出できることを検証"""
        import ast, math, os, tempfile
        from core.normalizers import clean_code_str, clean_num

        root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        with open(os.path.join(root, "app.py"), encoding="utf-8") as f:
            src = f.read()
        tree = ast.parse(src)

        wanted_funcs = {
            "_fast_read_xlsx_sheet_rows",
            "_extract_jan_13digits",
            "_norm_comp_key_strict",
            "_normalize_cust_rank_label",
            "_build_order_r_parsed_dict",
        }
        ns = {
            "pd": pd,
            "re": re,
            "math": math,
            "unicodedata": unicodedata,
            "openpyxl": openpyxl,
            "clean_code_str": clean_code_str,
            "clean_num": clean_num,
            "build_customer_master_entries": lambda *a, **kw: {
                "cust_options": ["（手動入力）"],
                "cust_lookup": {},
                "cust_lookup_norm": {},
                "cust_rank_map": {},
            },
        }
        for node in tree.body:
            if isinstance(node, ast.FunctionDef) and node.name in wanted_funcs:
                exec(ast.get_source_segment(src, node), ns)

        with tempfile.TemporaryDirectory() as td:
            xlsx_p = os.path.join(td, "dummy_order_r.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "select"
            ws.append([
                "商品番号", "商品管理番号（商品URL）", "選択肢タイプ",
                "項目選択肢別在庫用横軸選択肢", "項目選択肢別在庫用横軸選択肢子番号",
                "項目選択肢別在庫用縦軸選択肢", "項目選択肢別在庫用縦軸選択肢子番号",
                "商品番号.1", "商品名", "原価", "表示価格", "販売価格",
            ])
            ws.append([
                "DMY-101", "DMY-101", "i",
                "グレー（4962644999999 ）", None,
                None, None,
                "DMY-101", "青山1/【DMY-101】ダミードアレバー", 176, 1200, 314,
            ])
            ws.append([
                "DMY-202BK", "DMY-202", "i",
                "ブラック（4962644888888）", "BK",
                "Lサイズ", None,
                "DMY-202BK", "青山1/【DMY-202】ダミーストッカー", 600, 3000, 930,
            ])
            wb.save(xlsx_p)

            parsed = ns["_build_order_r_parsed_dict"](xlsx_p, prefer_calamine=False)
            self.assertEqual(parsed["select_spec_dict"]["DMY-101"], ("グレー（4962644999999 ）", ""))
            self.assertEqual(parsed["select_spec_dict"]["DMY-202BK"], ("ブラック（4962644888888）", "Lサイズ"))


if __name__ == "__main__":
    unittest.main()
