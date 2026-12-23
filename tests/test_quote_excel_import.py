# -*- coding: utf-8 -*-
"""
万能Excel/CSV見積インポートエンジン（core/quote_excel_import.py）の単体テスト（ダミーデータのみ）
"""
import io
import unittest

import openpyxl

from core.chat_datagen import build_price_change_preview_rows
from core.quote_excel_import import (
    build_column_select_options,
    col_index_to_excel_letter,
    detect_sheet_and_columns,
    extract_quote_items_from_sheet,
    read_uploaded_spreadsheet_sheets,
)


def _make_dummy_xlsx_bytes():
    wb = openpyxl.Workbook()
    # シート1：表紙（無関係テキストのみ）
    ws_cover = wb.active
    ws_cover.title = "表紙"
    ws_cover["A1"] = "お見積依頼書のご案内"
    ws_cover["A2"] = "次のシートに明細を記載しています"

    # シート2：ヘッダーが6行目にズレたバラバラ見積依頼表（空欄・数量0・合計行・親品番・重複品番あり）
    ws = wb.create_sheet("依頼明細")
    ws["A1"] = "株式会社テスト商事 御中"
    ws["A2"] = "お見積りのお願い"
    ws.append([])
    ws.append([])
    ws.append([])
    # 6行目（index=5）が見出し
    ws.append(["No", "備考", "バーコード(JAN)", "メーカー型番", "品名", "今回発注予定数", "先方希望単価"])
    # 7行目以降データ
    ws.append([1, "定番", 4900000111111, "WRONG-CODE", "テスト光るバンド黄", 30, 320])
    ws.append([2, "空欄はスキップ", 4900000222222, "TST-02BK", "テストライト黒", None, 400])
    ws.append([3, "0もスキップ", 4900000222222, "TST-02BK", "テストライト黒", 0, 400])
    ws.append([4, "品番一致", "", "TST-03A", "テストスイッチカバー", "20個", "¥550"])
    ws.append([5, "同一SKU合算", 4900000111111, "", "テスト光るバンド黄", 15, 320])
    ws.append([6, "親品番カラー選択", "", "TST-08", "テストカラー品", 10, None])
    ws.append(["", "", "", "合計", "", 75, ""])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class TestQuoteExcelImport(unittest.TestCase):
    def setUp(self):
        self.all_skus = ["TST-01YE", "TST-02BK", "TST-03A", "TST-08PK", "TST-08BL", "TST-08YE"]
        self.jan_map = {
            "TST-01YE": "4900000111111",
            "TST-02BK": "4900000222222",
            "TST-03A": "4900000333333",
            "TST-08PK": "4900000888881",
            "TST-08BL": "4900000888882",
            "TST-08YE": "4900000888883",
        }
        self.title_map = {
            "TST-01YE": "テスト光るバンド イエロー",
            "TST-02BK": "テストライト ブラック",
            "TST-03A": "テストスイッチカバー",
            "TST-08PK": "テストカラー品 ピンク",
            "TST-08BL": "テストカラー品 ブルー",
            "TST-08YE": "テストカラー品 イエロー",
        }
        self.companies = ["株式会社テスト商事", "サンプル販売株式会社"]

    def test_col_letter_helper(self):
        self.assertEqual(col_index_to_excel_letter(0), "A")
        self.assertEqual(col_index_to_excel_letter(25), "Z")
        self.assertEqual(col_index_to_excel_letter(26), "AA")

    def test_messy_multisheet_xlsx_auto_detect_and_extract(self):
        raw_xlsx = _make_dummy_xlsx_bytes()
        sheets = read_uploaded_spreadsheet_sheets(raw_xlsx, filename="見積依頼_テスト商事様.xlsx")
        self.assertIn("表紙", sheets)
        self.assertIn("依頼明細", sheets)

        det = detect_sheet_and_columns(
            sheets,
            filename="見積依頼_テスト商事様.xlsx",
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
            company_candidates=self.companies,
        )
        # 表紙ではなく「依頼明細」シート、6行目(index=5)ヘッダー、各列、得意先を自動特定できること
        self.assertEqual(det["best_sheet"], "依頼明細")
        self.assertEqual(det["company"], "株式会社テスト商事")
        meta = det["sheets_meta"]["依頼明細"]
        self.assertEqual(meta["header_row"], 5)
        self.assertEqual(meta["jan_col"], 2)
        self.assertEqual(meta["sku_col"], 3)
        self.assertEqual(meta["qty_col"], 5)
        self.assertEqual(meta["price_col"], 6)

        rows = sheets["依頼明細"]
        opts = build_column_select_options(rows, meta["header_row"])
        self.assertTrue(any(ci == 2 and "C列" in lbl for ci, lbl in opts))

        # 1) デフォルト（数量0/空欄スキップON、社内単価優先=use_excel_price False）
        ex = extract_quote_items_from_sheet(
            rows,
            header_row=meta["header_row"],
            jan_col=meta["jan_col"],
            sku_col=meta["sku_col"],
            name_col=meta["name_col"],
            qty_col=meta["qty_col"],
            price_col=meta["price_col"],
            skip_zero_qty=True,
            use_excel_price=False,
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        # 数量空欄・0の2行がスキップされ、TST-01YEは30+15=45に合算、TST-03A=20、TST-08はカラー選択へ！
        self.assertEqual(ex["skipped_zero_count"], 2)
        qty_by_sku = {it["sku"]: it["qty"] for it in ex["items"]}
        price_by_sku = {it["sku"]: it["price"] for it in ex["items"]}
        self.assertEqual(qty_by_sku, {"TST-01YE": 45, "TST-03A": 20})
        self.assertIsNone(price_by_sku["TST-01YE"])
        self.assertEqual(len(ex["variant_choices"]), 1)
        self.assertEqual(ex["variant_choices"][0]["base_code"], "TST-08")
        self.assertEqual(set(ex["variant_choices"][0]["candidates"]), {"TST-08PK", "TST-08BL", "TST-08YE"})
        self.assertEqual(ex["unresolved_rows"], [])

        # 2) Excelの希望単価を優先反映（use_excel_price=True）
        ex_p = extract_quote_items_from_sheet(
            rows,
            header_row=meta["header_row"],
            jan_col=meta["jan_col"],
            sku_col=meta["sku_col"],
            name_col=meta["name_col"],
            qty_col=meta["qty_col"],
            price_col=meta["price_col"],
            skip_zero_qty=True,
            use_excel_price=True,
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        p_map = {it["sku"]: it["price"] for it in ex_p["items"]}
        self.assertEqual(p_map["TST-01YE"], 320)
        self.assertEqual(p_map["TST-03A"], 550)

    def test_headerless_shift_jis_csv_detection(self):
        csv_text = "4900000111111,12\n4900000222222,24\n"
        raw_csv = csv_text.encode("cp932")
        sheets = read_uploaded_spreadsheet_sheets(raw_csv, filename="order_list.csv")
        self.assertIn("CSV", sheets)
        det = detect_sheet_and_columns(
            sheets,
            filename="order_list.csv",
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        meta = det["sheets_meta"]["CSV"]
        self.assertEqual(meta["header_row"], -1)
        self.assertEqual(meta["jan_col"], 0)
        self.assertEqual(meta["qty_col"], 1)

        ex = extract_quote_items_from_sheet(
            sheets["CSV"],
            header_row=meta["header_row"],
            jan_col=meta["jan_col"],
            sku_col=meta["sku_col"],
            name_col=meta["name_col"],
            qty_col=meta["qty_col"],
            price_col=meta["price_col"],
            skip_zero_qty=True,
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        self.assertEqual({it["sku"]: it["qty"] for it in ex["items"]}, {"TST-01YE": 12, "TST-02BK": 24})

    def test_lotmember_price_sheet_priority_and_skip_empty_price(self):
        wb = openpyxl.Workbook()
        ws_cov = wb.active
        ws_cov.title = "表紙"
        ws_cov["A1"] = "価格改定のご案内"

        ws = wb.create_sheet("新下代一覧")
        ws["A1"] = "株式会社テスト商事 御中"
        ws.append([])
        ws.append(["JAN", "品番", "商品名", "参考上代", "旧単価", "新単価"])
        ws.append([4900000111111, "TST-01YE", "テスト光るバンド黄", 1000, 300, 330])
        ws.append([4900000222222, "TST-02BK", "テストライト黒", 1200, 400, None])
        ws.append([4900000333333, "TST-03A", "テストスイッチカバー", 1500, 500, 0])
        ws.append(["", "TST-08", "テストカラー品", 900, 280, 310])
        buf = io.BytesIO()
        wb.save(buf)

        sheets = read_uploaded_spreadsheet_sheets(buf.getvalue(), filename="価格改定_テスト商事.xlsx")
        det = detect_sheet_and_columns(
            sheets,
            filename="価格改定_テスト商事.xlsx",
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
            company_candidates=self.companies,
            prefer_price_over_qty=True,
        )
        self.assertEqual(det["best_sheet"], "新下代一覧")
        self.assertEqual(det["company"], "株式会社テスト商事")
        meta = det["sheets_meta"]["新下代一覧"]
        self.assertEqual(meta["header_row"], 2)
        self.assertEqual(meta["jan_col"], 0)
        self.assertEqual(meta["sku_col"], 1)
        # 参考上代(3)・旧単価(4)ではなく「新単価(5)」が最優先で選ばれること
        self.assertEqual(meta["price_col"], 5)

        ex = extract_quote_items_from_sheet(
            sheets["新下代一覧"],
            header_row=meta["header_row"],
            jan_col=meta["jan_col"],
            sku_col=meta["sku_col"],
            name_col=meta["name_col"],
            qty_col=None,
            price_col=meta["price_col"],
            skip_zero_qty=False,
            use_excel_price=True,
            skip_empty_price=True,
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        # 空欄(TST-02BK)・0(TST-03A)の2行がスキップされ、TST-01YE=330とTST-08カラー候補が抽出される
        self.assertEqual(ex["skipped_zero_price_count"], 2)
        self.assertEqual({it["sku"]: it["price"] for it in ex["items"]}, {"TST-01YE": 330})
        self.assertEqual(len(ex["variant_choices"]), 1)
        self.assertEqual(ex["variant_choices"][0]["price"], 310)

        # build_price_change_preview_rows 連携（更新u判定・安全チェック）
        prev_df, lot_recs, warn_cnt = build_price_change_preview_rows(
            "株式会社テスト商事",
            ex["items"],
            member_cust_sku_map={("株式会社テスト商事", "TST-01YE"): 300},
            cost_master_dict={"TST-01YE": 200},
            member_default_min_map={"TST-01YE": 300},
            jan_title_dict=self.title_map,
            jan_master_dict=self.jan_map,
        )
        self.assertEqual(warn_cnt, 0)
        self.assertEqual(lot_recs[0]["登録区分"], "更新 (u)")
        self.assertEqual(lot_recs[0]["登録単価"], 330)
        self.assertEqual(prev_df.iloc[0]["現行単価"], 300)

    def test_lotmember_headerless_csv_detects_price_col(self):
        csv_text = "4900000111111,350\n4900000222222,480\n"
        sheets = read_uploaded_spreadsheet_sheets(csv_text.encode("utf-8"), filename="lot_prices.csv")
        det = detect_sheet_and_columns(
            sheets,
            filename="lot_prices.csv",
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
            prefer_price_over_qty=True,
        )
        meta = det["sheets_meta"]["CSV"]
        self.assertEqual(meta["header_row"], -1)
        self.assertEqual(meta["jan_col"], 0)
        self.assertEqual(meta["price_col"], 1)

        ex = extract_quote_items_from_sheet(
            sheets["CSV"],
            header_row=meta["header_row"],
            jan_col=meta["jan_col"],
            sku_col=meta["sku_col"],
            name_col=meta["name_col"],
            qty_col=None,
            price_col=meta["price_col"],
            skip_zero_qty=False,
            use_excel_price=True,
            skip_empty_price=True,
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        self.assertEqual({it["sku"]: it["price"] for it in ex["items"]}, {"TST-01YE": 350, "TST-02BK": 480})

    def test_lotmember_price_text_variants_and_large_row_limit(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "改定単価"
        ws.append(["JAN", "品番", "登録単価"])
        ws.append([4900000111111, "TST-01YE", "450円（税抜）"])
        ws.append([4900000222222, "TST-02BK", "@520"])
        ws.append([4900000333333, "TST-03A", "¥1,280(税別)"])
        # 500行超でも切れないことを確認するためダミー空行を挟んで600行目に1件配置
        for _ in range(550):
            ws.append(["", "", ""])
        ws.append([4900000888881, "TST-08PK", "310円"])
        buf = io.BytesIO()
        wb.save(buf)

        sheets = read_uploaded_spreadsheet_sheets(buf.getvalue(), filename="large_lot.xlsx", max_rows=3000)
        ex = extract_quote_items_from_sheet(
            sheets["改定単価"],
            header_row=0,
            jan_col=0,
            sku_col=1,
            qty_col=None,
            price_col=2,
            skip_zero_qty=False,
            use_excel_price=True,
            skip_empty_price=True,
            all_skus=self.all_skus,
            jan_master_dict=self.jan_map,
            jan_title_dict=self.title_map,
        )
        p_map = {it["sku"]: it["price"] for it in ex["items"]}
        self.assertEqual(p_map, {"TST-01YE": 450, "TST-02BK": 520, "TST-03A": 1280, "TST-08PK": 310})


if __name__ == "__main__":
    unittest.main()
