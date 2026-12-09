from datetime import datetime
import unittest
import pandas as pd

from core.sales_calc import (
    _parse_ym_from_filename_or_override,
    _parse_raw_df_to_standard,
    finalize_sales_df,
    _dedupe_amazon_seller_monthly,
    _purge_future_amazon_seller_rows,
    _purge_mismatched_year_amazon_seller_rows,
    _parse_amazon_seller_dataframe,
    _is_amazon_monthly_csv_candidate,
    _should_replace_amazon_monthly_cache,
    build_customer_all_products_df,
    build_product_customers_df,
    _extract_top5_and_other,
    _build_meeting_inventory_alert_summary,
)


class TestSalesCalc(unittest.TestCase):
    def test_parse_ym_from_filename(self):
        self.assertEqual(_parse_ym_from_filename_or_override("2026年12月_アマゾンセラー売上.csv"), (2026, 12))
        self.assertEqual(_parse_ym_from_filename_or_override("dummy.csv", override_ym="2025年08月"), (2025, 8))
        # 親フォルダに年がありファイル名にも年があるケース（以前の「2025年/20」誤マッチ回帰テスト）
        self.assertEqual(
            _parse_ym_from_filename_or_override(r"G:\マイドライブ\売上ダッシュボード\アマゾン売上\2025年\2025年12月.csv"),
            (2025, 12),
        )
        self.assertEqual(
            _parse_ym_from_filename_or_override(r"G:\マイドライブ\売上ダッシュボード\アマゾン売上\2026年\2026年6月.csv"),
            (2026, 6),
        )
        self.assertEqual(
            _parse_ym_from_filename_or_override(r"G:\マイドライブ\売上ダッシュボード\アマゾン売上\2025年\12月.csv"),
            (2025, 12),
        )

    def test_parse_raw_df_to_standard_excludes_shipping_and_prefers_m_col_staff(self):
        raw = pd.DataFrame({
            "売上日": ["20261201", "20261201", ""],
            "得意先名": ["テスト商事", "テスト商事", "アマゾン セラー"],
            "商品コード": ["SKU-A", "SHIP-1", "SKU-B"],
            "商品名": ["【SKU-A】本体（4900000000001）", "配送料", "部品B"],
            "担当者コード": ["1", "1", "2"],
            "_m_col_staff": ["水原", "水原", "西山"],
            "_auto_qty": [10, 1, 5],
            "_auto_price": [1000, 500, 200],
            "_auto_amt": [10000, 500, 1000],
            "_fallback_date": ["20261201", "20261201", "20261205"],
            "_source_file": ["yayoi_1201.csv", "yayoi_1201.csv", "yayoi_1205.csv"],
        })
        std = _parse_raw_df_to_standard(raw)
        self.assertEqual(len(std), 2)
        self.assertEqual(std["商品コード"].tolist(), ["SKU-A", "SKU-B"])
        self.assertEqual(std["担当者"].tolist(), ["水原", "西山"])
        self.assertEqual(std["得意先名"].tolist(), ["テスト商事", "アマゾンセラー"])
        self.assertEqual(std["日付"].tolist(), ["2026/12/01", "2026/12/05"])
        self.assertEqual(std["年月"].tolist(), ["2026年12月", "2026年12月"])

    def test_finalize_sales_df_cost_profit_and_returns(self):
        df = pd.DataFrame({
            "商品コード": ["SKU-A", "SKU-A", "SKU-NOCOST"],
            "商品名": ["", "SKU-A", "未登録原価商品"],
            "得意先名": ["A社", "A社", "B社"],
            "担当者": ["8", "8", "5"],
            "数量": [10, -2, 3],
            "単価": [1000, 1000, 500],
            "金額": [10000, -2000, 1500],
            "日付_dt": ["2026-12-01", "2026-12-02", "2026-12-03"],
            "日付": ["2026/12/01", "2026/12/02", "2026/12/03"],
            "年月": ["2026年12月", "2026年12月", "2026年12月"],
            "_source_file": ["f1.csv", "f2.csv", "f3.csv"],
        })
        cost_master = {"SKU-A": 600.0}
        name_dict = {"SKU-A": "テスト商品A"}

        res = finalize_sales_df(df.copy(), cost_master, name_dict)
        self.assertEqual(res["商品名"].tolist(), ["テスト商品A", "テスト商品A", "未登録原価商品"])
        self.assertEqual(res["担当者"].tolist(), ["水原", "水原", "西山"])
        self.assertEqual(res["原価合計"].tolist(), [6000, -1200, 0])
        self.assertEqual(res["粗利額"].tolist(), [4000, -800, 1500])
        self.assertEqual(int(res["金額"].sum()), 9500)
        self.assertEqual(int(res["粗利額"].sum()), 4700)

    def test_dedupe_amazon_seller_monthly_prevents_double_counting(self):
        df = pd.DataFrame({
            "得意先名": ["テスト商事", "アマゾンセラー", "アマゾンセラー", "アマゾンセラー"],
            "年月": ["2026年12月", "2026年12月", "2026年12月", "2026年11月"],
            "商品コード": ["SKU-A", "SKU-A", "SKU-A", "SKU-A"],
            "数量": [5, 10, 12, 8],
            "金額": [5000, 10000, 12000, 8000],
            "_source_file": [
                "yayoi_1201.csv",
                "amz_12月.csv",
                "2026年12月_アマゾンセラー売上.csv",
                "amz_2026年11月_アマゾンセラー売上.csv",
            ],
        })
        deduped, changed = _dedupe_amazon_seller_monthly(df)
        self.assertTrue(changed)
        # 弥生1行 + 12月Amazon最優先1行 + 11月Amazon1行 = 3行
        self.assertEqual(len(deduped), 3)
        amz_dec = deduped[(deduped["得意先名"] == "アマゾンセラー") & (deduped["年月"] == "2026年12月")]
        self.assertEqual(len(amz_dec), 1)
        self.assertEqual(int(amz_dec["金額"].sum()), 12000)
        amz_nov = deduped[(deduped["得意先名"] == "アマゾンセラー") & (deduped["年月"] == "2026年11月")]
        self.assertEqual(amz_nov["_source_file"].iloc[0], "2026年11月_アマゾンセラー売上.csv")

    def test_purge_future_amazon_seller_rows(self):
        df = pd.DataFrame({
            "得意先名": ["アマゾンセラー", "アマゾンセラー", "アマゾンセラー", "テスト商事"],
            "年月": ["2026年06月", "2026年12月", "2027年06月", "2026年12月"],
            "金額": [1000, 2000, 3583704, 5000],
        })
        cleaned, changed = _purge_future_amazon_seller_rows(df, ref_dt=datetime(2026, 12, 9))
        self.assertTrue(changed)
        self.assertEqual(len(cleaned), 3)
        self.assertNotIn("2027年06月", cleaned["年月"].tolist())
        self.assertEqual(int(cleaned["金額"].sum()), 8000)

        cleaned2, changed2 = _purge_future_amazon_seller_rows(cleaned, ref_dt=datetime(2026, 12, 9))
        self.assertFalse(changed2)
        self.assertEqual(len(cleaned2), 3)

    def test_purge_mismatched_year_amazon_seller_rows(self):
        df = pd.DataFrame({
            "得意先名": ["アマゾンセラー", "アマゾンセラー", "アマゾンセラー", "テスト商事"],
            "年月": ["2026年12月", "2026年12月", "2025年12月", "2026年12月"],
            "_source_file": ["2025年12月.csv", "2026年12月_アマゾンセラー売上.csv", "2025年12月.csv", "yayoi_1208.csv"],
            "金額": [4241694, 580000, 4241694, 2871782],
        })
        cleaned, changed = _purge_mismatched_year_amazon_seller_rows(df)
        self.assertTrue(changed)
        self.assertEqual(len(cleaned), 3)
        dec26 = cleaned[(cleaned["得意先名"] == "アマゾンセラー") & (cleaned["年月"] == "2026年12月")]
        self.assertEqual(int(dec26["金額"].sum()), 580000)

    def test_build_customer_all_products_df_and_margin(self):
        sub = pd.DataFrame({
            "商品コード": ["SKU-1", "SKU-1", "SKU-ZERO"],
            "商品名": ["商品1", "商品1", "無償サンプル"],
            "数量": [2, 3, 1],
            "単価": [1000, 1200, 0],
            "金額": [2000, 3600, 0],
            "粗利額": [800, 1440, 0],
        })
        out = build_customer_all_products_df(sub)
        self.assertEqual(out["商品コード"].tolist(), ["SKU-1", "SKU-ZERO"])
        self.assertEqual(int(out.iloc[0]["数量"]), 5)
        self.assertEqual(int(out.iloc[0]["販売金額"]), 5600)
        self.assertEqual(out.iloc[0]["販売価格帯"], "¥1,000〜¥1,200")
        self.assertEqual(out.iloc[0]["粗利率"], "40.0%")
        self.assertEqual(out.iloc[1]["粗利率"], "-")

    def test_build_product_customers_df_matches_unique_company_count(self):
        sub = pd.DataFrame({
            "得意先名": ["A社", "A社", "B社", "C社"],
            "担当者": ["水原", "", "西山", "小泉"],
            "数量": [5, 5, 20, 2],
            "金額": [5000, 5000, 15000, 5000],
        })
        out = build_product_customers_df(sub)
        self.assertEqual(len(out), sub["得意先名"].nunique())
        self.assertEqual(out["得意先名"].tolist(), ["B社", "A社", "C社"])
        self.assertEqual(out["売上合計金額"].tolist(), [15000, 10000, 5000])
        self.assertEqual(out["販売数"].tolist(), [20, 10, 2])
        self.assertEqual(out.loc[out["得意先名"] == "A社", "担当者"].iloc[0], "水原")
        self.assertEqual(out["構成比"].tolist(), ["50.0%", "33.3%", "16.7%"])

    def test_extract_top5_and_other_sum_matches_total(self):
        sub = pd.DataFrame({
            "商品コード": [f"SKU-{i}" for i in range(1, 8)],
            "数量": [10] * 7,
            "金額": [7000, 6000, 5000, 4000, 3000, 2000, 1000],
        })
        rows, other_amt, total_amt = _extract_top5_and_other(sub)
        self.assertEqual(len(rows), 5)
        self.assertEqual(total_amt, 28000)
        self.assertEqual(other_amt, 3000)
        self.assertEqual(sum(r["amt"] for r in rows) + other_amt, total_amt)

    def test_inventory_alert_summary_boundaries(self):
        logi = {
            "SKU-SHORT": {"good_qty": 10, "uninspected_qty": 0, "incoming_qty": 0, "wh_set": {"青山"}},
            "SKU-REORD": {"good_qty": 40, "uninspected_qty": 10, "incoming_qty": 0, "wh_set": {"名古屋"}},
            "SKU-OK": {"good_qty": 100, "uninspected_qty": 0, "incoming_qty": 0, "wh_set": {"青山"}},
            "SKU-DISC": {"good_qty": 0, "uninspected_qty": 0, "incoming_qty": 0, "wh_set": {"青山"}},
        }
        kakuho = {"SKU-SHORT": 15, "SKU-REORD": 10, "SKU-OK": 0, "SKU-DISC": 5}
        hacchu = {
            "SKU-SHORT": {"order_point": 20},
            "SKU-REORD": {"order_point": 50},
            "SKU-OK": {"order_point": 50},
            "SKU-DISC": {"order_point": 10, "discontinued": "処分品"},
        }
        alert_df, shortage_cnt, reorder_cnt = _build_meeting_inventory_alert_summary(logi, kakuho, hacchu, {})
        self.assertEqual(shortage_cnt, 1)
        self.assertEqual(reorder_cnt, 1)
        self.assertEqual(alert_df["商品コード"].tolist(), ["SKU-SHORT", "SKU-REORD"])
        self.assertEqual(alert_df["有効フリー在庫"].tolist(), [-5, 40])

    def test_parse_amazon_seller_dataframe_rejects_yayoi_and_accepts_valid_csv(self):
        # ヘッダ無し弥生CSV（4列目が売上日 20261102、15列目が商品コード、19列目が 13）が誤読されないこと
        yayoi_headerless = pd.DataFrame([
            [1, 100, 1, "20261102", 0, "テスト得意先", "", "", "", "", "", "", "8", "", "1", "商品A", "", "", "13", "10", "", "1000", "10000"],
            [1, 101, 1, "20261102", 0, "テスト得意先", "", "", "", "", "", "", "8", "", "SKU-A", "商品B", "", "", "13", "5", "", "500", "2500"],
        ])
        self.assertIsNone(_parse_amazon_seller_dataframe(yayoi_headerless, "2026年11月.csv"))

        # ヘッダあり弥生CSVも確実に拒否されること
        yayoi_with_header = pd.DataFrame({
            "伝票日付": ["20261102"],
            "得意先名称": ["テスト商事"],
            "数量": [10],
            "金額": [10000],
        })
        self.assertIsNone(_parse_amazon_seller_dataframe(yayoi_with_header, "2026年11月.csv"))

        # 正規の日本語アマゾンセラー売上CSV
        amz_jp = pd.DataFrame({
            "SKU": ["SKU-001", "SKU-002"],
            "注文された商品点数": [10, 5],
            "注文商品の売上額": ["¥11,000", "¥5,500"],
        })
        res_jp = _parse_amazon_seller_dataframe(amz_jp, "amz_2026年11月_アマゾンセラー売上.csv")
        self.assertIsNotNone(res_jp)
        self.assertEqual(len(res_jp), 2)
        self.assertEqual(res_jp["得意先名"].tolist(), ["アマゾンセラー", "アマゾンセラー"])
        self.assertEqual(res_jp["担当者"].tolist(), ["水原", "水原"])
        self.assertEqual(res_jp["年月"].tolist(), ["2026年11月", "2026年11月"])
        self.assertEqual(res_jp["金額"].tolist(), [10000, 5000])
        self.assertEqual(res_jp["_source_file"].tolist(), ["2026年11月_アマゾンセラー売上.csv"] * 2)

        # 正規の英語ヘッダ（ビジネスレポート）
        amz_en = pd.DataFrame({
            "SKU": ["SKU-EN1"],
            "Units Ordered": [2],
            "Ordered Product Sales": ["¥2,200"],
        })
        res_en = _parse_amazon_seller_dataframe(amz_en, "BusinessReport.csv", override_ym="2026年11月")
        self.assertIsNotNone(res_en)
        self.assertEqual(res_en["金額"].tolist(), [2000])
        self.assertEqual(res_en["年月"].tolist(), ["2026年11月"])

    def test_is_amazon_monthly_csv_candidate_avoids_plain_month_name(self):
        # ルート直下の「月」を含む非Amazonファイルは誤判定しない
        self.assertFalse(_is_amazon_monthly_csv_candidate(r"G:\マイドライブ\売上ダッシュボード\2026年11月.csv"))
        self.assertFalse(_is_amazon_monthly_csv_candidate(r"G:\マイドライブ\売上ダッシュボード\11月売上.csv"))
        self.assertFalse(_is_amazon_monthly_csv_candidate(r"G:\マイドライブ\売上ダッシュボード\yayoi_1102.csv"))
        self.assertFalse(_is_amazon_monthly_csv_candidate(r"G:\マイドライブ\売上ダッシュボード\アマゾン売上\yayoi_1102.csv"))
        # 正規のアマゾン月次CSVパスは True
        self.assertTrue(_is_amazon_monthly_csv_candidate(r"G:\マイドライブ\売上ダッシュボード\アマゾン売上\2026年\11月.csv"))
        self.assertTrue(_is_amazon_monthly_csv_candidate("amz_2026年_11月.csv"))
        self.assertTrue(_is_amazon_monthly_csv_candidate("2026年11月_アマゾンセラー売上.csv"))
        self.assertTrue(_is_amazon_monthly_csv_candidate("BusinessReport-2026-11.csv"))

    def test_should_replace_amazon_monthly_cache_guards_catastrophic_drop(self):
        healthy_old = pd.DataFrame({
            "商品コード": [f"SKU-{i:03d}" for i in range(20)],
            "数量": [10] * 20,
            "金額": [100000] * 20,
        })
        corrupt_tiny = pd.DataFrame({
            "商品コード": ["20261102"],
            "数量": [1],
            "金額": [12],
        })
        tiny_drop = pd.DataFrame({
            "商品コード": ["SKU-001"],
            "数量": [1],
            "金額": [1000],
        })
        healthy_updated = pd.DataFrame({
            "商品コード": [f"SKU-{i:03d}" for i in range(22)],
            "数量": [10] * 22,
            "金額": [100000] * 22,
        })
        # 健全データ → ゴミ1行(12円)や異常激減は上書きブロック
        self.assertFalse(_should_replace_amazon_monthly_cache(healthy_old, corrupt_tiny))
        self.assertFalse(_should_replace_amazon_monthly_cache(healthy_old, tiny_drop))
        # 同一内容は再計算不要で False
        self.assertFalse(_should_replace_amazon_monthly_cache(healthy_old, healthy_old.copy()))
        # ゴミ1行(20261102) → 正常データは即復旧許可
        self.assertTrue(_should_replace_amazon_monthly_cache(corrupt_tiny, healthy_old))
        # 通常の確定版更新は許可
        self.assertTrue(_should_replace_amazon_monthly_cache(healthy_old, healthy_updated))


if __name__ == "__main__":
    unittest.main()
