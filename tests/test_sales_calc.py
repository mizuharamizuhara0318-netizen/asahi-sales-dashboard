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


if __name__ == "__main__":
    unittest.main()
