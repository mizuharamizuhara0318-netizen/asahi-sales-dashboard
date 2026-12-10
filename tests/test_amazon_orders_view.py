import os
import tempfile
import unittest
import pandas as pd

from views.amazon_orders_view import (
    _parse_fba_ym_from_filename,
    discover_amz_order_files,
    load_amz_order_summary_df,
    build_fba_sku_summary_from_detail,
    build_amz_order_summary_from_detail,
    compute_sku_fee_and_profit,
    compute_sku_unit_comparison,
    enrich_fba_summary_table,
    enrich_amz_order_summary_table,
)


class TestAmazonOrdersView(unittest.TestCase):
    def test_parse_fba_ym_from_filename(self):
        self.assertEqual(_parse_fba_ym_from_filename("2026年04月_Amazon注文明細.csv"), "2026年04月")
        self.assertEqual(_parse_fba_ym_from_filename("2026-4_FBA出荷.csv"), "2026年04月")
        self.assertEqual(_parse_fba_ym_from_filename("2026_12月_集計.csv"), "2026年12月")
        self.assertIsNone(_parse_fba_ym_from_filename("no_date.csv"))
        self.assertIsNone(_parse_fba_ym_from_filename(None))

    def test_build_order_and_fba_summary_from_detail(self):
        ord_detail = pd.DataFrame([
            {
                "SKU": "SKU-A", "ASIN": "B001", "商品名": "商品A", "Amazon注文番号": "O-1",
                "注文数量": 2, "商品金額(税込)": 2200, "商品税額": 200, "配送料": 0, "B2B注文": "B2B",
            },
            {
                "SKU": "SKU-A", "ASIN": "B001", "商品名": "商品A", "Amazon注文番号": "O-2",
                "注文数量": 3, "商品金額(税込)": 3300, "商品税額": 300, "配送料": 0, "B2B注文": "",
            },
            {
                "SKU": "SKU-B", "ASIN": "B002", "商品名": "商品B", "Amazon注文番号": "O-3",
                "注文数量": 1, "商品金額(税込)": 1100, "商品税額": 100, "配送料": 0, "B2B注文": "",
            },
        ])
        ord_sum = build_amz_order_summary_from_detail(ord_detail)
        self.assertEqual(ord_sum["SKU"].tolist(), ["SKU-A", "SKU-B"])
        self.assertEqual(int(ord_sum.iloc[0]["注文数量合計"]), 5)
        self.assertEqual(int(ord_sum.iloc[0]["商品金額合計(税込)"]), 5500)
        self.assertEqual(int(ord_sum.iloc[0]["商品金額合計(税抜)"]), 5000)
        self.assertEqual(int(ord_sum.iloc[0]["B2B数量合計"]), 2)
        self.assertTrue(build_amz_order_summary_from_detail(None).empty)

        fba_detail = pd.DataFrame([
            {"SKU": "SKU-A", "商品名": "商品A", "Amazon注文番号": "O-1", "出荷数量": 4, "商品金額": 4400, "商品税額": 400, "配送料": 0},
            {"SKU": "SKU-A", "商品名": "商品A", "Amazon注文番号": "O-2", "出荷数量": 1, "商品金額": 1100, "商品税額": 100, "配送料": 0},
        ])
        fba_sum = build_fba_sku_summary_from_detail(fba_detail)
        self.assertEqual(int(fba_sum.iloc[0]["出荷件数"]), 2)
        self.assertEqual(int(fba_sum.iloc[0]["出荷数量合計"]), 5)

    def test_compute_sku_fee_and_profit_priority_fallback(self):
        default_cfg = {"ref_rate": 0.10, "ful_unit": 434.0, "pts_rate": 0.01, "sto_unit": 15.0}
        cost_map = {"SKU-A": 500.0}
        excel_map = {"SKU-A": {"ref_yen": 150, "ful_yen": 400, "pts_yen": 15, "sto_yen": 20, "cost_yen": 600}}
        sp_fee_map = {"SKU-A": {"qty": 2, "ref": 300, "ful": 820, "pts": 20, "sto": 0}}
        sp_est_map = {"SKU-A": {"est_price": 1500, "ref_est": 150, "ful_est": 410, "sto_est": 25}}

        # 1) auto: SP-API実績優先＋倉庫料0時はSP見積の倉庫料で補完＋原価はcost_master優先
        r_auto = compute_sku_fee_and_profit(
            "SKU-A", 4, 6000, 6000, excel_map, cost_map, sp_fee_map, "auto", default_cfg, sp_est_map=sp_est_map
        )
        self.assertEqual(r_auto["手数料根拠"], "SP-API実績(Finances)")
        self.assertEqual(r_auto["販売手数料"], 600)
        self.assertEqual(r_auto["出荷手数料"], 1640)
        self.assertEqual(r_auto["倉庫手数料"], 100)  # 25 * 4
        self.assertEqual(r_auto["商品原価"], 2000)   # 500 * 4

        # 2) sp_est: 売価比で出荷/販売手数料を算出
        r_est = compute_sku_fee_and_profit(
            "SKU-A", 1, 3000, 3000, excel_map, cost_map, sp_fee_map, "sp_est", default_cfg, sp_est_map=sp_est_map
        )
        self.assertEqual(r_est["手数料根拠"], "SP-API見積(Fees API)")
        self.assertEqual(r_est["販売手数料"], 300)  # 150 * (3000/1500)

        # 3) excel / default
        r_ex = compute_sku_fee_and_profit("SKU-A", 1, 1500, 1500, excel_map, {}, {}, "excel", default_cfg)
        self.assertEqual(r_ex["手数料根拠"], "利益計算Excel")
        self.assertEqual(r_ex["商品原価"], 600)

        r_def = compute_sku_fee_and_profit("SKU-NONE", 1, 1000, 1000, {}, {}, {}, "default", default_cfg)
        self.assertEqual(r_def["手数料根拠"], "既定値試算")
        self.assertEqual(r_def["原価利益率"], "-")

    def test_compute_sku_unit_comparison_statuses(self):
        default_cfg = {"ref_rate": 0.10, "ful_unit": 434.0, "pts_rate": 0.01, "sto_unit": 15.0}
        excel_map = {"SKU-OK": {"ref_yen": 150, "ful_yen": 400, "pts_yen": 15, "sto_yen": 15, "cost_yen": 500}}
        cost_map = {"SKU-OK": 500.0, "SKU-UNREG": 500.0}

        # 一致
        c_ok = compute_sku_unit_comparison(
            "SKU-OK", 1500, excel_map, cost_map, {}, {}, "excel", default_cfg
        )
        self.assertEqual(c_ok["status"], "✅ Excelと一致")

        # ズレあり（SP実績の出荷手数料がExcel 400円に対し550円＝+150円ズレ）
        sp_diff = {"SKU-OK": {"qty": 1, "ref": 150, "ful": 550, "pts": 15, "sto": 15}}
        c_diff = compute_sku_unit_comparison(
            "SKU-OK", 1500, excel_map, cost_map, sp_diff, {}, "auto", default_cfg, diff_thresh_yen=50
        )
        self.assertEqual(c_diff["status"], "⚠️ Excelとズレあり")
        self.assertTrue(any("出荷手数料" in a for a in c_diff["alert_items"]))

        # Excel未登録
        c_unreg = compute_sku_unit_comparison(
            "SKU-UNREG", 1500, excel_map, cost_map, {}, {}, "auto", default_cfg
        )
        self.assertEqual(c_unreg["status"], "📝 Excel未登録")

        # 原価未登録
        c_nocost = compute_sku_unit_comparison(
            "SKU-NOCOST", 1500, excel_map, cost_map, {}, {}, "auto", default_cfg
        )
        self.assertEqual(c_nocost["status"], "🚨 原価未登録")

    def test_enrich_order_and_fba_summary_tables(self):
        ord_sum = pd.DataFrame([
            {"SKU": "SKU-1", "商品名": "元名1", "注文明細件数": 2, "注文数量合計": 3, "商品金額合計(税込)": 3000, "商品金額合計(税抜)": 2727, "B2B数量合計": 1},
            {"SKU": "SKU-2", "商品名": "元名2", "注文明細件数": 1, "注文数量合計": 1, "商品金額合計(税込)": 2000, "商品金額合計(税抜)": 1818, "B2B数量合計": 0},
        ])
        e_ord = enrich_amz_order_summary_table(ord_sum, sku_name_map={"SKU-1": "SKUマスタ名"}, code_to_name={"SKU-2": "JAN名2"})
        self.assertEqual(e_ord["社内商品名"].tolist(), ["SKUマスタ名", "JAN名2"])
        self.assertEqual(e_ord["構成比"].tolist(), ["75.0%", "25.0%"])
        self.assertEqual(e_ord["平均単価(税込)"].tolist(), [1000, 2000])

        fba_sum = pd.DataFrame([
            {"SKU": "SKU-1", "商品名": "元名1", "出荷件数": 2, "出荷数量合計": 4, "商品金額合計": 4000, "配送料合計": 0},
        ])
        e_fba = enrich_fba_summary_table(fba_sum, sku_name_map={}, code_to_name={})
        self.assertEqual(e_fba["社内商品名"].tolist(), ["元名1"])
        self.assertEqual(e_fba["構成比"].tolist(), ["100.0%"])

    def test_discover_amz_order_files_includes_past_year_subfolders(self):
        with tempfile.TemporaryDirectory() as tmpd:
            base_share = os.path.join(tmpd, "share")
            ship_dir = os.path.join(base_share, "アマゾン出荷")
            sales_2026 = os.path.join(base_share, "アマゾン売上", "2026年")
            sales_2025 = os.path.join(base_share, "アマゾン売上", "2025年")
            daily_dir = os.path.join(base_share, "アマゾン売上", "日別", "2026年", "11月")
            sync_dir = os.path.join(tmpd, "sync")
            cache_dir = os.path.join(tmpd, "ship_cache")
            base_dir = os.path.join(tmpd, "base")
            for d in (ship_dir, sales_2026, sales_2025, daily_dir, sync_dir, cache_dir, base_dir):
                os.makedirs(d, exist_ok=True)

            # 2026年12月: SP-API 注文明細
            open(os.path.join(ship_dir, "2026年12月_Amazon注文明細.csv"), "w", encoding="utf-8-sig").close()
            # 2026年11月: アマゾン売上/2026年/11月.csv（過去月フォールバック対象）
            p_nov = os.path.join(sales_2026, "11月.csv")
            with open(p_nov, "w", encoding="utf-8-sig") as fp:
                fp.write('SKU,タイトル,注文された商品点数,注文商品の売上額\nSKU-1,テスト商品,10,"¥11,000"\n')
            # 2025年12月: アマゾン売上/2025年/2025年12月.csv
            open(os.path.join(sales_2025, "2025年12月.csv"), "w", encoding="utf-8-sig").close()
            # クラウド同期キャッシュの amz_2026年_10月.csv
            open(os.path.join(sync_dir, "amz_2026年_10月.csv"), "w", encoding="utf-8-sig").close()
            # 除外すべきファイル（日別・広告・弥生）
            open(os.path.join(daily_dir, "11-01.csv"), "w", encoding="utf-8-sig").close()
            open(os.path.join(sales_2026, "11月セラー広告.csv"), "w", encoding="utf-8-sig").close()
            open(os.path.join(sync_dir, "yayoi_1102.csv"), "w", encoding="utf-8-sig").close()

            ctx = {
                "BASE_SHARE": base_share,
                "AMZ_SHIP_CACHE_DIR": cache_dir,
                "GDRIVE_SYNC_DIR": sync_dir,
                "BASE_DIR": base_dir,
            }
            m = discover_amz_order_files(ctx)
            self.assertIn("2026年12月", m)
            self.assertIsNotNone(m["2026年12月"]["detail"])
            self.assertIn("2026年11月", m)
            self.assertEqual(m["2026年11月"]["sales_fallback"], p_nov)
            self.assertIn("2026年10月", m)
            self.assertIn("2025年12月", m)

            # フォールバックCSVが load_amz_order_summary_df で正しく読めること
            load_amz_order_summary_df.clear()
            df_nov = load_amz_order_summary_df(p_nov, os.path.getmtime(p_nov))
            self.assertEqual(len(df_nov), 1)
            self.assertEqual(df_nov.iloc[0]["SKU"], "SKU-1")
            self.assertEqual(int(df_nov.iloc[0]["注文数量合計"]), 10)
            self.assertEqual(int(df_nov.iloc[0]["商品金額合計(税込)"]), 11000)
            self.assertEqual(int(df_nov.iloc[0]["商品金額合計(税抜)"]), 10000)


if __name__ == "__main__":
    unittest.main()
