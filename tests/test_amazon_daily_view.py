# -*- coding: utf-8 -*-
"""
views/amazon_daily_view.py のダミーデータ単体テスト（Step 3-10）
※実データCSV/Parquet・認証情報・外部API通信は一切使用しない
"""
import io
import unittest

from views.amazon_daily_view import (
    parse_month_day_from_csv_name,
    parse_ymd_from_daily_csv_path,
    read_seller_daily_business_report,
    _calc_sp_tax_inc_amount,
    _parse_sp_all_orders_tsv_app,
)


class TestAmazonDailyView(unittest.TestCase):
    def test_parse_month_day_from_csv_name(self):
        self.assertEqual(parse_month_day_from_csv_name("2026-04-05.csv"), (4, 5))
        self.assertEqual(parse_month_day_from_csv_name("2026年4月5日.csv"), (4, 5))
        self.assertEqual(parse_month_day_from_csv_name("4-5.csv"), (4, 5))
        self.assertEqual(parse_month_day_from_csv_name("5日.csv", default_month=4), (4, 5))
        # BusinessReport-DD-MM-YY.csv は誤認防止のため (None, None)
        self.assertEqual(parse_month_day_from_csv_name("BusinessReport-05-04-26.csv"), (None, None))
        self.assertEqual(parse_month_day_from_csv_name("unknown.csv"), (None, None))

    def test_parse_ymd_from_daily_csv_path(self):
        self.assertEqual(
            parse_ymd_from_daily_csv_path("アマゾン売上/日別/2026年/4月/4-5.csv"),
            (2026, 4, 5),
        )
        self.assertEqual(
            parse_ymd_from_daily_csv_path(r"G:\マイドライブ\アマゾン売上\日別\2025年\5月\5.csv"),
            (2025, 5, 5),
        )
        self.assertEqual(
            parse_ymd_from_daily_csv_path("アマゾン売上/日別/2026年/4月/BusinessReport-05-04-26.csv"),
            (None, None, None),
        )
        self.assertEqual(
            parse_ymd_from_daily_csv_path("13-40.csv"),
            (None, None, None),
        )

    def test_calc_sp_tax_inc_amount(self):
        # 外税10%
        self.assertAlmostEqual(_calc_sp_tax_inc_amount(1000, 100), 1100.0, places=2)
        # 内税10%（1100円のうち税100円）
        self.assertAlmostEqual(_calc_sp_tax_inc_amount(1100, 100), 1100.0, places=2)
        # 外税8%
        self.assertAlmostEqual(_calc_sp_tax_inc_amount(1000, 80), 1080.0, places=2)
        # 内税8%
        self.assertAlmostEqual(_calc_sp_tax_inc_amount(1080, 80), 1080.0, places=2)
        # 税0・価格0・None
        self.assertEqual(_calc_sp_tax_inc_amount(1000, 0), 1000.0)
        self.assertEqual(_calc_sp_tax_inc_amount(0, 0), 0.0)
        self.assertEqual(_calc_sp_tax_inc_amount(None, None), 0.0)

    def test_parse_sp_all_orders_tsv_app(self):
        tsv_lines = [
            "amazon-order-id\tpurchase-date\torder-status\titem-status\tsales-channel\tsku\tasin\tproduct-name\tquantity\titem-price\titem-tax\tshipping-price\tis-business-order\tfulfillment-channel",
            # 1) 正常（UTC 16:30 -> JST 翌日01:30、外税10% -> 2200、B2B=true）
            "503-0001\t2026-12-09T16:30:00Z\tShipped\tShipped\tAmazon.co.jp\tSKU-A\tB00001\tライトA\t2\t2000\t200\t0\ttrue\tAmazon",
            # 2) キャンセル -> 除外
            "503-0002\t2026-12-10T01:00:00Z\tCancelled\tCancelled\tAmazon.co.jp\tSKU-B\tB00002\tキャンセル品\t1\t1000\t100\t0\tfalse\tAmazon",
            # 3) Non-Amazon -> 除外
            "503-0003\t2026-12-10T02:00:00Z\tShipped\tShipped\tNon-Amazon\tSKU-C\tB00003\tマルチチャネル\t1\t0\t0\t0\tfalse\tAmazon",
            # 4) 数量0 -> 除外
            "503-0004\t2026-12-10T03:00:00Z\tPending\tUnshipped\tAmazon.co.jp\tSKU-D\tB00004\t数量ゼロ\t0\t1000\t100\t0\tfalse\tAmazon",
        ]
        raw_bytes = "\n".join(tsv_lines).encode("utf-8-sig")
        rows = _parse_sp_all_orders_tsv_app(raw_bytes)
        self.assertEqual(len(rows), 1)
        r0 = rows[0]
        self.assertEqual(r0["order_id"], "503-0001")
        self.assertEqual(r0["purchase_ymd"], "2026-12-10")
        self.assertEqual(r0["purchase_dt_jst"], "2026/12/10 01:30:00")
        self.assertEqual(r0["qty"], 2)
        self.assertAlmostEqual(r0["amount"], 2200.0, places=2)
        self.assertTrue(r0["is_b2b"])

        self.assertEqual(_parse_sp_all_orders_tsv_app(b""), [])

    def test_read_seller_daily_business_report(self):
        csv_text = (
            "(子) ASIN,SKU,タイトル,セッション数 - 合計,セッション数 - 合計 - B2B,ページビュー - 合計,"
            "おすすめ出品の獲得率,注文された商品点数,注文された商品点数 - B2B,注文商品の売上額,注文商品の売上額 - B2B\n"
            'B000111,SKU-100,防災ライト,"1,200",50,"1,500",98.5%,15,2,"¥15,000","¥2,000"\n'
        )
        parsed, raw = read_seller_daily_business_report(io.BytesIO(csv_text.encode("utf-8-sig")))
        self.assertEqual(len(parsed), 1)
        self.assertEqual(len(raw), 1)
        r0 = parsed.iloc[0]
        self.assertEqual(r0["asin"], "B000111")
        self.assertEqual(r0["sku"], "SKU-100")
        self.assertEqual(int(r0["qty"]), 15)
        self.assertEqual(int(r0["sales"]), 15000)
        self.assertEqual(int(r0["sess"]), 1200)
        self.assertEqual(int(r0["pv"]), 1500)
        self.assertAlmostEqual(float(r0["buybox"]), 0.985, places=4)


if __name__ == "__main__":
    unittest.main()
