import unittest
from datetime import datetime
import pandas as pd

from core.normalizers import (
    clean_cust_name,
    _exclude_smilekids_cust,
    clean_num,
    clean_code_str,
    convert_staff_name,
    normalize_target_staff_name,
    clean_product_name,
    _is_amazon_ad_csv_name,
    _is_rakuten_item_csv_name,
    _infer_fiscal_year_for_month,
)


class TestNormalizers(unittest.TestCase):
    def test_clean_cust_name_variants(self):
        self.assertEqual(clean_cust_name("  アマゾン　セラー "), "アマゾンセラー")
        self.assertEqual(clean_cust_name("アマゾン ベンダー ホーム"), "アマゾンベンダー（ホーム）")
        self.assertEqual(clean_cust_name("アマゾンベンダーAcc"), "アマゾンベンダー（アクセサリー）")
        self.assertEqual(clean_cust_name("株式会社 テスト商事"), "株式会社テスト商事")
        self.assertEqual(clean_cust_name(None), "")
        self.assertEqual(clean_cust_name("nan"), "")

    def test_exclude_smilekids_cust(self):
        df = pd.DataFrame({"得意先名": ["テスト商事", "スマイルキッズ株式会社", "ｽﾏｲﾙｷｯｽﾞ横浜", "丸藤"]})
        res = _exclude_smilekids_cust(df)
        self.assertEqual(res["得意先名"].tolist(), ["テスト商事", "丸藤"])

    def test_clean_num_and_code(self):
        self.assertEqual(clean_num("¥1,234"), 1234.0)
        self.assertEqual(clean_num("-500"), -500.0)
        self.assertEqual(clean_num(None), 0.0)
        self.assertEqual(clean_code_str("12345.0"), "12345")
        self.assertEqual(clean_code_str("nan"), "")

    def test_staff_and_product_name(self):
        self.assertEqual(convert_staff_name("8.0"), "水原")
        self.assertEqual(convert_staff_name("水原"), "水原")
        self.assertEqual(normalize_target_staff_name("水原 担当"), "水原")
        self.assertEqual(normalize_target_staff_name("社長"), "原")
        self.assertEqual(clean_product_name("【SKU-1】テスト商品（4962644123456）"), "テスト商品")

    def test_csv_name_detectors(self):
        self.assertTrue(_is_amazon_ad_csv_name("12月ベンダー広告.csv"))
        self.assertFalse(_is_amazon_ad_csv_name("2026年12月_アマゾンセラー売上.csv"))
        self.assertTrue(_is_rakuten_item_csv_name("202601_item_list.csv"))
        self.assertFalse(_is_rakuten_item_csv_name("yayoi_1201.csv"))

    def test_infer_fiscal_year_for_month(self):
        # 2026年12月基準：1〜6月の年なしファイルは未来(2027年)にせず直近の過去(2026年)と判定する
        ref_dec = datetime(2026, 12, 9)
        self.assertEqual(_infer_fiscal_year_for_month(7, ref_dt=ref_dec), 2026)
        self.assertEqual(_infer_fiscal_year_for_month(12, ref_dt=ref_dec), 2026)
        self.assertEqual(_infer_fiscal_year_for_month(1, ref_dt=ref_dec), 2026)
        self.assertEqual(_infer_fiscal_year_for_month(6, ref_dt=ref_dec), 2026)

        # 2027年2月基準：1〜2月は2027年、3〜6月はまだ未来なので2026年、7〜12月は2026年
        ref_feb = datetime(2027, 2, 1)
        self.assertEqual(_infer_fiscal_year_for_month(7, ref_dt=ref_feb), 2026)
        self.assertEqual(_infer_fiscal_year_for_month(12, ref_dt=ref_feb), 2026)
        self.assertEqual(_infer_fiscal_year_for_month(1, ref_dt=ref_feb), 2027)
        self.assertEqual(_infer_fiscal_year_for_month(2, ref_dt=ref_feb), 2027)
        self.assertEqual(_infer_fiscal_year_for_month(6, ref_dt=ref_feb), 2026)


if __name__ == "__main__":
    unittest.main()
