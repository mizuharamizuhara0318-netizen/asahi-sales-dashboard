import os
import tempfile
import unittest
import pandas as pd

from views.amazon_research_view import (
    _clean_ss_pct,
    _format_amz_file_label,
    _vec_clean_num,
    _vec_clean_ss_pct,
    _parse_one_sellersprite_excel,
    _get_amz_research_base_cached,
    build_amazon_research_notebook_markdown,
)


class TestAmazonResearchView(unittest.TestCase):
    def test_format_amz_file_label(self):
        self.assertEqual(_format_amz_file_label("商品リサーチ-2026.11.xlsx"), "商品リサーチ-2026年11月")
        self.assertEqual(_format_amz_file_label("商品リサーチ_202605.xlsx"), "商品リサーチ-2026年5月")
        self.assertEqual(_format_amz_file_label("Competitor_ShopA.xlsx"), "Competitor_ShopA")

    def test_clean_ss_pct_and_vec_clean(self):
        self.assertAlmostEqual(_clean_ss_pct("15.5%"), 15.5)
        self.assertAlmostEqual(_clean_ss_pct(0.25), 25.0)
        self.assertAlmostEqual(_clean_ss_pct("-"), 0.0)

        s_num = _vec_clean_num(pd.Series(["¥1,200", "300", None, "-50"]))
        self.assertEqual(s_num.tolist(), [1200.0, 300.0, 0.0, -50.0])

        s_pct = _vec_clean_ss_pct(pd.Series(["12.5%", "0.3", "-0.1", ""]))
        self.assertEqual([round(x, 1) for x in s_pct.tolist()], [12.5, 30.0, -10.0, 0.0])

    def test_parse_one_sellersprite_excel_with_dummy_workbook(self):
        with tempfile.TemporaryDirectory() as tmpd:
            dummy_xlsx = os.path.join(tmpd, "商品リサーチ-2026.11.xlsx")
            df_in = pd.DataFrame([
                {
                    "ASIN": "B0DUMMY001",
                    "親ASIN": "",
                    "ブランド": "テストブランド",
                    "タイトル": "簡易トイレ 防災セット",
                    "強み": "コンパクト設計",
                    "製品概要": "非常用",
                    "親カテゴリー": "DIY・工具",
                    "子カテゴリー": "防災用品",
                    "月間販売数": "1,200",
                    "月間販売額(円)": "¥2,400,000",
                    "価格(円)": "¥2,000",
                    "月間販売数前月比成長率": "0.15",
                    "評価値": "3.8",
                    "評価数": "45",
                    "月間評価値増加数": "5",
                    "FBA(円)": "450",
                    "粗利益": "35%",
                    "出品日付": "2026-06-01 00:00:00",
                    "セラー所在地": "JP",
                }
            ])
            df_in.to_excel(dummy_xlsx, sheet_name="Product", index=False)

            parsed = _parse_one_sellersprite_excel(("商品リサーチ-2026.11.xlsx", dummy_xlsx))
            self.assertIsNotNone(parsed)
            bn, df_out = parsed
            self.assertEqual(bn, "商品リサーチ-2026.11.xlsx")
            self.assertEqual(len(df_out), 1)
            self.assertEqual(df_out["親ASIN"].iloc[0], "B0DUMMY001")
            self.assertEqual(int(df_out["月間販売数"].iloc[0]), 1200)
            self.assertEqual(int(df_out["月間販売額"].iloc[0]), 2400000)
            self.assertEqual(int(df_out["価格"].iloc[0]), 2000)
            self.assertAlmostEqual(float(df_out["前月比成長率"].iloc[0]), 15.0, places=1)
            self.assertEqual(df_out["表示グループ"].iloc[0], "商品リサーチ-2026年11月")
            self.assertIn("簡易トイレ", df_out["_search_blob"].iloc[0])

    def test_get_amz_research_base_cached_dedup_and_pcat_map(self):
        sample = pd.DataFrame([
            {"ASIN": "A1", "親ASIN": "P1", "ブランド": "BR1", "メイン画像": "https://img/1.jpg", "親カテゴリー": "ホーム", "表示グループ": "G1"},
            {"ASIN": "A2", "親ASIN": "P1", "ブランド": "BR1", "メイン画像": "https://img/2.jpg", "親カテゴリー": "ホーム", "表示グループ": "G1"},
            {"ASIN": "A3", "親ASIN": "P3", "ブランド": "BR1", "メイン画像": "https://img/1.jpg", "親カテゴリー": "ホーム", "表示グループ": "G1"},
            {"ASIN": "A4", "親ASIN": "P4", "ブランド": "BR2", "メイン画像": "https://img/4.jpg", "親カテゴリー": "防災", "表示グループ": "G1"},
        ])
        _get_amz_research_base_cached.clear()
        dedup_df, pcat_map = _get_amz_research_base_cached(len(sample), "sig1", "（すべてのデータ合算）", True, _res_df=sample)
        # A2(同親ASIN) と A3(同ブランド×同画像) が除去され A1, A4 の2件が残る
        self.assertEqual(dedup_df["ASIN"].tolist(), ["A1", "A4"])
        self.assertEqual(pcat_map["ホーム (1件)"], "ホーム")
        self.assertEqual(pcat_map["防災 (1件)"], "防災")

        raw_df, _ = _get_amz_research_base_cached(len(sample), "sig1", "（すべてのデータ合算）", False, _res_df=sample)
        self.assertEqual(len(raw_df), 4)

    def test_build_amazon_research_notebook_markdown(self):
        w_df = pd.DataFrame([
            {
                "ASIN": "B0TEST1", "ブランド": "BR-A", "タイトル": "テスト防災グッズA",
                "子カテゴリー": "防災用品", "価格": 2000, "月間販売数": 500, "月間販売額": 1000000,
                "評価値": 3.7, "評価数": 30, "月間レビュー増": 4, "前月比成長率": 20.0,
                "出品日付": "2026-05-01", "セラー所在地": "JP", "商品サイズ区分": "小型",
                "URL": "https://www.amazon.co.jp/dp/B0TEST1", "強み": "軽量で省スペース", "製品概要": "災害備蓄向け",
            }
        ])
        md = build_amazon_research_notebook_markdown(
            w_df,
            {"file": "商品リサーチ-2026年11月", "preset": "隙間商品", "pcat": "DIY", "subcat": "防災用品", "kw": "防災", "brand": "すべて", "loc": "JP", "sort": "月間販売数"},
        )
        self.assertIn("# Amazon売れ筋リサーチ 市場・競合分析レポート", md)
        self.assertIn("B0TEST1", md)
        self.assertIn("軽量で省スペース", md)
        self.assertIn("## 3. 子カテゴリー別 売れ筋集計", md)

        empty_md = build_amazon_research_notebook_markdown(w_df.iloc[0:0], {})
        self.assertIn("※該当商品はありませんでした。", empty_md)


if __name__ == "__main__":
    unittest.main()
