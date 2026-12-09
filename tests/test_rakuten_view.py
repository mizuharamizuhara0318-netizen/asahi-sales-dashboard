import os
import tempfile
import unittest
import pandas as pd

from views.rakuten_view import (
    _extract_rakuten_ym_from_meta_or_name,
    _shift_ym_ja,
    _diagnose_rakuten_items,
    _classify_rk_decline_driver,
    build_rakuten_notebook_markdown,
)


class TestRakutenView(unittest.TestCase):
    def test_shift_ym_ja(self):
        self.assertEqual(_shift_ym_ja("2026年01月", -12), "2025年01月")
        self.assertEqual(_shift_ym_ja("2026年01月", -1), "2025年12月")
        self.assertEqual(_shift_ym_ja("2025年12月", 1), "2026年01月")
        self.assertEqual(_shift_ym_ja("2026年11月", -3), "2026年08月")

    def test_extract_rakuten_ym_from_meta_or_name(self):
        # 1) ダミーCSV内の「表示期間」行から抽出
        with tempfile.TemporaryDirectory() as tmpd:
            dummy_p = os.path.join(tmpd, "dummy_item_list.csv")
            with open(dummy_p, "w", encoding="utf-8-sig") as fp:
                fp.write("店舗名,テスト店\n")
                fp.write("データ種別,商品分析\n")
                fp.write("表示期間,2025年01月から2025年01月\n")
                fp.write("商品名,アクセス人数,転換率\n")
            ym, period_raw = _extract_rakuten_ym_from_meta_or_name(dummy_p)
            self.assertEqual(ym, "2025年01月")
            self.assertIn("2025年01月", period_raw)

        # 2) ファイル名・親フォルダ名から抽出（ファイル未存在パス）
        ym2, _ = _extract_rakuten_ym_from_meta_or_name("202603_item_list.csv")
        self.assertEqual(ym2, "2026年03月")
        ym3, _ = _extract_rakuten_ym_from_meta_or_name(r"C:\dummy\2024年\5月.csv")
        self.assertEqual(ym3, "2024年05月")

    def test_diagnose_rakuten_items_categories_and_opportunity_loss(self):
        rk_df = pd.DataFrame([
            # 1) 欠品・在庫切れ損失
            {
                "商品番号": "sk-001", "商品名": "欠品テスト商品", "売上": 20000, "売上件数": 10, "売上個数": 10,
                "アクセス人数": 100, "転換率_num": 10.0, "客単価": 2000, "リピート購入件数": 2,
                "滞在時間_秒": 80, "直帰率_num": 40.0, "お気に入り登録": 5, "お気に入り累計": 20,
                "お気に入り率_num": 5.0, "レビュー評価": 4.5, "総レビュー数": 10, "在庫数": 0, "在庫0日日数": 10,
            },
            # 2) 高アクセス×低転換
            {
                "商品番号": "sk-002", "商品名": "低転換テスト商品", "売上": 1000, "売上件数": 1, "売上個数": 1,
                "アクセス人数": 200, "転換率_num": 0.5, "客単価": 1000, "リピート購入件数": 0,
                "滞在時間_秒": 40, "直帰率_num": 85.0, "お気に入り登録": 10, "お気に入り累計": 120,
                "お気に入り率_num": 5.0, "レビュー評価": 3.2, "総レビュー数": 5, "在庫数": 30, "在庫0日日数": 0,
            },
            # 3) 高転換×露出不足
            {
                "商品番号": "sk-003", "商品名": "隠れヒット商品", "売上": 6000, "売上件数": 3, "売上個数": 3,
                "アクセス人数": 20, "転換率_num": 15.0, "客単価": 2000, "リピート購入件数": 1,
                "滞在時間_秒": 90, "直帰率_num": 30.0, "お気に入り登録": 2, "お気に入り累計": 10,
                "お気に入り率_num": 10.0, "レビュー評価": 4.8, "総レビュー数": 3, "在庫数": 50, "在庫0日日数": 0,
            },
            # 4) 主力エース
            {
                "商品番号": "sk-004", "商品名": "エース商品", "売上": 100000, "売上件数": 50, "売上個数": 60,
                "アクセス人数": 500, "転換率_num": 10.0, "客単価": 2000, "リピート購入件数": 15,
                "滞在時間_秒": 100, "直帰率_num": 35.0, "お気に入り登録": 20, "お気に入り累計": 200,
                "お気に入り率_num": 4.0, "レビュー評価": 4.6, "総レビュー数": 40, "在庫数": 100, "在庫0日日数": 0,
            },
            # 5) アクセス不足（埋没・未販売）
            {
                "商品番号": "sk-005", "商品名": "埋没商品", "売上": 0, "売上件数": 0, "売上個数": 0,
                "アクセス人数": 5, "転換率_num": 0.0, "客単価": 0, "リピート購入件数": 0,
                "滞在時間_秒": 30, "直帰率_num": 60.0, "お気に入り登録": 0, "お気に入り累計": 0,
                "お気に入り率_num": 0.0, "レビュー評価": 0.0, "総レビュー数": 0, "在庫数": 20, "在庫0日日数": 0,
            },
            # 6) アクセス0（未稼働）
            {
                "商品番号": "sk-006", "商品名": "未稼働商品", "売上": 0, "売上件数": 0, "売上個数": 0,
                "アクセス人数": 0, "転換率_num": 0.0, "客単価": 0, "リピート購入件数": 0,
                "滞在時間_秒": 0, "直帰率_num": 0.0, "お気に入り登録": 0, "お気に入り累計": 0,
                "お気に入り率_num": 0.0, "レビュー評価": 0.0, "総レビュー数": 0, "在庫数": 10, "在庫0日日数": 0,
            },
            # 7) 安定稼働（少量売上）
            {
                "商品番号": "sk-007", "商品名": "少量稼働商品", "売上": 1500, "売上件数": 1, "売上個数": 1,
                "アクセス人数": 25, "転換率_num": 4.0, "客単価": 1500, "リピート購入件数": 0,
                "滞在時間_秒": 60, "直帰率_num": 50.0, "お気に入り登録": 1, "お気に入り累計": 2,
                "お気に入り率_num": 4.0, "レビュー評価": 4.0, "総レビュー数": 1, "在庫数": 15, "在庫0日日数": 0,
            },
        ])

        diag = _diagnose_rakuten_items(rk_df, min_access_th=30, low_cvr_th=2.0, high_cvr_th=5.0, stockout_days_th=3, n_months=1)
        by_code = diag.set_index("商品番号")

        self.assertTrue(by_code.loc["sk-001", "診断区分"].startswith("🚨"))
        self.assertGreater(int(by_code.loc["sk-001", "推定機会損失"]), 0)
        self.assertTrue(by_code.loc["sk-002", "診断区分"].startswith("🔥"))
        self.assertGreater(int(by_code.loc["sk-002", "推定機会損失"]), 0)
        self.assertTrue(by_code.loc["sk-003", "診断区分"].startswith("💎"))
        self.assertGreater(int(by_code.loc["sk-003", "推定機会損失"]), 0)
        self.assertTrue(by_code.loc["sk-004", "診断区分"].startswith("🌟"))
        self.assertTrue(by_code.loc["sk-005", "診断区分"].startswith("🧊"))
        self.assertTrue(by_code.loc["sk-006", "診断区分"].startswith("💤"))
        self.assertTrue(by_code.loc["sk-007", "診断区分"].startswith("✅"))

    def test_classify_rk_decline_driver(self):
        self.assertEqual(
            _classify_rk_decline_driver({"当期売上": 0, "比較売上": 10000, "当期アクセス": 50, "比較アクセス": 50, "当期CVR": 0.0, "比較CVR": 5.0, "当期欠品日": 12}),
            "🚨 欠品で売上消滅",
        )
        self.assertEqual(
            _classify_rk_decline_driver({"当期売上": 0, "比較売上": 10000, "当期アクセス": 5, "比較アクセス": 100, "当期CVR": 0.0, "比較CVR": 5.0, "当期欠品日": 0}),
            "🔴 露出激減で消滅",
        )
        self.assertEqual(
            _classify_rk_decline_driver({"当期売上": 5000, "比較売上": 0, "当期アクセス": 30, "比較アクセス": 0, "当期CVR": 5.0, "比較CVR": 0.0, "当期欠品日": 0}),
            "✨ 新規ヒット",
        )
        self.assertEqual(
            _classify_rk_decline_driver({"当期売上": 5000, "比較売上": 10000, "当期アクセス": 50, "比較アクセス": 100, "当期CVR": 5.0, "比較CVR": 5.0, "当期欠品日": 0}),
            "👀 アクセス減が主因",
        )
        self.assertEqual(
            _classify_rk_decline_driver({"当期売上": 5000, "比較売上": 10000, "当期アクセス": 100, "比較アクセス": 100, "当期CVR": 2.0, "比較CVR": 5.0, "当期欠品日": 0}),
            "🎯 転換率悪化が主因",
        )

    def test_build_rakuten_notebook_markdown_with_comparison(self):
        cur = pd.DataFrame([
            {
                "_item_key": "ID1", "商品番号": "sk-001", "商品名": "テスト商品A", "売上": 15000, "売上件数": 5, "売上個数": 6,
                "アクセス人数": 100, "転換率_num": 5.0, "客単価": 3000, "リピート購入件数": 1,
                "滞在時間_秒": 70, "直帰率_num": 40.0, "お気に入り登録": 3, "お気に入り累計": 15,
                "お気に入り率_num": 3.0, "レビュー評価": 4.5, "総レビュー数": 8, "在庫数": 20, "在庫0日日数": 0,
            },
            {
                "_item_key": "ID2", "商品番号": "sk-002", "商品名": "テスト商品B", "売上": 2000, "売上件数": 1, "売上個数": 1,
                "アクセス人数": 120, "転換率_num": 0.83, "客単価": 2000, "リピート購入件数": 0,
                "滞在時間_秒": 45, "直帰率_num": 82.0, "お気に入り登録": 6, "お気に入り累計": 50,
                "お気に入り率_num": 5.0, "レビュー評価": 3.5, "総レビュー数": 4, "在庫数": 10, "在庫0日日数": 0,
            },
        ])
        cmp_df = pd.DataFrame([
            {
                "_item_key": "ID1", "商品番号": "sk-001", "商品名": "テスト商品A", "売上": 10000, "売上件数": 4, "売上個数": 4,
                "アクセス人数": 80,
            },
            {
                "_item_key": "ID2", "商品番号": "sk-002", "商品名": "テスト商品B", "売上": 8000, "売上件数": 4, "売上個数": 4,
                "アクセス人数": 120,
            },
        ])
        diag = _diagnose_rakuten_items(cur, min_access_th=30, low_cvr_th=2.0, high_cvr_th=5.0, stockout_days_th=3, n_months=1)
        md = build_rakuten_notebook_markdown(
            diag, "2026年11月", "2025年11月", cmp_df, 30, 2.0, 5.0, own_only=True
        )
        self.assertIn("# 楽天市場 商品分析＆売れない原因診断レポート（2026年11月）", md)
        self.assertIn("自社商品（スマイルキッズ/SK）のみ", md)
        self.assertIn("## 8. 過去比較（2025年11月 → 2026年11月）売上ダウン TOP25", md)
        self.assertIn("## 9. 過去比較（2025年11月 → 2026年11月）売上アップ TOP25", md)
        self.assertIn("sk-001", md)
        self.assertIn("sk-002", md)


if __name__ == "__main__":
    unittest.main()
