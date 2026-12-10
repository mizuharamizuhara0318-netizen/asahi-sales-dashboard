from datetime import datetime
import unittest
import pandas as pd

from views.amazon_ads_view import (
    _parse_ad_ym_from_filename,
    _extract_sku_from_ad_campaign,
    _lookup_sku_in_map,
    _build_amazon_hist_price_maps,
    _evaluate_amazon_ads_profitability,
    _compute_ad_dataset_hash,
    _build_ad_snapshot,
    _compute_ad_roas_news,
)


class TestAmazonAdsView(unittest.TestCase):
    def test_parse_ad_ym_from_filename_variants(self):
        ref = datetime(2026, 12, 9)
        ym1, exp1 = _parse_ad_ym_from_filename("１１月セラー広告.csv", ref_dt=ref)
        self.assertEqual(ym1, "2026年11月")
        self.assertTrue(exp1)

        ym2, exp2 = _parse_ad_ym_from_filename("2025年12月ベンダー広告.csv", ref_dt=ref)
        self.assertEqual(ym2, "2025年12月")
        self.assertTrue(exp2)

        ym3, exp3 = _parse_ad_ym_from_filename("campaign_export.csv", ref_dt=ref)
        self.assertEqual(ym3, "2026年12月")
        self.assertFalse(exp3)

    def test_extract_sku_and_lookup_map(self):
        self.assertEqual(_extract_sku_from_ad_campaign("ＡＢＯー０１_オート広告"), "ABO-01")
        self.assertEqual(_extract_sku_from_ad_campaign("SP_AKD-100_手動"), "AKD-100")

        cost_map = {"ABO-01": 500.0, "AKD-100-BK": 300.0, "AKD-100-WH": 500.0}
        v_exact, is_exact = _lookup_sku_in_map("ABO-01", cost_map)
        self.assertEqual((v_exact, is_exact), (500.0, True))
        v_pref, is_pref_exact = _lookup_sku_in_map("AKD-100", cost_map)
        self.assertAlmostEqual(v_pref, 400.0)
        self.assertFalse(is_pref_exact)

    def test_build_amazon_hist_price_maps(self):
        sales_df = pd.DataFrame([
            {"得意先名": "アマゾンベンダー（ホーム）", "商品コード": "ABO-01", "数量": 10, "金額": 10000},
            {"得意先名": "アマゾンベンダー（ホーム）", "商品コード": "ABO-01", "数量": -2, "金額": -2000},
            {"得意先名": "アマゾンセラー", "商品コード": "ABO-01", "数量": 5, "金額": 7500},
            {"得意先名": "一般得意先", "商品コード": "ABO-01", "数量": 20, "金額": 16000},
        ])
        _build_amazon_hist_price_maps.clear()
        v_map, s_map = _build_amazon_hist_price_maps(len(sales_df), "sig_test", _df=sales_df)
        self.assertAlmostEqual(v_map["ABO-01"], 1000.0)
        self.assertAlmostEqual(s_map["ABO-01"], 1500.0)

    def test_evaluate_amazon_ads_profitability_and_verdicts(self):
        ads_df = pd.DataFrame([
            # 高ROAS黒字＋検索上部IS<5%（増額チャンス）
            {
                "チャネル": "ベンダー", "キャンペーンID": "C1", "キャンペーン名": "ABO-01_主力",
                "商品コード": "ABO-01", "状態": "有効", "広告費用": 2000, "広告売上": 50000,
                "購入数": 25, "クリック数": 100, "CTR_pct": 1.2, "CPC": 20.0, "ROAS_csv": 25.0, "検索上部IS": "<5%",
            },
            # 売上0で広告費発生（赤字垂れ流し）
            {
                "チャネル": "セラー", "キャンペーンID": "C2", "キャンペーン名": "AKD-99_停止候補",
                "商品コード": "AKD-99", "状態": "有効", "広告費用": 3000, "広告売上": 0,
                "購入数": 0, "クリック数": 40, "CTR_pct": 0.5, "CPC": 75.0, "ROAS_csv": 0.0, "検索上部IS": "5%",
            },
        ])
        ev = _evaluate_amazon_ads_profitability(
            ads_df,
            cost_dict={"ABO-01": 600.0, "AKD-99": 400.0},
            min_price_dict={"ABO-01": 1200.0},
            seller_prof_map={},
            vendor_prof_map={"ABO-01": {"unit_profit": 600.0, "cost": 600.0}},
            hist_v_price_map={"ABO-01": 1200.0},
            hist_s_price_map={},
        )
        self.assertEqual(len(ev), 2)
        by_cid = ev.set_index("キャンペーンID")
        self.assertGreater(int(by_cid.loc["C1", "広告純利益"]), 0)
        self.assertIn("増額チャンス", str(by_cid.loc["C1", "判定"]))
        self.assertLess(int(by_cid.loc["C2", "広告純利益"]), 0)
        self.assertIn("売上0", str(by_cid.loc["C2", "判定"]))

    def test_compute_ad_roas_news_and_order_independent_hash(self):
        prev_ads = pd.DataFrame([
            {
                "チャネル": "ベンダー", "キャンペーンID": "C1", "キャンペーン名": "ABO-01_A",
                "商品コード": "ABO-01", "状態": "有効", "広告費用": 2000, "広告売上": 30000,
                "購入数": 15, "クリック数": 50, "CTR_pct": 1.0, "CPC": 40.0, "ROAS_csv": 15.0, "検索上部IS": "20%",
            },
            {
                "チャネル": "セラー", "キャンペーンID": "C2", "キャンペーン名": "ABO-02_B",
                "商品コード": "ABO-02", "状態": "有効", "広告費用": 2000, "広告売上": 2000,
                "購入数": 1, "クリック数": 40, "CTR_pct": 0.5, "CPC": 50.0, "ROAS_csv": 1.0, "検索上部IS": "5%",
            },
        ])
        cur_ads = pd.DataFrame([
            # C1: 黒字→赤字転落
            {
                "チャネル": "ベンダー", "キャンペーンID": "C1", "キャンペーン名": "ABO-01_A",
                "商品コード": "ABO-01", "状態": "有効", "広告費用": 4000, "広告売上": 2000,
                "購入数": 1, "クリック数": 80, "CTR_pct": 0.8, "CPC": 50.0, "ROAS_csv": 0.5, "検索上部IS": "10%",
            },
            # C2: 赤字→黒字転換
            {
                "チャネル": "セラー", "キャンペーンID": "C2", "キャンペーン名": "ABO-02_B",
                "商品コード": "ABO-02", "状態": "有効", "広告費用": 2000, "広告売上": 40000,
                "購入数": 20, "クリック数": 60, "CTR_pct": 1.5, "CPC": 33.3, "ROAS_csv": 20.0, "検索上部IS": "35%",
            },
        ])
        ev_prev = _evaluate_amazon_ads_profitability(prev_ads, {}, {}, {}, {}, {}, {})
        ev_cur = _evaluate_amazon_ads_profitability(cur_ads, {}, {}, {}, {}, {}, {})

        # 行順を変えても同一ハッシュになること
        self.assertEqual(_compute_ad_dataset_hash(ev_cur), _compute_ad_dataset_hash(ev_cur.iloc[::-1]))

        prev_snap = _build_ad_snapshot(ev_prev, ym_label="2026年11月")
        bad_news, good_news, diff_df, delta_map = _compute_ad_roas_news(ev_cur, prev_snap)
        self.assertGreaterEqual(len(bad_news), 1)
        self.assertGreaterEqual(len(good_news), 1)
        self.assertEqual(len(diff_df), 2)
        self.assertIn("ベンダー|C1", delta_map)


if __name__ == "__main__":
    unittest.main()
