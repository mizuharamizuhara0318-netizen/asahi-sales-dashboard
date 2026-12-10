# -*- coding: utf-8 -*-
"""
views/price_revision_view.py のダミーデータ単体テスト（Step 3-6）
※実データCSV/Parquet/Excel・認証情報は一切読み取らない
"""
import os
import tempfile
import unittest

import pandas as pd

from views.price_revision_view import (
    REV_RANKS,
    REV_RANK_MULTS,
    _round_10,
    _roundup_100,
    _calc_rank_sell_price,
    _calc_price_revision_row_metrics,
    _parse_price_revision_raw_df,
    load_price_revision_master,
)


class TestPriceRevisionView(unittest.TestCase):
    def test_round_10_and_roundup_100(self):
        self.assertEqual(_round_10(124), 120)
        self.assertEqual(_round_10(126), 130)
        self.assertEqual(_round_10("bad"), 0)

        self.assertEqual(_roundup_100(1001), 1100)
        self.assertEqual(_roundup_100(1000), 1000)
        self.assertEqual(_roundup_100(0), 0)
        self.assertEqual(_roundup_100(-50), 0)
        self.assertEqual(_roundup_100("bad"), 0)

    def test_calc_rank_sell_price(self):
        self.assertEqual(_calc_rank_sell_price(500.5, "新最低下代(1.0倍)"), 500.5)
        self.assertEqual(_calc_rank_sell_price(500, "1.1倍"), 550.0)
        self.assertEqual(_calc_rank_sell_price(1000, "0.9倍"), 900.0)
        self.assertIsNone(_calc_rank_sell_price(500, "先方単価/手動"))
        self.assertIn("新最低下代(1.0倍)", REV_RANKS)
        self.assertEqual(REV_RANK_MULTS["1.2倍"], 1.20)

    def test_calc_price_revision_row_metrics(self):
        m = _calc_price_revision_row_metrics(r_cost=300, s_cur=500, sell_p=600, m_num=1000)
        self.assertEqual(m["t_cur"], 200.0)
        self.assertAlmostEqual(m["u_cur_pct"], 40.0, places=3)
        self.assertAlmostEqual(m["w_rate"], 1.2, places=3)
        self.assertEqual(m["new_profit"], 300.0)
        self.assertAlmostEqual(m["x_margin_pct"], 50.0, places=3)
        self.assertEqual(m["y_kumika"], _round_10(600 / 0.43))
        self.assertEqual(m["z_jitsubai"], _round_10(600 / 0.45))
        self.assertEqual(m["aa_tsuhan"], _round_10(600 / 0.40))
        self.assertEqual(m["ab_teika"], 1200)

        m_zero = _calc_price_revision_row_metrics(r_cost=100, s_cur=0, sell_p=0, m_num=0)
        self.assertEqual(m_zero["w_rate"], 0.0)
        self.assertEqual(m_zero["ab_teika"], 0)

    def test_parse_price_revision_raw_df_and_excel_loader(self):
        def _make_row(sku, pname, jan, sales_1y, teika, kumika, jitsubai, tsuhan, cost_r, min_s, v_val):
            row = [""] * 22
            row[0] = sku
            row[1] = pname
            row[6] = jan
            row[8] = sales_1y
            row[12] = teika
            row[14] = kumika
            row[15] = jitsubai
            row[16] = tsuhan
            row[17] = cost_r
            row[18] = min_s
            row[21] = v_val
            return row

        raw_df = pd.DataFrame([
            _make_row("SKU-001", "テスト商品A", "4962644123456", 120, 1000, 900, 880, 950, 300, 500, 550),
            _make_row("SKU-002", "テスト商品B", "4512345678901", 30, "open", 0, 0, 0, 200, 400, "見送り"),
            _make_row("", "空品番スキップ", "", 0, 0, 0, 0, 0, 0, 0, 0),
        ])
        parsed = _parse_price_revision_raw_df(raw_df)
        self.assertEqual(len(parsed), 2)

        r0 = parsed.iloc[0]
        self.assertEqual(r0["A_機種名"], "SKU-001")
        self.assertEqual(r0["G_JAN"], "4962644123456")
        self.assertEqual(r0["M_現定価"], "1000")
        self.assertEqual(r0["M_現定価数値"], 1000)
        self.assertEqual(r0["V_ステータス区分"], "価格改定(数値あり)")
        self.assertEqual(r0["V_元新下代"], 550.0)

        r1 = parsed.iloc[1]
        self.assertEqual(r1["M_現定価"], "open")
        self.assertEqual(r1["M_現定価数値"], 0)
        self.assertEqual(r1["V_ステータス区分"], "見送り")
        self.assertEqual(r1["V_元新下代"], 400.0)

        with tempfile.TemporaryDirectory() as td:
            xlsx_path = os.path.join(td, "dummy_revision.xlsx")
            with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
                raw_df.to_excel(writer, sheet_name="商品一覧テスト", index=False)
            loaded = load_price_revision_master(xlsx_path, 12345.0)
            self.assertEqual(len(loaded), 2)
            self.assertEqual(loaded.iloc[0]["A_機種名"], "SKU-001")

        self.assertTrue(load_price_revision_master("", 0.0).empty)


if __name__ == "__main__":
    unittest.main()
