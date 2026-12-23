# -*- coding: utf-8 -*-
"""
views/rank_price_view.py のダミーデータ単体テスト（Step 3-12a）
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

import pandas as pd

from views.rank_price_view import (
    RANK_PRICE_OUT_COLS,
    build_rank_code_to_name_map,
    prepare_rank_price_df,
    filter_and_format_rank_price_df,
)


class TestRankPriceView(unittest.TestCase):
    def test_build_rank_code_to_name_map(self):
        df = pd.DataFrame([
            {"商品コード": "SKU-1", "商品名": "売上側名"},
            {"商品コード": "SKU-2", "商品名": "残る名"},
        ])
        m = build_rank_code_to_name_map(df, {"SKU-1": "JAN正規名", "SKU-2": "nan"})
        self.assertEqual(m["SKU-1"], "JAN正規名")
        self.assertEqual(m["SKU-2"], "残る名")
        self.assertEqual(build_rank_code_to_name_map(pd.DataFrame(), {"X": "商品X"})["X"], "商品X")

    def test_prepare_and_filter_rank_price_df(self):
        raw_df = pd.DataFrame([
            {"SKU": "SKU-1", "ランク名": "1.1倍", "ロット単価": "¥1,000"},
            {"SKU": "SKU-2", "ランク名": "1.2倍", "ロット単価": "500"},
            {"SKU": "SKU-OUT-RANK", "ランク名": "許可外ランク", "ロット単価": "800"},
            {"SKU": "SKU-HIGH", "ランク名": "1.1倍", "ロット単価": "90000"},
            {"SKU": "SKU-ZERO", "ランク名": "1.1倍", "ロット単価": "0"},
            {"SKU": "", "ランク名": "1.1倍", "ロット単価": "500"},
        ])
        work = prepare_rank_price_df(
            raw_df,
            code_to_name_map={"SKU-1": "ライト1"},
            jan_title_dict={"SKU-2": "電池2"},
            cost_master_dict={"SKU-1": 400, "SKU-2": 600},
        )
        # 許可外ランク・90000以上・0以下・空SKUが除外され2件残る
        self.assertEqual(len(work), 2)
        self.assertEqual(work.iloc[0]["商品名"], "ライト1")
        self.assertEqual(work.iloc[1]["商品名"], "電池2")

        out_all = filter_and_format_rank_price_df(work)
        self.assertEqual(list(out_all.columns), RANK_PRICE_OUT_COLS)
        self.assertEqual(len(out_all), 2)
        self.assertEqual(int(out_all.iloc[0]["ロット粗利額"]), 600)
        self.assertEqual(out_all.iloc[0]["粗利率"], "60.0%")
        # 赤字ケース (500 - 600 = -100 -> -20.0%)
        self.assertEqual(int(out_all.iloc[1]["ロット粗利額"]), -100)
        self.assertEqual(out_all.iloc[1]["粗利率"], "-20.0%")

        out_filt = filter_and_format_rank_price_df(work, sel_rank="1.1倍", search_kw="sku-1")
        self.assertEqual(len(out_filt), 1)
        self.assertEqual(int(out_filt.iloc[0]["番号"]), 1)

        out_empty = filter_and_format_rank_price_df(work, sel_rank="1.1倍", search_kw="存在しない")
        self.assertTrue(out_empty.empty)
        self.assertEqual(list(out_empty.columns), RANK_PRICE_OUT_COLS)

    def test_prefers_e_col_shohin_bango_over_d_col_kanri_bango(self):
        # D列「商品管理番号」が E列「商品番号」より前にあっても、E列「商品番号」を優先参照すること
        raw_df = pd.DataFrame([
            {"商品管理番号": "ABA-507", "商品番号": "ABA-507WH", "ランク名": "1.1倍", "ロット単価": 550},
            {"商品管理番号": "ABO-08", "商品番号": "ABO-08PK", "ランク名": "1.2倍", "ロット単価": 600},
        ])
        work = prepare_rank_price_df(
            raw_df,
            code_to_name_map={"ABA-507WH": "ホワイトライト", "ABO-08PK": "ピンクライト"},
            jan_title_dict={},
            cost_master_dict={"ABA-507WH": 250, "ABO-08PK": 300},
        )
        self.assertEqual(len(work), 2)
        self.assertEqual(work.iloc[0]["商品番号"], "ABA-507WH")
        self.assertEqual(work.iloc[0]["商品名"], "ホワイトライト")
        self.assertEqual(int(work.iloc[0]["原価"]), 250)
        self.assertEqual(work.iloc[1]["商品番号"], "ABO-08PK")
        self.assertEqual(work.iloc[1]["商品名"], "ピンクライト")

        # 特殊記号・スペース区切りAND検索でも正規表現エラーにならず安全に動作すること
        work_sym = pd.DataFrame([
            {"商品番号": "ABO-08PK", "商品名": "ピンクライト(LED)+電池", "ランク名": "1.1倍", "ロット単価": 500, "原価": 300},
        ])
        out_sym = filter_and_format_rank_price_df(work_sym, sel_rank="（すべて）", search_kw="(LED)+ 電池")
        self.assertEqual(len(out_sym), 1)
        self.assertEqual(out_sym.iloc[0]["商品番号"], "ABO-08PK")


if __name__ == "__main__":
    unittest.main()
