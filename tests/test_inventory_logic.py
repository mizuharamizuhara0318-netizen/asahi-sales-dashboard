import io
import unittest

import pandas as pd

from core.inventory_logic import (
    aggregate_inventory,
    attach_cost,
    normalize_reservations,
    read_inventory_csv,
)

HEADER = "商品ID,商品名,倉庫名,品質区分ID,品質区分,在庫数(引当数を含む),出荷予定数,出荷可能数,入荷予定数,出庫禁止数\n"


def make_df(rows, enc_text=True):
    return read_inventory_csv(io.StringIO(HEADER + "\n".join(rows) + "\n"))


def row(sku, wh, qid, q, stock, sched, avail, inc=0, ban=0):
    return f"{sku},商品{sku},{wh},{qid},{q},{stock},{sched},{avail},{inc},{ban}"


def get(agg, sku):
    return agg[agg["商品ID"] == sku].iloc[0]


class InventoryLogicTest(unittest.TestCase):
    def test_non_good_available_not_mixed(self):
        df = make_df([
            row("A1", "青山", 1, "良品", 10, 0, 10),
            row("A1", "青山", 3, "検品不良", 5, 0, 5),
            row("A1", "青山", 2, "未検", 7, 0, 7),
            row("A1", "青山", 13, "在庫確保分", 4, 0, 4),
        ])
        self.assertEqual(get(aggregate_inventory(df), "A1")["free_stock"], 10)

    def test_negative_available_kept(self):
        df = make_df([row("B1", "青山", 1, "良品", 2, 5, -3)])
        r = get(aggregate_inventory(df), "B1")
        self.assertEqual(r["free_stock"], -3)
        self.assertEqual(r["scheduled_ship_qty"], 5)

    def test_duplicate_sku_across_warehouses(self):
        a = make_df([row(" ABO-2830A ", "青山", 1, "良品", 10, 0, 10)])
        n = make_df([row("ABO-2830A", "名古屋", 1, "良品", 6, 1, 5)])
        r = get(aggregate_inventory([a, n]), "ABO-2830A")
        self.assertEqual(r["free_stock"], 15)
        self.assertEqual(r["free_stock_aoyama"], 10)
        self.assertEqual(r["free_stock_nagoya"], 5)
        self.assertEqual(r["good_total_stock"], 16)

    def test_mie_warehouse_id_counts_as_aoyama(self):
        header = "商品ID,商品名,倉庫ID,倉庫名,品質区分ID,品質区分,在庫数(引当数を含む),出荷予定数,出荷可能数,入荷予定数,出庫禁止数\n"
        aoyama = read_inventory_csv(io.StringIO(header + "F1,商品F1,1,1:三重,1,良品,9,0,9,0,0\n"))
        nagoya = read_inventory_csv(io.StringIO(header + "F1,商品F1,2,2:名古屋,1,良品,4,0,4,0,0\n"))
        r = get(aggregate_inventory([aoyama, nagoya]), "F1")
        self.assertEqual(r["free_stock_aoyama"], 9)
        self.assertEqual(r["free_stock_nagoya"], 4)
        self.assertEqual(r["free_stock"], 13)

    def test_incoming_from_uninspected(self):
        df = make_df([
            row("C1", "青山", 1, "良品", 3, 0, 3, 0),
            row("C1", "青山", 2, "未検", 0, 0, 0, 20),
            row("C1", "青山", 3, "検品不良", 0, 0, 0, 0),
        ])
        self.assertEqual(get(aggregate_inventory(df), "C1")["incoming_qty"], 20)

    def test_reserved_and_uninspected_separated(self):
        df = make_df([
            row("D1", "青山", 1, "良品", 8, 0, 8),
            row("D1", "青山", 13, "在庫確保分", 4, 0, 4),
            row("D1", "青山", 2, "未検", 6, 0, 6),
        ])
        r = get(aggregate_inventory(df), "D1")
        self.assertEqual(r["free_stock"], 8)
        self.assertEqual(r["logizard_reserved_qty"], 4)
        self.assertEqual(r["uninspected_qty"], 6)

    def test_cost_missing_flag(self):
        df = make_df([
            row("E1", "青山", 1, "良品", 1, 0, 1),
            row("E2", "青山", 1, "良品", 1, 0, 1),
            row("E3", "青山", 1, "良品", 1, 0, 1),
            row("E4", "青山", 1, "良品", 1, 0, 1),
        ])
        cost = pd.DataFrame({"商品ID": ["E1", "E2", "E3"], "原価": [100, 0, None]})
        out = attach_cost(aggregate_inventory(df), cost)
        self.assertEqual(len(out), 4)
        flags = dict(zip(out["商品ID"], out["cost_missing"]))
        self.assertEqual(flags, {"E1": False, "E2": True, "E3": True, "E4": True})

    def test_normalize_reservations(self):
        df = pd.DataFrame({"商品ID": [" X "], "reserved_qty": ["3"]})
        out = normalize_reservations(df, "yayoi")
        self.assertEqual(out.iloc[0]["商品ID"], "X")
        self.assertEqual(out.iloc[0]["source"], "yayoi")
        with self.assertRaises(ValueError):
            normalize_reservations(df, "other")


if __name__ == "__main__":
    unittest.main()
