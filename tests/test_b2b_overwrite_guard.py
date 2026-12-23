# -*- coding: utf-8 -*-
"""
core/b2b_overwrite_guard.py のダミーデータ単体テスト
※実データCSV/Parquet・認証情報は一切読み取らない
"""
import unittest

from core.b2b_overwrite_guard import (
    delete_overwrite_alert,
    detect_b2b_company_overwrites,
    mark_all_overwrite_alerts_resolved,
    mark_overwrite_alert_resolved,
    norm_company_for_overwrite,
)


def _dummy_order(oid, ec_oid, comp, *, qty=10, price=500, code="DMY-01", commit_date="", status="新規受付"):
    return {
        "serial_order_id": str(oid),
        "ec_order_id": str(ec_oid),
        "order_company_name": comp,
        "plg_raku2_order_date": "2026-12-23 09:30:00",
        "commit_date": commit_date,
        "order_status_name": status,
        "group_order_type": "0",
        "total": qty * price,
        "details": [
            {
                "product_code": code,
                "product_name": "ダミー商品",
                "product_quantity": qty,
                "product_price": price,
            }
        ],
    }


class TestB2BOverwriteGuard(unittest.TestCase):
    def test_same_company_or_notation_variant_does_not_alert(self):
        prev_map = {"1001": _dummy_order("1001", "61223801", "株式会社テスト商事", qty=10)}
        # 法人格・スペース揺れや数量変更のみ → 同一会社なのでアラートなし
        new_map = {"1001": _dummy_order("1001", "61223801", "㈱テスト 商事", qty=25)}
        merged, added = detect_b2b_company_overwrites(prev_map, new_map, detected_at="2026/12/23 13:30:00")
        self.assertEqual(added, [])
        self.assertEqual(merged, [])
        self.assertEqual(norm_company_for_overwrite("株式会社テスト商事"), norm_company_for_overwrite("（株）テスト　商事"))

    def test_detects_company_overwrite_by_serial_order_id_and_preserves_old_order(self):
        prev_map = {
            "1001": _dummy_order("1001", "61223801", "株式会社アルファ商事", qty=50, price=300, code="DMY-A", status="出荷待ち"),
        }
        new_map = {
            "1001": _dummy_order("1001", "61223801", "株式会社ベータ物産", qty=12, price=800, code="DMY-B", status="新規受付"),
        }
        merged, added = detect_b2b_company_overwrites(prev_map, new_map, detected_at="2026/12/23 13:30:00")
        self.assertEqual(len(added), 1)
        a = added[0]
        self.assertFalse(a["resolved"])
        self.assertEqual(a["ec_order_id"], "61223801")
        self.assertEqual(a["old_order"]["company"], "株式会社アルファ商事")
        self.assertEqual(a["old_order"]["total_qty"], 50)
        self.assertEqual(a["old_order"]["items"][0]["code"], "DMY-A")
        self.assertEqual(a["new_order"]["company"], "株式会社ベータ物産")
        self.assertEqual(a["new_order"]["items"][0]["code"], "DMY-B")

        # 手動で対応済み(消込)にした後、同じ状態で再同期しても復活しないこと
        resolved_list = mark_overwrite_alert_resolved(merged, a["alert_id"], resolved_at="2026/12/23 13:45:00")
        self.assertTrue(resolved_list[0]["resolved"])
        merged2, added2 = detect_b2b_company_overwrites(
            prev_map, new_map, existing_alerts=resolved_list, detected_at="2026/12/23 14:00:00"
        )
        self.assertEqual(added2, [])
        self.assertTrue(merged2[0]["resolved"])

        # さらに第3の会社(ガンマ社)へ再上書きされた場合は新アラートとして検知されること
        new_map_3 = {
            "1001": _dummy_order("1001", "61223801", "有限会社ガンマ販売", qty=5, price=1000, code="DMY-C"),
        }
        merged3, added3 = detect_b2b_company_overwrites(
            new_map, new_map_3, existing_alerts=merged2, detected_at="2026/12/23 14:30:00"
        )
        self.assertEqual(len(added3), 1)
        self.assertEqual(added3[0]["old_order"]["company"], "株式会社ベータ物産")
        self.assertEqual(added3[0]["new_order"]["company"], "有限会社ガンマ販売")
        self.assertEqual(len(merged3), 2)

    def test_detects_company_overwrite_by_ec_order_id_across_serial_ids(self):
        prev_map = {"2001": _dummy_order("2001", "61223999", "ダミー旧会社")}
        new_map = {"2099": _dummy_order("2099", "61223999", "ダミー新会社")}
        merged, added = detect_b2b_company_overwrites(prev_map, new_map, detected_at="2026/12/23 13:30:00")
        self.assertEqual(len(added), 1)
        self.assertEqual(added[0]["match_by"], "EC注文番号一致")

        # 一括対応済み＆完全削除の検証
        all_res = mark_all_overwrite_alerts_resolved(merged, resolved_at="2026/12/23 13:35:00")
        self.assertTrue(all(x["resolved"] for x in all_res))
        deleted = delete_overwrite_alert(all_res, added[0]["alert_id"])
        self.assertEqual(deleted, [])

    def test_slim_cache_product_price_notax_and_subtotal_are_captured(self):
        prev_map = {
            "9001": {
                "serial_order_id": "9001",
                "ec_order_id": "60990001",
                "order_company_name": "ダミー旧株式会社",
                "plg_raku2_order_date": "2026-09-11 09:51:26",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "subtotal": "3058",
                "details": [
                    {
                        "product_code": "DMY-32903",
                        "product_name": "ダミー旧商品",
                        "product_quantity": "1",
                        "product_price_notax": "2780",
                    }
                ],
            }
        }
        new_map = {
            "9001": {
                "serial_order_id": "9001",
                "ec_order_id": "60990001",
                "order_company_name": "ダミー新株式会社",
                "plg_raku2_order_date": "2026-12-23 13:45:00",
                "order_status_name": "在庫確保",
                "group_order_type": "0",
                "subtotal": "234",
                "details": [
                    {
                        "product_code": "DMY-03",
                        "product_name": "ダミー新商品",
                        "product_quantity": "1",
                        "product_price_notax": "234",
                    }
                ],
            }
        }
        _, added = detect_b2b_company_overwrites(prev_map, new_map, detected_at="2026/12/23 14:00:00")
        self.assertEqual(len(added), 1)
        self.assertEqual(added[0]["old_order"]["total_amount"], 2780)
        self.assertEqual(added[0]["old_order"]["items"][0]["price"], 2780)
        self.assertEqual(added[0]["new_order"]["total_amount"], 234)
        self.assertEqual(added[0]["new_order"]["items"][0]["price"], 234)


if __name__ == "__main__":
    unittest.main()
