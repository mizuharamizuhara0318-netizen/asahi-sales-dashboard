# -*- coding: utf-8 -*-
"""
Phase 2（総合CSV検品 / 共有投入箱自動仕分け / サイレント障害監視＆2段階通知）
100%ダミーデータ専用 自動テスト（実データ・認証情報不使用）
"""
import json
import os
import tempfile
import unittest
from datetime import datetime, timedelta

import pandas as pd

from core.alert_notifier import LogFileNotificationAdapter, NotificationAdapter, dispatch_alerts
from core.csv_inspector import format_error_reason_txt, inspect_csv_or_excel
from core.health_monitor import (
    compute_sales_health_snapshot,
    evaluate_health_checks,
    reconcile_alert_state,
)
from scripts.watch_inbox_local import (
    cleanup_old_done_logs,
    is_ignored_inbox_filename,
    process_inbox_once,
)


class _DummyPushAdapter(NotificationAdapter):
    name = "dummy_push"

    def __init__(self):
        self.sent = []

    def send(self, event_type, item):
        self.sent.append((event_type, item))
        return True, "sent"


class TestPhase2CsvInspector(unittest.TestCase):
    def test_logizard_auto_detect_by_warehouse_column(self):
        csv_ao = (
            "倉庫ID,倉庫名,商品ID,商品名,品質区分,在庫数(引当数を含む),出荷可能数\r\n"
            "1,三重青山センター,DMY-01,テスト商品A,良品,100,80\r\n"
        ).encode("cp932")
        res_ao = inspect_csv_or_excel(csv_ao, filename="random_export_01.csv")
        self.assertTrue(res_ao["ok"])
        self.assertEqual(res_ao["detected_type"], "logizard_aoyama")
        self.assertEqual(res_ao["target_filename"], "ロジザード在庫 (青山).csv")
        self.assertEqual(res_ao["encoding"], "cp932")

        csv_ng = (
            "倉庫ID,倉庫名,商品ID,商品名,品質区分,在庫数(引当数を含む),出荷可能数\r\n"
            "2,名古屋倉庫,DMY-01,テスト商品A,良品,50,50\r\n"
        ).encode("utf-8-sig")
        res_ng = inspect_csv_or_excel(csv_ng, filename="export_02.csv")
        self.assertTrue(res_ng["ok"])
        self.assertEqual(res_ng["detected_type"], "logizard_nagoya")
        self.assertEqual(res_ng["target_filename"], "ロジザード在庫 (名古屋).csv")
        self.assertEqual(res_ng["encoding"], "utf-8-sig")

    def test_garbled_and_empty_csv_blocked(self):
        res_empty = inspect_csv_or_excel(b"", filename="empty.csv")
        self.assertFalse(res_empty["ok"])

        res_bad = inspect_csv_or_excel(b"\xff\xfe\xfa\x81\x80\xff", filename="broken.csv")
        self.assertFalse(res_bad["ok"])

        res_zero = inspect_csv_or_excel("商品ID,在庫数(引当数を含む),出荷可能数\r\n".encode("utf-8-sig"), filename="zero.csv")
        self.assertFalse(res_zero["ok"])

    def test_smaregi_order_errors_and_warnings(self):
        # 正常＋警告3種（±25%ズレ・重複行・5000個超）
        csv_warn = (
            "EC注文番号,注文者会社名,注文日時,出荷予定日,ご購入明細商品コード,ご購入明細数量,ご購入明細税抜単価\r\n"
            "61225801,株式会社ダミー商事,2026/12/25 10:00,2026/12/26,DMY-01,6000,700\r\n"
            "61225801,㈱ダミー商事,2026/12/25 10:00,2026/12/26,DMY-01,10,500\r\n"
        ).encode("cp932")
        res_w = inspect_csv_or_excel(
            csv_warn,
            filename="order_ok.csv",
            known_skus={"DMY-01"},
            cost_master_dict={"DMY-01": 300},
            registered_price_map={"DMY-01": 500},
            b2b_orders_map={"100": {"ec_order_id": "61225801", "order_company_name": "株式会社ダミー商事"}},
        )
        self.assertTrue(res_w["ok"], res_w["errors"])
        self.assertEqual(res_w["detected_type"], "smaregi_order")
        self.assertGreaterEqual(len(res_w["warnings"]), 3)

        # エラー全部盛り（別会社上書き・未登録品番・数量0・日付不正・99999・原価割れ）
        csv_err = (
            "EC注文番号,注文者会社名,注文日時,出荷予定日,ご購入明細商品コード,ご購入明細数量,ご購入明細税抜単価\r\n"
            "61225801,別会社テスト商事,2026/13/99,2026/12/26,UNKNOWN-99,0,99999\r\n"
            "61225801,さらに別社,2026/12/25 10:00,2026/12/26,DMY-01,10,150\r\n"
        ).encode("utf-8-sig")
        res_e = inspect_csv_or_excel(
            csv_err,
            filename="order_ng.csv",
            known_skus={"DMY-01"},
            cost_master_dict={"DMY-01": 300},
            b2b_orders_map={"100": {"ec_order_id": "61225801", "order_company_name": "株式会社ダミー商事"}},
        )
        self.assertFalse(res_e["ok"])
        joined = " ".join(res_e["errors"])
        self.assertIn("別会社", joined)
        self.assertIn("未登録", joined)
        self.assertIn("数量", joined)
        self.assertIn("日付", joined)
        self.assertIn("99999", joined)
        self.assertIn("原価割れ", joined)

        reason_txt = format_error_reason_txt("order_ng.csv", res_e, checked_at="2026/12/25 12:00")
        self.assertIn("order_ng.csv", reason_txt)
        self.assertLessEqual(len(reason_txt.strip().splitlines()), 5)

    def test_lotmember_and_amazon_seller_inspection(self):
        csv_lot_ng = (
            "コントロールカラム,商品番号,グループ連番,ロット単価\r\n"
            "x,DMY-01,10,99999\r\n"
            "u,DMY-01,10,100\r\n"
        ).encode("cp932")
        res_lot = inspect_csv_or_excel(csv_lot_ng, filename="item_class_lotmember.csv", known_skus={"DMY-01"}, cost_master_dict={"DMY-01": 300})
        self.assertFalse(res_lot["ok"])
        self.assertEqual(res_lot["detected_type"], "lotmember_price")

        csv_amz_ng = "SKU,注文された商品点数,注文商品売上\r\n20261201,1,12\r\n".encode("utf-8-sig")
        res_amz = inspect_csv_or_excel(csv_amz_ng, filename="amz.csv")
        self.assertFalse(res_amz["ok"])
        self.assertEqual(res_amz["detected_type"], "amazon_seller")


class TestPhase2InboxWatcher(unittest.TestCase):
    def test_ignored_filenames_and_inbox_processing(self):
        self.assertTrue(is_ignored_inbox_filename("~$発注検討表.xlsx"))
        self.assertTrue(is_ignored_inbox_filename("download.crdownload"))
        self.assertTrue(is_ignored_inbox_filename("temp.tmp"))
        self.assertTrue(is_ignored_inbox_filename("desktop.ini"))
        self.assertTrue(is_ignored_inbox_filename("abc_エラー理由.txt"))
        self.assertFalse(is_ignored_inbox_filename("ロジザード.csv"))

        with tempfile.TemporaryDirectory() as tmpdir:
            inbox_dir = os.path.join(tmpdir, "投入箱")
            done_log_dir = os.path.join(inbox_dir, "処理済ログ")
            os.makedirs(done_log_dir, exist_ok=True)

            now_ts = 1_800_000_000.0
            old_ts = now_ts - 120.0
            fresh_ts = now_ts - 10.0  # 60秒未満なのでスキップされるべき

            # 1) 正常ロジザード青山CSV（120秒前）
            p_ok = os.path.join(inbox_dir, "today_stock.csv")
            with open(p_ok, "wb") as f:
                f.write("倉庫ID,倉庫名,商品ID,商品名,品質区分,在庫数(引当数を含む),出荷可能数\r\n1,青山,DMY-01,テスト,良品,100,100\r\n".encode("cp932"))
            os.utime(p_ok, (old_ts, old_ts))

            # 2) NGスマレジ注文CSV（原価割れ・120秒前）
            p_ng = os.path.join(inbox_dir, "bad_order.csv")
            with open(p_ng, "wb") as f:
                f.write("EC注文番号,注文者会社名,ご購入明細商品コード,ご購入明細数量,ご購入明細税抜単価\r\n61225999,ダミー社,DMY-01,10,99999\r\n".encode("cp932"))
            os.utime(p_ng, (old_ts, old_ts))

            # 3) 作成直後ファイル（10秒前 → スキップ）
            p_new = os.path.join(inbox_dir, "still_copying.csv")
            with open(p_new, "wb") as f:
                f.write("倉庫ID,倉庫名,商品ID,商品名,品質区分,在庫数(引当数を含む),出荷可能数\r\n2,名古屋,DMY-01,テスト,良品,50,50\r\n".encode("cp932"))
            os.utime(p_new, (fresh_ts, fresh_ts))

            # 4) 一時ファイル（無視）
            p_tmp = os.path.join(inbox_dir, "~$book.xlsx")
            with open(p_tmp, "wb") as f:
                f.write(b"temp")
            os.utime(p_tmp, (old_ts, old_ts))

            # 5) 35日前の古い処理済ログ（自動削除されるべき）
            p_old_log = os.path.join(done_log_dir, "old_log.json")
            with open(p_old_log, "w", encoding="utf-8") as f:
                f.write("{}")
            os.utime(p_old_log, (now_ts - 35 * 86400, now_ts - 35 * 86400))

            res = process_inbox_once(
                tmpdir,
                min_age_seconds=60,
                retention_days=30,
                known_skus={"DMY-01"},
                cost_master_dict={"DMY-01": 300},
                now_ts=now_ts,
                now_jst=datetime(2026, 12, 25, 13, 0, 0),
            )
            self.assertEqual(len(res["processed_ok"]), 1)
            self.assertEqual(len(res["processed_ng"]), 1)
            self.assertEqual(res["cleaned_logs"], 1)
            self.assertFalse(os.path.exists(p_old_log))
            self.assertTrue(os.path.exists(os.path.join(tmpdir, "ロジザード在庫 (青山).csv")))
            self.assertTrue(os.path.exists(p_new))  # 60秒未満なので残る
            self.assertTrue(os.path.exists(os.path.join(inbox_dir, "要修正", "bad_order.csv")))
            reason_p = os.path.join(inbox_dir, "要修正", "bad_order_エラー理由.txt")
            self.assertTrue(os.path.exists(reason_p))
            with open(reason_p, "rb") as fr:
                raw_reason = fr.read()
            self.assertTrue(raw_reason.startswith(b"\xef\xbb\xbf"))  # UTF-8 BOM付
            self.assertTrue(os.path.exists(os.path.join(tmpdir, "alert_notification_log.json")))


class TestPhase2HealthMonitorAndNotifier(unittest.TestCase):
    def test_health_checks_debounce_and_recovery(self):
        now_dt = datetime(2026, 12, 25, 14, 30, 0)  # 金曜 14:30
        base_snap = {
            "current_ym": "2026年12月",
            "monthly_sales": {
                "2026年10月": {"sales": 1000000, "rows": 100},
                "2026年11月": {"sales": 2000000, "rows": 200},
            },
            "zero_cost_count": 2,
            "order_r_price_map": {"DMY-01": 500},
        }
        sales_df = pd.DataFrame([
            {"年月": "2026年10月", "日付_dt": pd.Timestamp("2026-10-15"), "商品コード": "DMY-01", "金額": 990000},
            {"年月": "2026年11月", "日付_dt": pd.Timestamp("2026-11-15"), "商品コード": "DMY-01", "金額": 1700000},  # -30万円 / -15% → critical
        ] + [
            {"年月": "2026年12月", "日付_dt": pd.Timestamp("2026-12-20"), "商品コード": f"ZC-{i}", "金額": 1000}
            for i in range(8)
        ])
        # 原価0円が8件(+6件増)になるよう cost_master に DMY-01 だけ登録
        cur_snap = compute_sales_health_snapshot(
            sales_df,
            cost_master_dict={"DMY-01": 300},
            jan_master_dict={"DMY-01": "4900000000001"},
            member_default_min_map={"DMY-01": 550},
            now_jst=now_dt,
        )
        # 前日更新のロジザードmtime（UTC基準）
        yesterday_utc_ts = (datetime(2026, 12, 24, 9, 0, 0) - timedelta(hours=9) - datetime(1970, 1, 1)).total_seconds()
        alerts = evaluate_health_checks(
            current_snapshot=cur_snap,
            baseline_snapshot=base_snap,
            b2b_overwrite_open_count=1,
            inbox_ng_files=["ng1.csv"],
            sync_consecutive_failures={"sync_b2b": 2},
            aoyama_mtime=yesterday_utc_ts,
            nagoya_mtime=yesterday_utc_ts,
            b2b_updated_at=now_dt - timedelta(minutes=90),
            now_jst=now_dt,
        )
        keys = {a["alert_key"] for a in alerts}
        self.assertIn("b2b_overwrite", keys)
        self.assertIn("inbox_csv_ng", keys)
        self.assertIn("sync_fail:sync_b2b", keys)
        self.assertIn("past_month_sales_drop:2026年11月", keys)
        self.assertIn("zero_cost_spike", keys)
        self.assertIn("weekday_stale_logizard:2026-12-25", keys)
        self.assertIn("weekday_stale_b2b", keys)
        self.assertIn("minor_past_month_diff", keys)
        self.assertIn("order_r_price_diff", keys)

        # 初回通知 → 1時間後の同一内容は24時間デバウンスで再送されない
        st1, notify1, rec1 = reconcile_alert_state({}, alerts, now_jst=now_dt, debounce_hours=24)
        self.assertEqual(len(notify1), len(alerts))
        self.assertEqual(len(rec1), 0)

        st2, notify2, rec2 = reconcile_alert_state(st1, alerts, now_jst=now_dt + timedelta(hours=1), debounce_hours=24)
        self.assertEqual(len(notify2), 0)
        self.assertEqual(len(rec2), 0)

        # 25時間後には再通知
        st3, notify3, _ = reconcile_alert_state(st2, alerts, now_jst=now_dt + timedelta(hours=25), debounce_hours=24)
        self.assertEqual(len(notify3), len(alerts))

        # 解消時に「✅ 復旧しました」通知生成
        st4, notify4, rec4 = reconcile_alert_state(st3, [], now_jst=now_dt + timedelta(hours=26), debounce_hours=24)
        self.assertEqual(len(notify4), 0)
        self.assertEqual(len(rec4), len(alerts))
        self.assertTrue(all("復旧しました" in r["title"] for r in rec4))

        # 通知アダプタ：LogFile は全件、外部プッシュ枠は critical のみ送信
        with tempfile.TemporaryDirectory() as tmpdir:
            log_p = os.path.join(tmpdir, "notif.json")
            push_mock = _DummyPushAdapter()
            dispatch_alerts([LogFileNotificationAdapter(log_p), push_mock], notify1, rec4)
            with open(log_p, "r", encoding="utf-8") as fr:
                logged = json.load(fr)
            self.assertEqual(len(logged), len(notify1) + len(rec4))
            # warning は外部プッシュに含まれない
            self.assertTrue(all(it["severity"] == "critical" for _, it in push_mock.sent))


if __name__ == "__main__":
    unittest.main()
