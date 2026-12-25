# -*- coding: utf-8 -*-
"""
Phase 2-2: 共有「投入箱」自動仕分け・検品バッチ（管理人PC監視用）

実フォルダ構成（文字化け防止のため絵文字なし）:
  <BASE_SHARE>\\投入箱\\
  <BASE_SHARE>\\投入箱\\要修正\\
  <BASE_SHARE>\\投入箱\\処理済ログ\\   ※30日超ログを自動削除

安全ガード:
  - 一時ファイル（~$*, *.tmp, *.crdownload, desktop.ini, .DS_Store, *_エラー理由.txt）は完全無視
  - 最終更新(mtime)から min_age_seconds（既定60秒）以上経過 ＆ ファイルロック無しのみ処理
  - 検品OK: 判定された正規ファイル名で所定フォルダへ安全配置し、処理済ログを保存
  - 検品NG: 「投入箱\\要修正\\」へ元ファイルを退避し、UTF-8 BOM付「元ファイル名_エラー理由.txt」を3〜5行で自動生成＋通知ログへ記録
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
import time
from datetime import datetime, timedelta
from typing import Any, Dict, Iterable, List, Optional

# リポジトリ直下を import パスへ追加（Gドライブ側へコピー実行された場合も環境変数/親パスで安全動作）
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
_REPO_ROOT = os.path.dirname(_THIS_DIR)
if _REPO_ROOT not in sys.path:
    sys.path.insert(0, _REPO_ROOT)

from core.alert_notifier import LogFileNotificationAdapter, dispatch_alerts
from core.csv_inspector import format_error_reason_txt, inspect_csv_or_excel
from core.health_monitor import (
    ALERT_NOTIFICATION_LOG_FILENAME,
    ALERT_STATE_FILENAME,
    reconcile_alert_state,
)
from core.normalizers import _now_jst_safe


DEFAULT_BASE_SHARE = r"G:\マイドライブ\売上ダッシュボード"
INBOX_DIR_NAME = "投入箱"
NG_DIR_NAME = "要修正"
DONE_LOG_DIR_NAME = "処理済ログ"
DEFAULT_MIN_AGE_SECONDS = 60
DEFAULT_LOG_RETENTION_DAYS = 30

_IGNORED_NAMES = {"desktop.ini", "thumbs.db", ".ds_store"}
_IGNORED_EXTS = {".tmp", ".crdownload", ".part", ".partial", ".lock", ".bak"}


def is_ignored_inbox_filename(filename: str) -> bool:
    """一時ファイル・システムファイル・生成済みエラー理由テキストを無視する判定。"""
    bn = os.path.basename(str(filename or "")).strip()
    if not bn:
        return True
    low = bn.lower()
    if low in _IGNORED_NAMES:
        return True
    if bn.startswith("~$") or bn.startswith("."):
        return True
    if bn.endswith("_エラー理由.txt"):
        return True
    _, ext = os.path.splitext(low)
    if ext in _IGNORED_EXTS:
        return True
    return False


def is_file_unlocked(path: str) -> bool:
    """他プロセスにロックされていないか安全確認する。"""
    try:
        with open(path, "rb") as f:
            f.read(1)
        return True
    except OSError:
        return False


def ensure_inbox_folders(base_share: str) -> Dict[str, str]:
    """投入箱・要修正・処理済ログの3フォルダを作成してパス辞書を返す。"""
    inbox_dir = os.path.join(base_share, INBOX_DIR_NAME)
    ng_dir = os.path.join(inbox_dir, NG_DIR_NAME)
    log_dir = os.path.join(inbox_dir, DONE_LOG_DIR_NAME)
    for d in (inbox_dir, ng_dir, log_dir):
        os.makedirs(d, exist_ok=True)
    return {"inbox": inbox_dir, "ng": ng_dir, "done_log": log_dir}


def cleanup_old_done_logs(done_log_dir: str, *, retention_days: int = DEFAULT_LOG_RETENTION_DAYS, now_ts: Optional[float] = None) -> int:
    """処理済ログフォルダ内の retention_days 日超ファイルを自動削除し、削除件数を返す。"""
    if not os.path.isdir(done_log_dir):
        return 0
    cur_ts = float(now_ts) if now_ts is not None else time.time()
    cutoff = cur_ts - (max(1, int(retention_days)) * 86400)
    removed = 0
    for fn in os.listdir(done_log_dir):
        p = os.path.join(done_log_dir, fn)
        if not os.path.isfile(p):
            continue
        try:
            if os.path.getmtime(p) < cutoff:
                os.remove(p)
                removed += 1
        except OSError:
            pass
    return removed


def _unique_dest_path(folder: str, filename: str) -> str:
    dst = os.path.join(folder, filename)
    if not os.path.exists(dst):
        return dst
    stem, ext = os.path.splitext(filename)
    ts_tag = _now_jst_safe().strftime("%Y%m%d_%H%M%S")
    return os.path.join(folder, f"{stem}_{ts_tag}{ext}")


def _load_b2b_orders_map_if_exists(base_share: str) -> Optional[dict]:
    p = os.path.join(base_share, "b2b_orders_cache.json")
    if not os.path.exists(p):
        return None
    try:
        with open(p, "r", encoding="utf-8") as fr:
            d = json.load(fr)
            if isinstance(d, dict) and isinstance(d.get("orders_map"), dict):
                return d["orders_map"]
    except Exception:
        pass
    return None


def _load_json_safe(path: str, default_val: Any) -> Any:
    if not os.path.exists(path):
        return default_val
    try:
        with open(path, "r", encoding="utf-8") as fr:
            return json.load(fr)
    except Exception:
        return default_val


def _write_json_atomic(path: str, data: Any) -> None:
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fw:
        json.dump(data, fw, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def process_inbox_once(
    base_share: str,
    *,
    min_age_seconds: int = DEFAULT_MIN_AGE_SECONDS,
    retention_days: int = DEFAULT_LOG_RETENTION_DAYS,
    known_skus: Optional[Iterable[str]] = None,
    cost_master_dict: Optional[Dict[str, float]] = None,
    registered_price_map: Optional[Dict[str, float]] = None,
    b2b_orders_map: Optional[dict] = None,
    now_ts: Optional[float] = None,
    now_jst: Optional[datetime] = None,
) -> Dict[str, Any]:
    """
    投入箱フォルダを1回スキャンして自動検品・仕分け・ログ保存を行う純粋に近いオーケストレータ。
    テスト時は一時ディレクトリと now_ts / now_jst を渡して100%ダミーデータで検証可能。
    """
    dirs = ensure_inbox_folders(base_share)
    cur_ts = float(now_ts) if now_ts is not None else time.time()
    cur_dt = now_jst or _now_jst_safe()
    ts_str = cur_dt.strftime("%Y/%m/%d %H:%M:%S")
    ts_fn = cur_dt.strftime("%Y%m%d_%H%M%S")

    cleaned_logs = cleanup_old_done_logs(dirs["done_log"], retention_days=retention_days, now_ts=cur_ts)
    if b2b_orders_map is None:
        b2b_orders_map = _load_b2b_orders_map_if_exists(base_share)

    processed_ok: List[Dict[str, Any]] = []
    processed_ng: List[Dict[str, Any]] = []
    skipped: List[Dict[str, Any]] = []

    for fn in sorted(os.listdir(dirs["inbox"])):
        src_path = os.path.join(dirs["inbox"], fn)
        if not os.path.isfile(src_path):
            continue
        if is_ignored_inbox_filename(fn):
            skipped.append({"file": fn, "reason": "ignored_temp"})
            continue

        try:
            age_sec = cur_ts - os.path.getmtime(src_path)
        except OSError:
            skipped.append({"file": fn, "reason": "stat_failed"})
            continue
        if age_sec < max(0, int(min_age_seconds)):
            skipped.append({"file": fn, "reason": f"too_new({int(age_sec)}s)"})
            continue
        if not is_file_unlocked(src_path):
            skipped.append({"file": fn, "reason": "locked"})
            continue

        res = inspect_csv_or_excel(
            src_path,
            filename=fn,
            known_skus=known_skus,
            cost_master_dict=cost_master_dict,
            registered_price_map=registered_price_map,
            b2b_orders_map=b2b_orders_map,
        )

        if res["ok"]:
            target_fn = res.get("target_filename") or fn
            dest_path = os.path.join(base_share, target_fn)
            # 対象がスマレジ注文CSV・価格変更CSVの場合は検品通過済みフォルダ（処理済ログ内）へ退避保管のみ行い、
            # ロジザード・Excel系はルートへ正規名で配置して元ファイルを削除する
            if res["detected_type"] in ("smaregi_order", "lotmember_price"):
                archived_csv = _unique_dest_path(dirs["done_log"], f"OK_{ts_fn}_{fn}")
                shutil.move(src_path, archived_csv)
                placed_to = archived_csv
            else:
                tmp_dest = dest_path + ".inbox_tmp"
                shutil.copy2(src_path, tmp_dest)
                os.replace(tmp_dest, dest_path)
                os.remove(src_path)
                placed_to = dest_path

            log_path = os.path.join(dirs["done_log"], f"{ts_fn}_{os.path.splitext(fn)[0]}_OK.json")
            _write_json_atomic(log_path, {
                "checked_at": ts_str,
                "source_file": fn,
                "placed_to": placed_to,
                "result": res,
            })
            processed_ok.append({"file": fn, "placed_to": placed_to, "result": res})
        else:
            ng_dst = _unique_dest_path(dirs["ng"], fn)
            shutil.move(src_path, ng_dst)
            stem = os.path.splitext(os.path.basename(ng_dst))[0]
            reason_txt_path = os.path.join(dirs["ng"], f"{stem}_エラー理由.txt")
            reason_body = format_error_reason_txt(fn, res, checked_at=ts_str)
            with open(reason_txt_path, "w", encoding="utf-8-sig") as fw:
                fw.write(reason_body)
            processed_ng.append({
                "file": fn,
                "moved_to": ng_dst,
                "reason_file": reason_txt_path,
                "result": res,
            })

    # NG発生時は alert_state.json と通知ログアダプタへ即記録（24時間デバウンス対応）
    if processed_ng:
        state_path = os.path.join(base_share, ALERT_STATE_FILENAME)
        log_path = os.path.join(base_share, ALERT_NOTIFICATION_LOG_FILENAME)
        prev_st = _load_json_safe(state_path, {})
        ng_names = [x["file"] for x in processed_ng]
        ng_alert = [{
            "alert_key": "inbox_csv_ng",
            "severity": "critical",
            "title": f"🔴 投入箱CSV検品NG（{len(ng_names)}件）",
            "detail": " ／ ".join(f"{x['file']}: {x['result']['summary']}" for x in processed_ng[:3]),
            "payload": {"files": sorted(ng_names)},
        }]
        # 既存の他アラートを消さないよう、inbox_csv_ng キーのみ部分反映して通知判定
        merged_active_list = []
        for k_ex, v_ex in ((prev_st.get("active") or {}).items()):
            if k_ex != "inbox_csv_ng" and isinstance(v_ex, dict):
                merged_active_list.append({
                    "alert_key": k_ex,
                    "severity": v_ex.get("severity", "warning"),
                    "title": v_ex.get("title", k_ex),
                    "detail": v_ex.get("detail", ""),
                    "payload": {"preserved_hash": v_ex.get("payload_hash", "")},
                })
        next_st, to_notify, recovered = reconcile_alert_state(
            {"active": {"inbox_csv_ng": (prev_st.get("active") or {}).get("inbox_csv_ng")} if "inbox_csv_ng" in (prev_st.get("active") or {}) else {}, "history": prev_st.get("history") or []},
            ng_alert,
            now_jst=cur_dt,
        )
        # 他キーを保持したまま保存
        full_active = dict(prev_st.get("active") or {})
        full_active.update(next_st.get("active") or {})
        next_st["active"] = full_active
        _write_json_atomic(state_path, next_st)
        dispatch_alerts([LogFileNotificationAdapter(log_path)], to_notify, recovered)

    return {
        "checked_at": ts_str,
        "processed_ok": processed_ok,
        "processed_ng": processed_ng,
        "skipped": skipped,
        "cleaned_logs": cleaned_logs,
    }


def main():
    parser = argparse.ArgumentParser(description="共有『投入箱』自動仕分け・総合検品バッチ")
    parser.add_argument("--base-share", default=DEFAULT_BASE_SHARE, help="Googleドライブの共有ルートパス")
    parser.add_argument("--min-age", type=int, default=DEFAULT_MIN_AGE_SECONDS, help="更新後の最小待機秒数（既定60秒）")
    parser.add_argument("--retention-days", type=int, default=DEFAULT_LOG_RETENTION_DAYS, help="処理済ログ保持日数（既定30日）")
    args = parser.parse_args()

    out = process_inbox_once(
        args.base_share,
        min_age_seconds=args.min_age,
        retention_days=args.retention_days,
    )
    print(
        f"[{out['checked_at']}] 投入箱チェック完了: "
        f"OK={len(out['processed_ok'])}件 / NG={len(out['processed_ng'])}件 / "
        f"スキップ={len(out['skipped'])}件 / 古いログ削除={out['cleaned_logs']}件"
    )
    for ok_it in out["processed_ok"]:
        print(f"  [OK] {ok_it['file']} -> {ok_it['placed_to']} ({ok_it['result']['detected_label']})")
    for ng_it in out["processed_ng"]:
        print(f"  [NG] {ng_it['file']} -> 要修正 ({ng_it['result']['summary']})")


if __name__ == "__main__":
    main()
