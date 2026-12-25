# -*- coding: utf-8 -*-
"""
Phase 2-3: サイレント障害ヘルスチェック＆2段階アラート状態管理（Streamlit非依存・純粋関数）

- health_baseline.json: 月別売上・件数・原価0円商品件数・order_r 単価スナップショットのベースライン
- alert_state.json: alert_key / payload_hash / last_notified_at による24時間デバウンス＆復旧検知
- 🔴 即プッシュ通知（severity="critical"）6項目:
    1. B2B別会社上書き検知
    2. 投入箱CSV検品NG
    3. 同期バッチ2回連続失敗
    4. 確定過去月の売上急減・激変（前回比 -10%超 または -10万円超）
    5. 原価0円商品件数の急増（+5件以上）
    6. 平日定時超過で未更新（平日14:00時点で当日ロジザード未着／平日9-19時でB2B60分超停止）
- 🟡 ダッシュボード内ログのみ（severity="warning"）:
    - 新商品JAN未登録（1〜2件等）
    - 軽微な過去月修正（-10%以内かつ-10万円以内）
    - order_r 通常単価変更差分
"""
from __future__ import annotations

import hashlib
import json
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd

from core.normalizers import _now_jst_safe, clean_code_str, clean_num


HEALTH_BASELINE_FILENAME = "health_baseline.json"
ALERT_STATE_FILENAME = "alert_state.json"
ALERT_NOTIFICATION_LOG_FILENAME = "alert_notification_log.json"

DEFAULT_DEBOUNCE_HOURS = 24
PAST_MONTH_DROP_RATIO = -0.10   # -10%超
PAST_MONTH_DROP_YEN = -100000   # -10万円超
ZERO_COST_SPIKE_DELTA = 5       # +5件以上


def _payload_hash(payload: dict) -> str:
    canonical = json.dumps(payload, ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:16]


def compute_sales_health_snapshot(
    sales_df: Optional[pd.DataFrame],
    *,
    cost_master_dict: Optional[Dict[str, float]] = None,
    jan_master_dict: Optional[Dict[str, str]] = None,
    member_default_min_map: Optional[Dict[str, float]] = None,
    now_jst: Optional[datetime] = None,
) -> Dict[str, Any]:
    """売上DFとマスタからヘルスベースライン比較用の軽量スナップショットを算出する。"""
    now_dt = now_jst or _now_jst_safe()
    cur_ym = now_dt.strftime("%Y年%m月")
    monthly_sales: Dict[str, Dict[str, int]] = {}
    zero_cost_skus: List[str] = []
    no_jan_recent_skus: List[str] = []
    latest_date_str = ""

    cost_upper = {
        clean_code_str(k).upper(): float(clean_num(v))
        for k, v in (cost_master_dict or {}).items()
        if clean_code_str(k)
    }
    jan_upper = {
        clean_code_str(k).upper(): str(v or "").strip()
        for k, v in (jan_master_dict or {}).items()
        if clean_code_str(k) and str(v or "").strip()
    }

    if sales_df is not None and not sales_df.empty:
        if "年月" in sales_df.columns and "金額" in sales_df.columns:
            grp = sales_df.groupby("年月", sort=True).agg(
                sales=("金額", "sum"),
                rows=("金額", "count"),
            )
            for ym, row in grp.iterrows():
                ym_s = str(ym or "").strip()
                if ym_s:
                    monthly_sales[ym_s] = {
                        "sales": int(round(clean_num(row["sales"]))),
                        "rows": int(row["rows"]),
                    }
        if "日付_dt" in sales_df.columns:
            max_d = pd.to_datetime(sales_df["日付_dt"], errors="coerce").max()
            if pd.notna(max_d):
                latest_date_str = max_d.strftime("%Y-%m-%d")
                cutoff_90 = max_d - pd.Timedelta(days=90)
                recent_df = sales_df[pd.to_datetime(sales_df["日付_dt"], errors="coerce") >= cutoff_90]
            else:
                recent_df = sales_df
        else:
            recent_df = sales_df

        if "商品コード" in recent_df.columns:
            uniq_skus = sorted({clean_code_str(s).upper() for s in recent_df["商品コード"].dropna().unique() if clean_code_str(s)})
            for sk in uniq_skus:
                if cost_upper and cost_upper.get(sk, 0.0) <= 0:
                    zero_cost_skus.append(sk)
                if jan_upper and not jan_upper.get(sk):
                    no_jan_recent_skus.append(sk)

    price_snap: Dict[str, int] = {}
    for k, v in (member_default_min_map or {}).items():
        ck = clean_code_str(k).upper()
        pv = int(round(clean_num(v)))
        if ck and pv > 0:
            price_snap[ck] = pv

    return {
        "captured_at": now_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "current_ym": cur_ym,
        "latest_date": latest_date_str,
        "monthly_sales": monthly_sales,
        "zero_cost_count": len(zero_cost_skus),
        "zero_cost_sample": zero_cost_skus[:20],
        "no_jan_recent_count": len(no_jan_recent_skus),
        "no_jan_recent_sample": no_jan_recent_skus[:10],
        "order_r_price_map": price_snap,
    }


def evaluate_health_checks(
    *,
    current_snapshot: Optional[Dict[str, Any]] = None,
    baseline_snapshot: Optional[Dict[str, Any]] = None,
    b2b_overwrite_open_count: int = 0,
    inbox_ng_files: Optional[List[str]] = None,
    sync_consecutive_failures: Optional[Dict[str, int]] = None,
    aoyama_mtime: float = 0.0,
    nagoya_mtime: float = 0.0,
    b2b_updated_at: Optional[datetime] = None,
    now_jst: Optional[datetime] = None,
) -> List[Dict[str, Any]]:
    """
    各種メトリクスとベースラインを比較し、現在発生中のアラート一覧を返す。
    各アラート辞書:
      {"alert_key": str, "severity": "critical"|"warning", "title": str, "detail": str, "payload": dict}
    """
    now_dt = now_jst or _now_jst_safe()
    cur = current_snapshot if isinstance(current_snapshot, dict) else {}
    base = baseline_snapshot if isinstance(baseline_snapshot, dict) else {}
    alerts: List[Dict[str, Any]] = []

    # ① B2B別会社上書き検知（🔴 即プッシュ通知）
    if int(b2b_overwrite_open_count or 0) > 0:
        cnt = int(b2b_overwrite_open_count)
        alerts.append({
            "alert_key": "b2b_overwrite",
            "severity": "critical",
            "title": f"🔴 B2B別会社上書きアラート（未対応 {cnt}件）",
            "detail": f"楽楽B2B画面で同じ注文番号の別会社上書きが {cnt}件 検知されています。元データの確認と消込を行ってください。",
            "payload": {"open_count": cnt},
        })

    # ② 投入箱CSV検品NG（🔴 即プッシュ通知）
    ng_list = [str(x).strip() for x in (inbox_ng_files or []) if str(x).strip()]
    if ng_list:
        alerts.append({
            "alert_key": "inbox_csv_ng",
            "severity": "critical",
            "title": f"🔴 投入箱CSV検品NG（{len(ng_list)}件）",
            "detail": f"要修正フォルダへ退避：{', '.join(ng_list[:5])}（エラー理由.txtを確認してください）",
            "payload": {"files": sorted(ng_list)[:20]},
        })

    # ③ 同期バッチ2回連続失敗（🔴 即プッシュ通知）
    for job_name, fail_cnt in sorted((sync_consecutive_failures or {}).items()):
        if int(fail_cnt or 0) >= 2:
            alerts.append({
                "alert_key": f"sync_fail:{job_name}",
                "severity": "critical",
                "title": f"🔴 同期バッチ連続失敗：{job_name}（{int(fail_cnt)}回連続）",
                "detail": f"{job_name} が {int(fail_cnt)}回連続で失敗しています。ログと認証状態を確認してください。",
                "payload": {"job": job_name, "failures": int(fail_cnt)},
            })

    # ④ 確定過去月の売上急減・激変（🔴 -10%超 または -10万円超） / 軽微な修正（🟡 ログのみ）
    cur_ym = str(cur.get("current_ym") or now_dt.strftime("%Y年%m月"))
    cur_m_map = cur.get("monthly_sales") or {}
    base_m_map = base.get("monthly_sales") or {}
    minor_diffs: List[str] = []
    for ym, b_rec in sorted(base_m_map.items()):
        if not ym or ym >= cur_ym:
            continue  # 当月・未来月は除外（確定過去月のみ監視）
        prev_sales = int((b_rec or {}).get("sales", 0) or 0)
        if prev_sales <= 0:
            continue
        now_sales = int((cur_m_map.get(ym) or {}).get("sales", 0) or 0)
        diff_yen = now_sales - prev_sales
        diff_ratio = diff_yen / float(prev_sales)
        if diff_ratio < PAST_MONTH_DROP_RATIO or diff_yen < PAST_MONTH_DROP_YEN:
            alerts.append({
                "alert_key": f"past_month_sales_drop:{ym}",
                "severity": "critical",
                "title": f"🔴 確定過去月の売上急減検知：{ym}",
                "detail": f"{ym} の確定売上がベースライン比 {diff_yen:+,}円（{diff_ratio*100:+.1f}%）変動しました（前回 ¥{prev_sales:,} → 現在 ¥{now_sales:,}）。",
                "payload": {"ym": ym, "prev": prev_sales, "now": now_sales},
            })
        elif diff_yen != 0:
            minor_diffs.append(f"{ym}({diff_yen:+,}円)")
    if minor_diffs:
        alerts.append({
            "alert_key": "minor_past_month_diff",
            "severity": "warning",
            "title": f"🟡 過去月の軽微な売上修正（{len(minor_diffs)}ヶ月）",
            "detail": "軽微な変動（しきい値内）：" + " / ".join(minor_diffs[:5]),
            "payload": {"months": minor_diffs[:10]},
        })

    # ⑤ 原価0円商品件数の急増（+5件以上 → 🔴 即プッシュ通知）
    if "zero_cost_count" in base and "zero_cost_count" in cur:
        b_zc = int(base.get("zero_cost_count", 0) or 0)
        c_zc = int(cur.get("zero_cost_count", 0) or 0)
        delta_zc = c_zc - b_zc
        if delta_zc >= ZERO_COST_SPIKE_DELTA:
            sample_txt = ", ".join((cur.get("zero_cost_sample") or [])[:5])
            alerts.append({
                "alert_key": "zero_cost_spike",
                "severity": "critical",
                "title": f"🔴 原価0円商品が急増（+{delta_zc}件 → 計{c_zc}件）",
                "detail": f"直近稼働商品の原価0円件数が前回比 +{delta_zc}件 増えました（例：{sample_txt}）。order_r の原価登録を確認してください。",
                "payload": {"prev": b_zc, "now": c_zc},
            })

    # ⑥ 平日定時超過で未更新（🔴 即プッシュ通知）
    is_weekday = now_dt.weekday() < 5
    if is_weekday and now_dt.hour >= 14:
        stale_whs = []
        for wh_lbl, mt in (("青山", aoyama_mtime), ("名古屋", nagoya_mtime)):
            if mt and float(mt) > 0:
                wh_dt = datetime.utcfromtimestamp(float(mt)) + timedelta(hours=9)
                if wh_dt.date() < now_dt.date():
                    stale_whs.append(f"{wh_lbl}(最終:{wh_dt.strftime('%m/%d %H:%M')})")
            elif mt == 0:
                # 0.0 の場合は未検出扱い（明示的に -1 等ならスキップ）
                pass
        if stale_whs:
            alerts.append({
                "alert_key": f"weekday_stale_logizard:{now_dt.strftime('%Y-%m-%d')}",
                "severity": "critical",
                "title": f"🔴 平日14時超過・当日ロジザード在庫未更新（{len(stale_whs)}倉庫）",
                "detail": f"14:00時点で当日分の在庫CSVが未反映です：{', '.join(stale_whs)}",
                "payload": {"date": now_dt.strftime("%Y-%m-%d"), "warehouses": stale_whs},
            })

    if is_weekday and (9 <= now_dt.hour < 19) and b2b_updated_at is not None:
        diff_min = int((now_dt - b2b_updated_at).total_seconds() // 60)
        if diff_min > 60:
            alerts.append({
                "alert_key": "weekday_stale_b2b",
                "severity": "critical",
                "title": f"🔴 平日日中・B2B同期が60分超停止（{diff_min}分前）",
                "detail": f"楽楽B2Bキャッシュの最終更新が {b2b_updated_at.strftime('%m/%d %H:%M')}（{diff_min}分前）で止まっています。",
                "payload": {"last_updated": b2b_updated_at.strftime("%Y-%m-%d %H:%M")},
            })

    # 🟡 ダッシュボード内ログのみ：新商品JAN未登録
    no_jan_cnt = int(cur.get("no_jan_recent_count", 0) or 0)
    if no_jan_cnt > 0:
        nj_sample = ", ".join((cur.get("no_jan_recent_sample") or [])[:5])
        alerts.append({
            "alert_key": "new_sku_no_jan",
            "severity": "warning",
            "title": f"🟡 JAN未登録の直近稼働品番あり（{no_jan_cnt}件）",
            "detail": f"JAN未登録の品番例：{nj_sample}",
            "payload": {"count": no_jan_cnt, "sample": (cur.get("no_jan_recent_sample") or [])[:5]},
        })

    # 🟡 ダッシュボード内ログのみ：order_r 通常単価変更差分
    b_pmap = base.get("order_r_price_map") or {}
    c_pmap = cur.get("order_r_price_map") or {}
    if b_pmap and c_pmap:
        changed_prices = []
        for sk, new_p in c_pmap.items():
            old_p = b_pmap.get(sk)
            if old_p is not None and int(old_p) != int(new_p):
                changed_prices.append(f"{sk}(¥{int(old_p):,}→¥{int(new_p):,})")
        if changed_prices:
            alerts.append({
                "alert_key": "order_r_price_diff",
                "severity": "warning",
                "title": f"🟡 order_r 通常単価の変更差分（{len(changed_prices)}品番）",
                "detail": "変更例：" + " / ".join(changed_prices[:6]),
                "payload": {"count": len(changed_prices), "sample": changed_prices[:6]},
            })

    return alerts


def reconcile_alert_state(
    prev_state: Optional[Dict[str, Any]],
    active_alerts: List[Dict[str, Any]],
    *,
    now_jst: Optional[datetime] = None,
    debounce_hours: int = DEFAULT_DEBOUNCE_HOURS,
) -> Tuple[Dict[str, Any], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    前回の alert_state と今回発生中のアラート一覧を突合し、
    - 同一キー＆同一内容の24時間デバウンス
    - 解消されたアラートの「✅ 復旧しました」通知生成
    を行う純粋関数。

    戻り値: (next_state, to_notify_alerts, recovered_alerts)
    """
    now_dt = now_jst or _now_jst_safe()
    now_iso = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    prev_active = dict((prev_state or {}).get("active") or {})
    next_active: Dict[str, Any] = {}
    to_notify: List[Dict[str, Any]] = []
    recovered: List[Dict[str, Any]] = []

    cur_keys = set()
    for al in (active_alerts or []):
        akey = str(al.get("alert_key") or "").strip()
        if not akey:
            continue
        cur_keys.add(akey)
        p_hash = _payload_hash(al.get("payload") or {"title": al.get("title", ""), "detail": al.get("detail", "")})
        prev_rec = prev_active.get(akey)
        should_send = False
        if not isinstance(prev_rec, dict):
            should_send = True
        elif str(prev_rec.get("payload_hash") or "") != p_hash:
            should_send = True
        else:
            last_s = str(prev_rec.get("last_notified_at") or "")
            try:
                last_dt = datetime.strptime(last_s, "%Y-%m-%d %H:%M:%S")
                if (now_dt - last_dt) >= timedelta(hours=max(1, int(debounce_hours))):
                    should_send = True
            except Exception:
                should_send = True

        rec = {
            "alert_key": akey,
            "severity": str(al.get("severity") or "warning"),
            "title": str(al.get("title") or akey),
            "detail": str(al.get("detail") or ""),
            "payload_hash": p_hash,
            "first_detected_at": (prev_rec or {}).get("first_detected_at") or now_iso,
            "last_seen_at": now_iso,
            "last_notified_at": now_iso if should_send else (prev_rec or {}).get("last_notified_at", now_iso),
        }
        next_active[akey] = rec
        if should_send:
            to_notify.append({**al, "payload_hash": p_hash, "notified_at": now_iso})

    # 前回アクティブだったキーが今回消えていたら「✅ 復旧しました」通知を1通生成
    for old_k, old_rec in prev_active.items():
        if old_k not in cur_keys and isinstance(old_rec, dict):
            old_title = str(old_rec.get("title") or old_k)
            recovered.append({
                "alert_key": old_k,
                "severity": str(old_rec.get("severity") or "critical"),
                "title": f"✅ 復旧しました：{old_title}",
                "detail": f"以前検知されていた異常（{old_title}）の解消を確認しました。",
                "recovered_at": now_iso,
            })

    history = list((prev_state or {}).get("history") or [])
    for item in to_notify:
        history.insert(0, {
            "ts": now_iso,
            "event": "alert",
            "alert_key": item["alert_key"],
            "severity": item["severity"],
            "title": item["title"],
            "detail": item["detail"],
        })
    for rec_item in recovered:
        history.insert(0, {
            "ts": now_iso,
            "event": "recovered",
            "alert_key": rec_item["alert_key"],
            "severity": rec_item["severity"],
            "title": rec_item["title"],
            "detail": rec_item["detail"],
        })

    next_state = {
        "updated_at": now_iso,
        "active": next_active,
        "history": history[:150],
    }
    return next_state, to_notify, recovered
