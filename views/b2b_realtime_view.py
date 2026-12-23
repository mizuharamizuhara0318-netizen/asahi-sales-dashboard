# -*- coding: utf-8 -*-
"""
楽楽B2B（スマレジEC・B2B）API連携 ＆ リアルタイム受注・見込み売上速報ビュー
(app.py から Step 3-9 として分離)
"""
from datetime import datetime, timedelta
import gc
import hashlib
import html
import io
import json
import os
import re
import ssl
import time
import urllib.error
import urllib.parse
import urllib.request

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from core.b2b_overwrite_guard import (
    B2B_OVERWRITE_ALERTS_FILENAME,
    delete_overwrite_alert,
    detect_b2b_company_overwrites,
    mark_all_overwrite_alerts_resolved,
    mark_overwrite_alert_resolved,
)
from core.inventory_calc import (
    classify_kakuho_staff_dept,
    extract_sales_staff_from_b2b_order,
    extract_smaregi_kakuho_rows,
    sanitize_kakuho_note,
)
from core.normalizers import (
    clean_code_str,
    clean_cust_name,
    clean_num,
    clean_product_name,
    normalize_target_staff_name,
)


def _safe_st_secret_get(key, default=""):
    try:
        return st.secrets.get(key, default)
    except Exception:
        return default


B2B_DOMAIN = "https://smilekidsb2b.com"
B2B_CLIENT_ID = _safe_st_secret_get("b2b_client_id", "8d73234fec0c1e1a6e61feb41510c09d425e7ea4")
B2B_CLIENT_SECRET = _safe_st_secret_get("b2b_client_secret", "74b520b84e782458cf7c114188adbe87af287405")
B2B_REDIRECT_URI = "https://localhost:8501"


def _get_b2b_ssl_context():
    """Windows Python 3.14等で証明書ストア未参照になる問題を回避するため、certifiの正規CAバンドルを使う"""
    try:
        import certifi
        ca_path = certifi.where()
        if ca_path and os.path.exists(ca_path):
            return ssl.create_default_context(cafile=ca_path)
    except Exception:
        pass
    return ssl.create_default_context()


def _is_b2b_cloud_env(base_share_path="", os_name=None):
    """Streamlit Cloud（Linux・ローカル共有フォルダ無し）環境かを判定する"""
    cur_os = os.name if os_name is None else str(os_name)
    if cur_os == "nt":
        return False
    share_p = str(base_share_path or "").strip()
    return not (share_p and os.path.isdir(share_p))


def _build_b2b_lookback_windows(date_from_str, deep_180=False):
    """過去受注→当月出荷分の取りこぼしを防ぐための窓分割（通常75日／深掘り時180日、各窓上限40ページ）"""
    base_dt = pd.to_datetime(date_from_str)
    spans = [
        (15, 1, 40),
        (30, 16, 40),
        (50, 31, 40),
        (75, 51, 40),
    ]
    if deep_180:
        spans += [
            (110, 76, 40),
            (145, 111, 40),
            (180, 146, 40),
        ]
    return [
        (
            (base_dt - pd.Timedelta(days=d_start)).strftime("%Y-%m-%d"),
            (base_dt - pd.Timedelta(days=d_end)).strftime("%Y-%m-%d"),
            max_p,
        )
        for d_start, d_end, max_p in spans
    ]


def _get_b2b_paths(ctx):
    gdrive_sync_dir = ctx["GDRIVE_SYNC_DIR"]
    base_dir = ctx["BASE_DIR"]
    return (
        os.path.join(gdrive_sync_dir, "b2b_oauth_token.json"),
        os.path.join(base_dir, "b2b_oauth_token.json"),
        os.path.join(gdrive_sync_dir, "b2b_orders_cache.json"),
    )


def _extract_token_dict(raw_obj):
    if not isinstance(raw_obj, dict):
        return {}
    d = dict(raw_obj.get("data")) if isinstance(raw_obj.get("data"), dict) else dict(raw_obj)
    acc = str(d.get("access_token", "") or "").strip()
    if acc:
        d["access_token"] = acc
        return d
    return {}


def load_b2b_token_info(ctx):
    b2b_token_file, local_b2b_token_file, _ = _get_b2b_paths(ctx)
    BASE_SHARE = ctx["BASE_SHARE"]
    get_gdrive_service_and_folder = ctx["get_gdrive_service_and_folder"]

    secret_acc = str(_safe_st_secret_get("b2b_access_token", "") or "").strip()
    secret_ref = str(_safe_st_secret_get("b2b_refresh_token", "") or "").strip()

    loaded_candidates = []
    for p in [b2b_token_file, local_b2b_token_file, os.path.join(BASE_SHARE, "b2b_oauth_token.json")]:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    d = _extract_token_dict(json.load(f))
                if d:
                    loaded_candidates.append(d)
            except Exception:
                pass

    if not loaded_candidates:
        service, folder_id = get_gdrive_service_and_folder()
        if service and folder_id:
            try:
                from googleapiclient.http import MediaIoBaseDownload
                q = f"'{folder_id}' in parents and name = 'b2b_oauth_token.json' and trashed = false"
                res = service.files().list(
                    q=q, fields="files(id, name, modifiedTime)",
                    orderBy="modifiedTime desc",
                    supportsAllDrives=True, includeItemsFromAllDrives=True
                ).execute().get("files", [])
                if res:
                    req = service.files().get_media(fileId=res[0]["id"], supportsAllDrives=True)
                    fh = io.BytesIO()
                    dl = MediaIoBaseDownload(fh, req)
                    done = False
                    while not done:
                        _, done = dl.next_chunk()
                    d = _extract_token_dict(json.loads(fh.getvalue().decode("utf-8", errors="replace")))
                    if d:
                        if "saved_at" not in d:
                            d["saved_at"] = time.time()
                        loaded_candidates.append(d)
                        for p in [b2b_token_file, local_b2b_token_file]:
                            try:
                                os.makedirs(os.path.dirname(p), exist_ok=True)
                                with open(p, "w", encoding="utf-8") as f_out:
                                    json.dump(d, f_out, ensure_ascii=False, indent=2)
                            except Exception:
                                pass
            except Exception:
                pass

    if loaded_candidates:
        loaded_candidates.sort(key=lambda x: float(x.get("saved_at", 0)), reverse=True)
        best = dict(loaded_candidates[0])
        if secret_acc and not best.get("access_token"):
            best["access_token"] = secret_acc
        if secret_ref and not best.get("refresh_token"):
            best["refresh_token"] = secret_ref
        if "saved_at" not in best:
            best["saved_at"] = time.time()
        return best

    if secret_acc:
        return {
            "access_token": secret_acc,
            "refresh_token": secret_ref,
            "expires_in": 8640000,
            "saved_at": time.time(),
        }

    return {}


def save_b2b_token_info(ctx, t_dict):
    b2b_token_file, local_b2b_token_file, _ = _get_b2b_paths(ctx)
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]

    clean_d = _extract_token_dict(t_dict)
    if not clean_d:
        return
    prev_info = {}
    for p in [b2b_token_file, local_b2b_token_file]:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f_old:
                    prev_info = _extract_token_dict(json.load(f_old))
                if prev_info:
                    break
            except Exception:
                pass
    if not clean_d.get("refresh_token") and prev_info.get("refresh_token"):
        clean_d["refresh_token"] = prev_info["refresh_token"]
    clean_d["saved_at"] = time.time()
    if not clean_d.get("expires_in"):
        clean_d["expires_in"] = 8640000

    for p in [b2b_token_file, local_b2b_token_file]:
        try:
            os.makedirs(os.path.dirname(p), exist_ok=True)
            with open(p, "w", encoding="utf-8") as f:
                json.dump(clean_d, f, ensure_ascii=False, indent=2)
        except Exception:
            pass
    upload_file_to_gdrive(local_b2b_token_file, "b2b_oauth_token.json")


def exchange_b2b_code_for_token(ctx, raw_code_or_url):
    code_str = str(raw_code_or_url).strip()
    m_c = re.search(r'[?&]code=([^&\s]+)', code_str)
    if m_c:
        code_str = m_c.group(1)
    token_url = f"{B2B_DOMAIN}/api/oauth/token.php"
    params = urllib.parse.urlencode({
        "client_id": B2B_CLIENT_ID,
        "client_secret": B2B_CLIENT_SECRET,
        "code": code_str,
        "grant_type": "client_credentials",
        "redirect_uri": B2B_REDIRECT_URI,
    }).encode("utf-8")
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Content-Type": "application/x-www-form-urlencoded",
    }
    req = urllib.request.Request(token_url, data=params, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=15, context=_get_b2b_ssl_context()) as resp:
            res_body = resp.read().decode("utf-8", errors="replace")
            res_json = json.loads(res_body)
            d_tok = _extract_token_dict(res_json)
            if d_tok:
                save_b2b_token_info(ctx, d_tok)
                return True, d_tok
            return False, res_json
    except urllib.error.HTTPError as e:
        err_body = ""
        try:
            err_body = e.read().decode("utf-8", errors="replace")
        except Exception:
            pass
        return False, f"HTTP {e.code} 応答本文: {err_body[:400]}"


def refresh_b2b_access_token_with_status(ctx, refresh_tok):
    if not refresh_tok:
        return None, "リフレッシュトークンがありません。"
    last_reason = "トークンの自動更新に失敗しました。"
    for ep in ["/api/oauth/token.php", "/oauth/token.php"]:
        try:
            token_url = f"{B2B_DOMAIN}{ep}"
            params = urllib.parse.urlencode({
                "grant_type": "refresh_token",
                "client_id": B2B_CLIENT_ID,
                "client_secret": B2B_CLIENT_SECRET,
                "refresh_token": refresh_tok,
            }).encode("utf-8")
            req = urllib.request.Request(token_url, data=params, method="POST")
            with urllib.request.urlopen(req, timeout=15, context=_get_b2b_ssl_context()) as resp:
                res_json = json.loads(resp.read().decode("utf-8", errors="replace"))
                d_tok = _extract_token_dict(res_json)
                if d_tok:
                    if not d_tok.get("refresh_token"):
                        d_tok["refresh_token"] = refresh_tok
                    save_b2b_token_info(ctx, d_tok)
                    return d_tok["access_token"], "自動更新完了"
                if isinstance(res_json, dict) and res_json.get("error_description"):
                    last_reason = str(res_json.get("error_description"))
        except urllib.error.HTTPError as e:
            if e.code in (400, 401, 403):
                last_reason = "リフレッシュトークンの有効期限が切れているため、再認可が必要です。"
            else:
                last_reason = f"認証サーバーとの通信が一時的に不安定です（HTTP {e.code}）。"
        except Exception:
            last_reason = "認証サーバーへの接続を確認できませんでした。"
    return None, last_reason


def get_valid_b2b_access_token(ctx):
    t_info = load_b2b_token_info(ctx)
    acc_tok = str(t_info.get("access_token", "") or "").strip()
    ref_tok = str(t_info.get("refresh_token", "") or "").strip()
    saved_at = float(t_info.get("saved_at", time.time()))
    try:
        expires_in = float(t_info.get("expires_in", 8640000))
    except Exception:
        expires_in = 8640000.0

    st.session_state.setdefault("_b2b_token_notice", "")
    st.session_state.setdefault("_b2b_needs_reauth", False)

    if not acc_tok:
        st.session_state["_b2b_needs_reauth"] = True
        return ""

    if ref_tok and expires_in >= 3600 and (time.time() - saved_at) > (expires_in - 86400):
        new_tok, reason_msg = refresh_b2b_access_token_with_status(ctx, ref_tok)
        if new_tok:
            st.session_state["_b2b_token_notice"] = "🔄 アクセストークンの有効期限が近づいていたため、新しいトークンへ自動更新しました。"
            st.session_state["_b2b_needs_reauth"] = False
            return new_tok
        st.session_state["_b2b_token_notice"] = f"⏳ {reason_msg}"
        st.session_state["_b2b_needs_reauth"] = True

    st.session_state["_b2b_needs_reauth"] = False
    return acc_tok


def _slim_b2b_order(od):
    """1伝票あたり約150個ある不要項目を削ぎ落とし、メモリ使用量を93%削減する"""
    if not isinstance(od, dict):
        return {}
    slim_details = []
    for dt in (od.get("details") if isinstance(od.get("details"), list) else []):
        if isinstance(dt, dict):
            slim_details.append({
                "product_code": dt.get("product_code") or dt.get("order_product_code") or "",
                "product_name": dt.get("product_name") or "",
                "product_jan_cd": dt.get("product_jan_cd") or "",
                "product_quantity": dt.get("product_quantity") or 0,
                "product_price_notax": (
                    dt.get("product_price_notax")
                    if dt.get("product_price_notax") not in (None, "")
                    else dt.get("product_price", 0)
                ),
                "plg_raku2_stock_price": dt.get("plg_raku2_stock_price") or 0,
            })
    return {
        "serial_order_id": str(od.get("serial_order_id", "")).strip(),
        "ec_order_id": str(od.get("ec_order_id", "")).strip(),
        "order_company_name": str(od.get("order_company_name", "")).strip(),
        "order_name01": str(od.get("order_name01", "")).strip(),
        "order_status": str(od.get("order_status", "")).strip(),
        "order_status_name": str(od.get("order_status_name", "")).strip(),
        "group_order_type": str(od.get("group_order_type", "0")).strip(),
        "hasso_date": str(od.get("hasso_date", "") or "").strip(),
        "commit_date": str(od.get("commit_date", "") or "").strip(),
        "plg_raku2_order_date": str(
            od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or ""
        ).strip(),
        "customer_charge": str(od.get("customer_charge", "") or "").strip(),
        "sales_staff": extract_sales_staff_from_b2b_order(od),
        "note": sanitize_kakuho_note(
            od.get("note") or od.get("order_message") or od.get("message") or od.get("shop_memo") or "",
            max_len=300,
        ),
        "subtotal": od.get("subtotal", 0),
        "tax": od.get("tax", 0),
        "discount": od.get("discount", 0),
        "details": slim_details,
    }


@st.cache_resource(show_spinner=False, max_entries=1)
def _parse_b2b_orders_json_cached(file_path, file_mtime, file_size):
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        raw_map = data.get("orders_map", {})
        slim_map = {k: _slim_b2b_order(v) for k, v in raw_map.items()}
        return {"orders_map": slim_map, "updated_at": data.get("updated_at", "")}
    except Exception:
        return {"orders_map": {}, "updated_at": ""}


def _sync_b2b_cache_from_source(ctx, force_drive=False, min_check_interval=60):
    """Googleドライブ(最新順)またはローカルGドライブに新しい b2b_orders_cache.json があれば自動取得する"""
    _, _, b2b_orders_cache_file = _get_b2b_paths(ctx)
    BASE_SHARE = ctx["BASE_SHARE"]
    IS_STAFF_ROLE = ctx["IS_STAFF_ROLE"]
    get_gdrive_service_and_folder = ctx["get_gdrive_service_and_folder"]

    local_share_b2b = os.path.join(BASE_SHARE, "b2b_orders_cache.json")
    if os.path.exists(local_share_b2b):
        try:
            if (not os.path.exists(b2b_orders_cache_file)) or (os.path.getmtime(local_share_b2b) > os.path.getmtime(b2b_orders_cache_file)):
                tmp_p = b2b_orders_cache_file + f".{os.getpid()}.tmp"
                with open(local_share_b2b, "rb") as f_in, open(tmp_p, "wb") as f_out:
                    f_out.write(f_in.read())
                os.replace(tmp_p, b2b_orders_cache_file)
                return True
        except Exception:
            pass
        return False

    if IS_STAFF_ROLE and (not force_drive) and os.path.exists(b2b_orders_cache_file):
        return False
    now_ts = time.time()
    last_chk = float(st.session_state.get("_b2b_drive_check_ts", 0.0))
    need_chk = force_drive or (not os.path.exists(b2b_orders_cache_file)) or ((now_ts - last_chk) >= min_check_interval)
    if not need_chk:
        return False

    st.session_state["_b2b_drive_check_ts"] = now_ts
    mtime_marker_file = b2b_orders_cache_file + ".drive_mtime"
    saved_drive_mtime = ""
    if os.path.exists(mtime_marker_file):
        try:
            with open(mtime_marker_file, "r", encoding="utf-8") as fm:
                saved_drive_mtime = fm.read().strip()
        except Exception:
            saved_drive_mtime = ""

    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id:
        return False

    try:
        from googleapiclient.http import MediaIoBaseDownload
        q = f"'{folder_id}' in parents and name = 'b2b_orders_cache.json' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, modifiedTime)",
            orderBy="modifiedTime desc",
            pageSize=5,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])
        if not res:
            return False
        latest_item = res[0]
        drive_mtime = str(latest_item.get("modifiedTime", "") or "")
        if force_drive or (not os.path.exists(b2b_orders_cache_file)) or (drive_mtime and drive_mtime != saved_drive_mtime):
            req = service.files().get_media(fileId=latest_item["id"], supportsAllDrives=True)
            fh = io.BytesIO()
            dl = MediaIoBaseDownload(fh, req)
            done = False
            while not done:
                _, done = dl.next_chunk()
            raw_bytes = fh.getvalue()
            if raw_bytes:
                tmp_p = b2b_orders_cache_file + f".{os.getpid()}.tmp"
                with open(tmp_p, "wb") as f_out:
                    f_out.write(raw_bytes)
                os.replace(tmp_p, b2b_orders_cache_file)
                try:
                    with open(mtime_marker_file, "w", encoding="utf-8") as fm:
                        fm.write(drive_mtime)
                except Exception:
                    pass
                return True
    except Exception:
        pass
    return False


def _load_b2b_orders_disk_cache(ctx, check_drive=True, force_drive=False):
    _, _, b2b_orders_cache_file = _get_b2b_paths(ctx)
    if check_drive or force_drive or (not os.path.exists(b2b_orders_cache_file)):
        _sync_b2b_cache_from_source(ctx, force_drive=force_drive, min_check_interval=60)
    if os.path.exists(b2b_orders_cache_file):
        try:
            mt = os.path.getmtime(b2b_orders_cache_file)
            sz = os.path.getsize(b2b_orders_cache_file)
            return _parse_b2b_orders_json_cached(b2b_orders_cache_file, mt, sz)
        except Exception:
            pass
    return {"orders_map": {}, "updated_at": ""}


def _now_jst():
    return datetime.utcnow() + timedelta(hours=9)


def _save_b2b_orders_disk_cache(ctx, orders_map, sync_to_drive=False):
    _, _, b2b_orders_cache_file = _get_b2b_paths(ctx)
    upload_file_to_gdrive = ctx["upload_file_to_gdrive"]
    now_str = _now_jst().strftime("%Y/%m/%d %H:%M:%S")
    slim_map = {k: _slim_b2b_order(v) for k, v in orders_map.items()}
    payload = {"orders_map": slim_map, "updated_at": now_str}
    try:
        with open(b2b_orders_cache_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
        if sync_to_drive:
            upload_file_to_gdrive(b2b_orders_cache_file, "b2b_orders_cache.json")
    except Exception:
        pass
    gc.collect()
    return now_str


def _get_b2b_alerts_file_paths(ctx):
    base_share = str(ctx.get("BASE_SHARE", "") or "")
    gdrive_sync_dir = str(ctx.get("GDRIVE_SYNC_DIR", "") or "")
    local_share_path = os.path.join(base_share, B2B_OVERWRITE_ALERTS_FILENAME) if base_share else ""
    sync_cache_path = os.path.join(gdrive_sync_dir, B2B_OVERWRITE_ALERTS_FILENAME) if gdrive_sync_dir else ""
    return local_share_path, sync_cache_path


def _atomic_write_json_local(path, payload):
    if not path:
        return
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    tmp_p = f"{path}.{os.getpid()}.tmp"
    with open(tmp_p, "w", encoding="utf-8") as fp:
        json.dump(payload, fp, ensure_ascii=False, indent=2)
    os.replace(tmp_p, path)


def _sync_b2b_alerts_from_source(ctx, force_drive=False, min_check_interval=60):
    """Googleドライブまたはローカル共有フォルダから b2b_overwrite_alerts.json の最新を取得する"""
    local_share_path, sync_cache_path = _get_b2b_alerts_file_paths(ctx)
    if local_share_path and os.path.exists(local_share_path):
        if sync_cache_path:
            try:
                if (not os.path.exists(sync_cache_path)) or (
                    os.path.getmtime(local_share_path) > os.path.getmtime(sync_cache_path)
                ):
                    os.makedirs(os.path.dirname(sync_cache_path) or ".", exist_ok=True)
                    tmp_p = f"{sync_cache_path}.{os.getpid()}.tmp"
                    with open(local_share_path, "rb") as f_in, open(tmp_p, "wb") as f_out:
                        f_out.write(f_in.read())
                    os.replace(tmp_p, sync_cache_path)
                    return True
            except Exception:
                pass
        return False

    base_share = str(ctx.get("BASE_SHARE", "") or "")
    if base_share and os.path.isdir(base_share):
        return False

    now_ts = time.time()
    last_chk = float(st.session_state.get("_b2b_alerts_drive_check_ts", 0.0))
    need_chk = force_drive or (not sync_cache_path) or (not os.path.exists(sync_cache_path)) or (
        (now_ts - last_chk) >= min_check_interval
    )
    if not need_chk:
        return False

    st.session_state["_b2b_alerts_drive_check_ts"] = now_ts
    fetch_fn = ctx.get("_fetch_latest_json_from_gdrive")
    if not callable(fetch_fn):
        return False
    try:
        raw = fetch_fn(B2B_OVERWRITE_ALERTS_FILENAME, expected_type=dict)
        if isinstance(raw, dict) and isinstance(raw.get("alerts"), list) and sync_cache_path:
            _atomic_write_json_local(sync_cache_path, raw)
            return True
    except Exception:
        pass
    return False


def _load_b2b_overwrite_alerts(ctx, check_drive=True, force_drive=False):
    local_share_path, sync_cache_path = _get_b2b_alerts_file_paths(ctx)
    if check_drive or force_drive:
        _sync_b2b_alerts_from_source(ctx, force_drive=force_drive, min_check_interval=60)
    cands = [p for p in (local_share_path, sync_cache_path) if p and os.path.exists(p)]
    cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    for p in cands:
        try:
            with open(p, "r", encoding="utf-8") as fp:
                raw = json.load(fp)
            if isinstance(raw, dict) and isinstance(raw.get("alerts"), list):
                return [dict(a) for a in raw["alerts"] if isinstance(a, dict)]
        except Exception:
            continue
    return []


def _save_b2b_overwrite_alerts(ctx, alerts_list, sync_to_drive=True):
    local_share_path, sync_cache_path = _get_b2b_alerts_file_paths(ctx)
    base_share = str(ctx.get("BASE_SHARE", "") or "")
    upload_file_to_gdrive = ctx.get("upload_file_to_gdrive")
    payload = {
        "alerts": [dict(a) for a in (alerts_list or []) if isinstance(a, dict)],
        "updated_at": _now_jst().strftime("%Y/%m/%d %H:%M:%S"),
    }
    try:
        if sync_cache_path:
            _atomic_write_json_local(sync_cache_path, payload)
        if local_share_path and base_share and os.path.isdir(base_share):
            _atomic_write_json_local(local_share_path, payload)
        elif sync_to_drive and callable(upload_file_to_gdrive) and sync_cache_path and os.path.exists(sync_cache_path):
            upload_file_to_gdrive(sync_cache_path, B2B_OVERWRITE_ALERTS_FILENAME)
    except Exception:
        pass


def _render_b2b_overwrite_order_card_html(snap, header_title, bg_color, border_color, title_color):
    snap = snap if isinstance(snap, dict) else {}
    comp = html.escape(str(snap.get("company") or "（会社名なし）"))
    o_dt = html.escape(str(snap.get("order_date") or "-"))
    st_nm = html.escape(str(snap.get("status") or "-"))
    c_dt = html.escape(str(snap.get("commit_date") or ""))
    shipped_badge = (
        f'<span style="background:#dc2626;color:#fff;padding:1px 6px;border-radius:4px;font-size:11px;font-weight:700;margin-left:6px;">出荷済 {c_dt}</span>'
        if snap.get("shipped")
        else f'<span style="background:#e2e8f0;color:#334155;padding:1px 6px;border-radius:4px;font-size:11px;font-weight:600;margin-left:6px;">{st_nm}</span>'
    )
    tot_qty = int(snap.get("total_qty") or 0)
    tot_amt = int(snap.get("total_amount") or 0)
    items = snap.get("items") or []
    rows_html = ""
    for it in items[:25]:
        cd = html.escape(str(it.get("code") or "-"))
        nm = html.escape(str(it.get("name") or ""))
        if len(nm) > 36:
            nm = nm[:35] + "…"
        q = int(it.get("qty") or 0)
        pr = int(it.get("price") or 0)
        am = int(it.get("amount") or (q * pr))
        rows_html += (
            f"<tr>"
            f"<td style='padding:3px 5px;border-bottom:1px solid #e2e8f0;white-space:nowrap;font-weight:600;'>{cd}</td>"
            f"<td style='padding:3px 5px;border-bottom:1px solid #e2e8f0;'>{nm}</td>"
            f"<td style='padding:3px 5px;border-bottom:1px solid #e2e8f0;text-align:right;white-space:nowrap;'>{q:,}</td>"
            f"<td style='padding:3px 5px;border-bottom:1px solid #e2e8f0;text-align:right;white-space:nowrap;'>¥{am:,}</td>"
            f"</tr>"
        )
    if not rows_html:
        rows_html = "<tr><td colspan='4' style='padding:6px;color:#64748b;text-align:center;'>商品明細なし</td></tr>"
    extra_note = (
        f"<div style='font-size:11px;color:#64748b;margin-top:4px;'>※他 {len(items) - 25} 明細あり</div>"
        if len(items) > 25
        else ""
    )
    return f"""
    <div style="background:{bg_color};border:1px solid {border_color};border-radius:8px;padding:10px 12px;">
      <div style="font-size:12px;font-weight:700;color:{title_color};margin-bottom:4px;">{html.escape(header_title)}</div>
      <div style="font-size:15px;font-weight:800;color:#0f172a;margin-bottom:4px;">🏢 {comp}{shipped_badge}</div>
      <div style="font-size:12px;color:#334155;margin-bottom:8px;">
        受注日: <b>{o_dt}</b> ｜ 合計: <b>{tot_qty:,} 個</b> ／ <b>¥{tot_amt:,}</b>
      </div>
      <table style="width:100%;border-collapse:collapse;font-size:12px;background:#fff;border-radius:4px;overflow:hidden;">
        <thead>
          <tr style="background:#f8fafc;color:#475569;text-align:left;">
            <th style="padding:4px 5px;border-bottom:1px solid #cbd5e1;">品番</th>
            <th style="padding:4px 5px;border-bottom:1px solid #cbd5e1;">商品名</th>
            <th style="padding:4px 5px;border-bottom:1px solid #cbd5e1;text-align:right;">数量</th>
            <th style="padding:4px 5px;border-bottom:1px solid #cbd5e1;text-align:right;">小計</th>
          </tr>
        </thead>
        <tbody>{rows_html}</tbody>
      </table>
      {extra_note}
    </div>
    """


def _render_b2b_overwrite_alerts_section(ctx, all_alerts):
    """未対応の『別会社への注文番号上書きアラート』をB2B画面上部に表示する（0件の時は何も表示しない）"""
    unresolved = [a for a in (all_alerts or []) if not a.get("resolved")]
    if not unresolved:
        return

    st.markdown(
        f"""
        <div style="background:#fef2f2;border:2px solid #dc2626;border-radius:10px;padding:12px 16px;margin:6px 0 10px 0;">
          <div style="font-size:16px;font-weight:800;color:#991b1b;">
            🚨 別会社への注文番号上書きを検知しました（未対応 {len(unresolved)} 件）
          </div>
          <div style="font-size:12.5px;color:#7f1d1d;margin-top:4px;">
            同じ注文番号（または受注ID）が別の得意先で上書きされたため、上書き前の元データ（会社名・出荷状態・商品明細）を自動退避しました。確認・対応が終わったら「✅ 対応済み（アラートを消す）」を押してください。
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if len(unresolved) >= 2:
        _c_sp, _c_all = st.columns([4.0, 1.2])
        with _c_all:
            if st.button("✅ すべて対応済みにする", key="b2b_ow_resolve_all_btn", use_container_width=True):
                latest = _load_b2b_overwrite_alerts(ctx, check_drive=True, force_drive=True) or all_alerts
                updated = mark_all_overwrite_alerts_resolved(latest)
                _save_b2b_overwrite_alerts(ctx, updated, sync_to_drive=True)
                st.rerun()

    for idx, al in enumerate(unresolved):
        aid = str(al.get("alert_id") or f"idx_{idx}")
        aid_h = hashlib.md5(aid.encode("utf-8")).hexdigest()[:10]
        ec_oid = str(al.get("ec_order_id") or "").strip()
        s_oid = str(al.get("serial_order_id") or "").strip()
        det_at = str(al.get("detected_at") or "").strip()
        match_by = str(al.get("match_by") or "").strip()
        old_od = al.get("old_order") or {}
        new_od = al.get("new_order") or {}
        old_comp = str(old_od.get("company") or "不明")
        new_comp = str(new_od.get("company") or "不明")

        id_parts = []
        if ec_oid:
            id_parts.append(f"EC注文番号: **{ec_oid}**")
        if s_oid:
            id_parts.append(f"受注ID: **{s_oid}**")
        id_label = " ／ ".join(id_parts) if id_parts else "注文番号不明"

        with st.container(border=True):
            c_hdr, c_btn = st.columns([3.8, 1.4])
            with c_hdr:
                st.markdown(f"🔴 {id_label}　｜　**{old_comp}** ➔ **{new_comp}**")
                st.caption(f"検知日時: {det_at}　｜　検知根拠: {match_by}")
                if old_od.get("shipped"):
                    st.markdown(
                        f"<div style='color:#b91c1c;font-size:12.5px;font-weight:700;margin-bottom:4px;'>"
                        f"⚠️ 元の注文はすでに出荷済み（出荷日: {html.escape(str(old_od.get('commit_date') or '-'))}）でした。入金消込・発送履歴のズレにご注意ください。"
                        f"</div>",
                        unsafe_allow_html=True,
                    )
            with c_btn:
                if st.button("✅ 対応済み（アラートを消す）", key=f"b2b_ow_res_{idx}_{aid_h}", type="primary", use_container_width=True):
                    latest = _load_b2b_overwrite_alerts(ctx, check_drive=True, force_drive=True) or all_alerts
                    updated = mark_overwrite_alert_resolved(latest, aid)
                    _save_b2b_overwrite_alerts(ctx, updated, sync_to_drive=True)
                    st.rerun()

            c_old, c_new = st.columns(2)
            with c_old:
                st.markdown(
                    _render_b2b_overwrite_order_card_html(
                        old_od,
                        "📦 上書き前（元の注文・退避データ）",
                        bg_color="#fff5f5",
                        border_color="#fca5a5",
                        title_color="#991b1b",
                    ),
                    unsafe_allow_html=True,
                )
            with c_new:
                st.markdown(
                    _render_b2b_overwrite_order_card_html(
                        new_od,
                        "📝 上書き後（現在のスマレジ注文）",
                        bg_color="#eff6ff",
                        border_color="#93c5fd",
                        title_color="#1d4ed8",
                    ),
                    unsafe_allow_html=True,
                )


def _render_b2b_overwrite_history_expander(ctx, all_alerts):
    """対応済みの過去アラート履歴をB2B画面最下部に折りたたみ表示する（0件の時は何も表示しない）"""
    resolved = [a for a in (all_alerts or []) if a.get("resolved")]
    if not resolved:
        return
    with st.expander(f"🗂️ 過去の別会社上書きアラート履歴（対応済 {len(resolved)} 件）", expanded=False):
        st.caption("※対応済みにしたアラートの退避記録です。不要になった履歴は右の「🗑️ 削除」で消せます。")
        for idx, al in enumerate(resolved[:30]):
            aid = str(al.get("alert_id") or f"hist_{idx}")
            aid_h = hashlib.md5(aid.encode("utf-8")).hexdigest()[:10]
            ec_oid = str(al.get("ec_order_id") or "").strip()
            s_oid = str(al.get("serial_order_id") or "").strip()
            old_od = al.get("old_order") or {}
            new_od = al.get("new_order") or {}
            old_comp = str(old_od.get("company") or "不明")
            new_comp = str(new_od.get("company") or "不明")
            det_at = str(al.get("detected_at") or "-")
            res_at = str(al.get("resolved_at") or "-")
            id_txt = f"EC:{ec_oid}" if ec_oid else f"受注ID:{s_oid}"

            c_info, c_del = st.columns([4.4, 0.8])
            with c_info:
                st.markdown(
                    f"✅ **{id_txt}** ｜ {old_comp}（¥{int(old_od.get('total_amount') or 0):,} / {int(old_od.get('total_qty') or 0):,}個） ➔ {new_comp}（¥{int(new_od.get('total_amount') or 0):,} / {int(new_od.get('total_qty') or 0):,}個）"
                )
                st.caption(f"検知: {det_at} ／ 対応済: {res_at}")
            with c_del:
                if st.button("🗑️ 削除", key=f"b2b_ow_del_{idx}_{aid_h}", use_container_width=True):
                    latest = _load_b2b_overwrite_alerts(ctx, check_drive=True, force_drive=True) or all_alerts
                    updated = delete_overwrite_alert(latest, aid)
                    _save_b2b_overwrite_alerts(ctx, updated, sync_to_drive=True)
                    st.rerun()


def fetch_b2b_orders_into_cache(ctx, date_from_str, date_to_str, access_token, max_pages=45, silent=False, commit_from_str=None, deep_180=False):
    if not access_token:
        return [], "アクセストークンが未設定です", ""
    cache_data = _load_b2b_orders_disk_cache(ctx)
    orders_map = cache_data.get("orders_map", {})
    prev_orders_snapshot = dict(orders_map)
    headers = {
        "Authorization": f"Bearer {access_token}",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    }

    prog_bar = None if silent else st.progress(0, text="スマレジEC・B2Bから受注データを取得しています...")

    # ステップ1：指定期間の注文を最後まで全件取得（1回最大50件なのでoffsetを50ずつ進めて全件取得）
    offset = 0
    limit = 50
    fetched_in_step1 = 0
    for page_i in range(max(max_pages, 60)):
        q_params = urllib.parse.urlencode({
            "order_date_from": f"{date_from_str} 00:00:00",
            "order_date_to": f"{date_to_str} 23:59:59",
            "limit": limit,
            "offset": offset
        })
        url = f"{B2B_DOMAIN}/api/v1/orders.php?{q_params}"
        req = urllib.request.Request(url, headers=headers, method="GET")
        try:
            with urllib.request.urlopen(req, timeout=25, context=_get_b2b_ssl_context()) as resp:
                data = json.loads(resp.read().decode("utf-8", errors="replace"))
            orders_batch = data.get("orders", [])
            if not isinstance(orders_batch, list) or not orders_batch:
                break
            for od in orders_batch:
                if isinstance(od, dict):
                    oid = str(od.get("serial_order_id", "")).strip()
                    if oid:
                        orders_map[oid] = _slim_b2b_order(od)
                        fetched_in_step1 += 1
            if prog_bar is not None:
                prog_bar.progress(
                    min(1.0, (page_i + 1) / max(max_pages, 60)),
                    text=f"受注データを取得中...（今回取得: {fetched_in_step1:,} 件 / キャッシュ合計: {len(orders_map):,} 件）"
                )
            if len(orders_batch) < limit:
                break
            offset += limit
            time.sleep(1.05)
        except urllib.error.HTTPError as e:
            if prog_bar is not None:
                prog_bar.empty()
            err_body = ""
            try:
                err_body = e.read().decode("utf-8", errors="replace")[:300]
            except Exception:
                pass
            up_str = _save_b2b_orders_disk_cache(ctx, orders_map, sync_to_drive=False)
            if e.code == 401:
                return list(orders_map.values()), f"AUTH_EXPIRED (401): {err_body}", up_str
            return list(orders_map.values()), f"HTTP {e.code} 拒否エラー: {err_body}", up_str
        except Exception as e:
            if prog_bar is not None:
                prog_bar.empty()
            up_str = _save_b2b_orders_disk_cache(ctx, orders_map, sync_to_drive=False)
            return list(orders_map.values()), f"API通信を確認できませんでした（{str(e)}）。", up_str

    # ステップ2：過去受注→当月出荷分の取りこぼしを防ぐため、細かい窓に区切って確実にスキャン（通常75日／深掘り時180日）
    if commit_from_str and not silent:
        ssl_ctx = _get_b2b_ssl_context()
        windows = _build_b2b_lookback_windows(date_from_str, deep_180=deep_180)
        for w_idx, (w_from, w_to, w_max_p) in enumerate(windows, 1):
            offset_p = 0
            for page_p in range(w_max_p):
                time.sleep(1.02)
                q_p = urllib.parse.urlencode({
                    "order_date_from": f"{w_from} 00:00:00",
                    "order_date_to": f"{w_to} 23:59:59",
                    "limit": limit,
                    "offset": offset_p
                })
                req_p = urllib.request.Request(f"{B2B_DOMAIN}/api/v1/orders.php?{q_p}", headers=headers, method="GET")
                d_p = None
                for _retry in range(2):
                    try:
                        with urllib.request.urlopen(req_p, timeout=25, context=ssl_ctx) as resp_p:
                            d_p = json.loads(resp_p.read().decode("utf-8", errors="replace"))
                        break
                    except Exception:
                        if _retry == 0:
                            time.sleep(1.2)
                        else:
                            d_p = None
                if not isinstance(d_p, dict):
                    break
                batch_p = d_p.get("orders", [])
                if not batch_p:
                    break
                for od_p in batch_p:
                    slim_p = _slim_b2b_order(od_p)
                    oid_p = slim_p.get("serial_order_id", "")
                    c_dt_p = slim_p.get("commit_date", "")[:10].replace("/", "-")
                    if oid_p and ((c_dt_p and c_dt_p >= commit_from_str) or not c_dt_p or c_dt_p.startswith("0000")):
                        orders_map[oid_p] = slim_p
                if prog_bar is not None:
                    prog_bar.progress(min(1.0, (page_p + 1) / w_max_p), text=f"過去受注({w_idx}/{len(windows)}: {w_from}〜{w_to})の当月出荷分を照合中... ({len(orders_map):,} 件)")
                if len(batch_p) < limit:
                    break
                offset_p += limit

    # ステップ3：キャッシュ内の在庫確保(ID=17)伝票を serial_order_id で毎回最新化
    import datetime as _dt_mod
    _kk_oids = []
    _unsh_cands = []
    _cut_180_s = (_dt_mod.date.today() - _dt_mod.timedelta(days=180)).strftime("%Y-%m-%d")
    for oid_k, od_k in list(orders_map.items()):
        if not oid_k or not isinstance(od_k, dict):
            continue
        _sc = str(od_k.get("order_status", "") or "").strip()
        _sn = str(od_k.get("order_status_name", "") or "").strip()
        if _sc == "17" or "在庫確保" in _sn:
            _kk_oids.append(oid_k)
            continue
        if silent or (not commit_from_str):
            if "キャンセル" in _sn or "取消" in _sn or _sc == "71":
                continue
            _cd = str(od_k.get("commit_date", "") or "").strip()
            if _cd and len(_cd) >= 10 and not _cd.startswith("0000"):
                continue
            _od_d = str(od_k.get("plg_raku2_order_date", "") or "").strip()[:10].replace("/", "-")
            if len(_od_d) == 10 and _cut_180_s <= _od_d < date_from_str:
                _unsh_cands.append((_od_d, oid_k))
    if _unsh_cands:
        _unsh_cands.sort(reverse=True)
        _kk_oids.extend([oid_u for _, oid_u in _unsh_cands[:25]])
    if _kk_oids:
        _kk_ssl = _get_b2b_ssl_context()
        for _ki, _koid in enumerate(_kk_oids):
            if _ki > 0:
                time.sleep(0.35)
            try:
                _qk = urllib.parse.urlencode({"serial_order_id": _koid, "limit": 5, "offset": 0})
                _reqk = urllib.request.Request(f"{B2B_DOMAIN}/api/v1/orders.php?{_qk}", headers=headers, method="GET")
                with urllib.request.urlopen(_reqk, timeout=20, context=_kk_ssl) as _respk:
                    _dk = json.loads(_respk.read().decode("utf-8", errors="replace"))
                _found_k = False
                for _odk in (_dk.get("orders") or []):
                    if isinstance(_odk, dict) and str(_odk.get("serial_order_id", "")).strip() == _koid:
                        orders_map[_koid] = _slim_b2b_order(_odk)
                        _found_k = True
                        break
                # スマレジ側で削除された在庫確保伝票（API正常応答で空配列）はキャッシュから安全除去しゾンビ化を防止
                if (
                    not _found_k
                    and isinstance(_dk, dict)
                    and (not _dk.get("error"))
                    and isinstance(_dk.get("orders"), list)
                    and len(_dk["orders"]) == 0
                ):
                    _prev_od = orders_map.get(_koid)
                    if isinstance(_prev_od, dict) and (
                        str(_prev_od.get("order_status", "") or "").strip() == "17"
                        or "在庫確保" in str(_prev_od.get("order_status_name", "") or "")
                    ):
                        orders_map.pop(_koid, None)
            except Exception:
                pass

    if prog_bar is not None:
        prog_bar.empty()
    try:
        existing_alerts = _load_b2b_overwrite_alerts(ctx, check_drive=False)
        merged_alerts, newly_added_alerts = detect_b2b_company_overwrites(
            prev_orders_snapshot,
            orders_map,
            existing_alerts=existing_alerts,
            detected_at=_now_jst().strftime("%Y/%m/%d %H:%M:%S"),
        )
        if newly_added_alerts:
            _save_b2b_overwrite_alerts(ctx, merged_alerts, sync_to_drive=(not silent))
    except Exception:
        pass
    up_str = _save_b2b_orders_disk_cache(ctx, orders_map, sync_to_drive=(not silent))
    st.session_state["_last_b2b_auto_sync_ts"] = time.time()
    return list(orders_map.values()), "OK", up_str


def build_b2b_tables_pure(raw_orders, d_from, d_to, basis_mode, cost_master_dict, cust_to_staff_map):
    """B2B受注ヘッダDF・商品明細DFを構築する純粋関数"""
    cost_map = cost_master_dict or {}
    c2s_map = cust_to_staff_map or {}
    order_header_rows = []
    detail_rows = []
    for od in (raw_orders or []):
        oid = str(od.get("serial_order_id", "")).strip()
        comp = clean_cust_name(str(od.get("order_company_name", "")).strip()) or str(od.get("order_name01", "")).strip()
        status_cd = str(od.get("order_status", "") or "").strip().lower()
        status_nm = str(od.get("order_status_name", "")).strip()
        # キャンセル・取消・在庫確保フォルダ(ID=17)・親まとめ伝票は通常受注（見込売上・在庫不足判定）から除外（二重引き防止）
        if status_cd in ("cancel", "cancelled", "17") or "キャンセル" in status_nm or "取消" in status_nm or "在庫確保" in status_nm:
            continue
        if str(od.get("group_order_type", "0") or "0").strip() == "1":
            continue

        hasso_dt = str(od.get("hasso_date", "") or "").strip()
        commit_dt = str(od.get("commit_date", "") or "").strip()
        ord_dt_raw = str(
            od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or hasso_dt or commit_dt or ""
        ).strip()

        ord_date_10 = ord_dt_raw[:10].replace("/", "-") if len(ord_dt_raw) >= 10 else ""
        commit_date_10 = commit_dt[:10].replace("/", "-") if (commit_dt and len(commit_dt) >= 10 and not commit_dt.startswith("0000")) else ""

        is_shipped = bool(commit_date_10)
        ship_badge = "✅ 出荷済" if is_shipped else "⏳ 未出荷(見込み)"

        if basis_mode.startswith("🚚"):
            if is_shipped:
                target_d = commit_date_10 or ord_date_10
                if not (d_from <= target_d <= d_to):
                    continue
            else:
                if ord_date_10 and not (d_from <= ord_date_10 <= d_to):
                    continue
        else:
            if ord_date_10 and not (d_from <= ord_date_10 <= d_to):
                continue

        staff_nm = extract_sales_staff_from_b2b_order(od, cust_to_staff_map=c2s_map)
        if not staff_nm:
            staff_raw = str(od.get("customer_charge", "") or "").strip()
            staff_nm = normalize_target_staff_name(staff_raw) if staff_raw else ""
        if not staff_nm and comp:
            staff_nm = c2s_map.get(comp, "")

        details = od.get("details", [])
        ord_notax_sum = 0
        ord_cost_sum = 0
        ord_qty_sum = 0
        item_summary_list = []

        for dt_item in (details if isinstance(details, list) else []):
            sku = clean_code_str(dt_item.get("product_code") or dt_item.get("order_product_code") or "")
            pname = clean_product_name(str(dt_item.get("product_name", "")).strip())
            jan = str(dt_item.get("product_jan_cd", "") or "").strip()
            qty = int(clean_num(dt_item.get("product_quantity", 0)))
            raw_u_p = dt_item.get("product_price_notax")
            if raw_u_p in (None, ""):
                raw_u_p = dt_item.get("product_price", 0)
            u_price_f = clean_num(raw_u_p)
            u_price = int(round(u_price_f))
            line_amt = int(round(u_price_f * qty))
            api_cost = clean_num(dt_item.get("plg_raku2_stock_price", 0))
            u_cost = int(round(api_cost)) if api_cost > 0 else int(round(clean_num(cost_map.get(sku, 0))))
            line_cost = u_cost * qty
            line_prof = line_amt - line_cost
            line_margin = round(line_prof / line_amt * 100.0, 1) if line_amt > 0 else 0.0

            ord_notax_sum += line_amt
            ord_cost_sum += line_cost
            ord_qty_sum += qty
            if sku or pname:
                item_summary_list.append(f"{sku}({qty})")

            detail_rows.append({
                "区分": ship_badge,
                "受注日時": ord_dt_raw[:16],
                "出荷予定日": hasso_dt[:10] if hasso_dt else "",
                "受注ID": int(oid) if oid.isdigit() else oid,
                "受注ステータス": status_nm,
                "得意先名": comp,
                "商品コード": sku,
                "商品名": pname,
                "JANコード": jan,
                "数量": qty,
                "単価(税別)": u_price,
                "金額(税別)": line_amt,
                "原価合計": line_cost,
                "粗利額": line_prof,
                "粗利率_数値": line_margin,
                "粗利率": f"{line_margin:.1f}%" if line_amt > 0 else "-",
                "出荷日": commit_date_10,
                "担当者": staff_nm,
            })

        disc_val = int(round(clean_num(od.get("discount", 0))))
        if ord_notax_sum == 0:
            sub_tax_in = int(clean_num(od.get("subtotal", 0)))
            tax_v = int(clean_num(od.get("tax", 0)))
            ord_notax_sum = (sub_tax_in - tax_v) if tax_v > 0 else int(round(sub_tax_in / 1.10))

        ord_prof_sum = ord_notax_sum - ord_cost_sum + disc_val
        ord_margin_pct = round(ord_prof_sum / ord_notax_sum * 100.0, 1) if ord_notax_sum > 0 else 0.0

        order_header_rows.append({
            "区分": ship_badge,
            "受注日時": ord_dt_raw[:16],
            "出荷予定日": hasso_dt[:10] if hasso_dt else "",
            "受注ID": int(oid) if oid.isdigit() else oid,
            "受注ステータス": status_nm,
            "得意先名": comp,
            "注文商品内訳(抜粋)": " / ".join(item_summary_list[:4]) + (" 他" if len(item_summary_list) > 4 else ""),
            "点数合計": ord_qty_sum,
            "商品代金(税別)": ord_notax_sum,
            "調整額": disc_val,
            "原価合計": ord_cost_sum,
            "粗利額": ord_prof_sum,
            "粗利率_数値": ord_margin_pct,
            "粗利率": f"{ord_margin_pct:.1f}%" if ord_notax_sum > 0 else "-",
            "出荷日": commit_date_10,
            "担当者": staff_nm,
        })
    return pd.DataFrame(order_header_rows), pd.DataFrame(detail_rows)


@st.cache_data(show_spinner=False, max_entries=2)
def _build_b2b_tables_cached(
    cache_sig, d_from, d_to, basis_mode, cost_len, df_len,
    _raw_orders, _cost_master_dict, _cust_to_staff_map,
):
    return build_b2b_tables_pure(
        _raw_orders, d_from, d_to, basis_mode, _cost_master_dict, _cust_to_staff_map
    )


def compute_b2b_kpi_and_alerts_pure(hdr_df, det_df, today_str, today_slash, logi_inv_map, yayoi_kakuho_map):
    """4大サマリーカード集計と低粗利・在庫不足アラートを算出する純粋関数"""
    unshipped_df = hdr_df[hdr_df["区分"].str.contains("未出荷")].copy()
    shipped_df = hdr_df[hdr_df["区分"].str.contains("出荷済")].copy()
    today_df = hdr_df[
        hdr_df["受注日時"].str.startswith(today_str) | hdr_df["受注日時"].str.startswith(today_slash)
    ].copy()

    unshipped_amt = int(unshipped_df["商品代金(税別)"].sum())
    unshipped_prof = int(unshipped_df["粗利額"].sum())
    unshipped_mgn = (unshipped_prof / unshipped_amt * 100.0) if unshipped_amt > 0 else 0.0

    shipped_amt = int(shipped_df["商品代金(税別)"].sum())
    shipped_prof = int(shipped_df["粗利額"].sum())
    shipped_margin = (shipped_prof / shipped_amt * 100.0) if shipped_amt > 0 else 0.0

    today_amt = int(today_df["商品代金(税別)"].sum())
    today_prof = int(today_df["粗利額"].sum())
    today_mgn = (today_prof / today_amt * 100.0) if today_amt > 0 else 0.0
    today_cnt = len(today_df)

    if det_df is not None and not det_df.empty:
        low_margin_det_df = det_df[(det_df["金額(税別)"] > 0) & (det_df["粗利率_数値"] < 30.0)].sort_values("粗利率_数値", ascending=True)
        unship_det_df = det_df[det_df["区分"].str.contains("未出荷")].copy()
    else:
        low_margin_det_df = pd.DataFrame()
        unship_det_df = pd.DataFrame()

    inv_map = logi_inv_map or {}
    kk_map = yayoi_kakuho_map or {}
    stock_short_rows = []
    if not unship_det_df.empty:
        unship_sku_agg = unship_det_df.groupby(["商品コード", "商品名"], as_index=False).agg(
            未出荷受注数=("数量", "sum"),
            未出荷金額=("金額(税別)", "sum"),
            件数=("受注ID", "nunique"),
        ).sort_values("未出荷受注数", ascending=False)
        for _, ur in unship_sku_agg.iterrows():
            sk_u = str(ur["商品コード"]).strip()
            req_q = int(ur["未出荷受注数"])
            l_inf = inv_map.get(sk_u, {})
            good_q = int(l_inf.get("good_qty", 0))
            y_res = int(kk_map.get(sk_u, 0))
            free_q = good_q - y_res
            after_ship_q = free_q - req_q
            stock_short_rows.append({
                "sku": sk_u,
                "name": str(ur["商品名"]),
                "cnt": int(ur["件数"]),
                "req_qty": req_q,
                "amt": int(ur["未出荷金額"]),
                "good_qty": good_q,
                "yayoi_res": y_res,
                "free_qty": free_q,
                "after_qty": after_ship_q,
                "is_alert": (after_ship_q < 0 or (sk_u in inv_map and free_q < req_q)),
            })
    stock_alert_cnt = sum(1 for x in stock_short_rows if x["is_alert"])
    low_mgn_cnt = len(low_margin_det_df)
    total_alert_cnt = low_mgn_cnt + stock_alert_cnt
    return {
        "unshipped_df": unshipped_df,
        "shipped_df": shipped_df,
        "today_df": today_df,
        "unshipped_amt": unshipped_amt,
        "unshipped_prof": unshipped_prof,
        "unshipped_mgn": unshipped_mgn,
        "shipped_amt": shipped_amt,
        "shipped_prof": shipped_prof,
        "shipped_margin": shipped_margin,
        "today_amt": today_amt,
        "today_prof": today_prof,
        "today_mgn": today_mgn,
        "today_cnt": today_cnt,
        "low_margin_det_df": low_margin_det_df,
        "unship_det_df": unship_det_df,
        "stock_short_rows": stock_short_rows,
        "stock_alert_cnt": stock_alert_cnt,
        "low_mgn_cnt": low_mgn_cnt,
        "total_alert_cnt": total_alert_cnt,
    }


def build_b2b_prod_ranking_pure(det_df, is_asc=False):
    """売れた商品ランキング集計の純粋関数"""
    if det_df is None or det_df.empty:
        return pd.DataFrame()
    prod_agg_df = det_df.groupby(["商品コード", "商品名", "JANコード"], as_index=False).agg(
        注文回数=("受注ID", "nunique"),
        売上数量=("数量", "sum"),
        売上金額_税別=("金額(税別)", "sum"),
        原価合計=("原価合計", "sum"),
        粗利額=("粗利額", "sum"),
    )
    prod_agg_df["平均単価"] = (prod_agg_df["売上金額_税別"] / prod_agg_df["売上数量"].replace(0, 1)).round().astype(int)
    prod_agg_df["粗利率_数値"] = (prod_agg_df["粗利額"] / prod_agg_df["売上金額_税別"].replace(0, 1) * 100.0).round(1)
    prod_agg_df["粗利率"] = prod_agg_df.apply(lambda r: f"{r['粗利率_数値']:.1f}%" if r["売上金額_税別"] > 0 else "-", axis=1)
    prod_agg_df = prod_agg_df.sort_values(by="売上金額_税別", ascending=is_asc).reset_index(drop=True)
    prod_agg_df = prod_agg_df[["商品コード", "商品名", "JANコード", "注文回数", "売上数量", "平均単価", "売上金額_税別", "原価合計", "粗利額", "粗利率"]]
    prod_agg_df.columns = ["商品コード", "商品名", "JANコード", "注文伝票数", "売上数量", "平均単価", "金額(税別)", "原価合計", "粗利額", "粗利率"]
    return prod_agg_df


def render_b2b_realtime_view(ctx):
    """⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API) 画面を描画"""
    df = ctx["df"]
    cost_master_dict = ctx["cost_master_dict"]
    cached_cust_to_staff_map = ctx["cached_cust_to_staff_map"]
    logi_inv_map = ctx["logi_inv_map"]
    yayoi_kakuho_map = ctx["yayoi_kakuho_map"]
    active_bookmark_staff = ctx["active_bookmark_staff"]
    render_universal_table = ctx["render_universal_table"]

    st.markdown("#### ⚡ 楽楽B2B（スマレジEC・B2B）リアルタイム受注 ＆ 見込み売上速報")

    auth_url = (
        f"{B2B_DOMAIN}/api/oauth/authorize.php?"
        f"client_id={B2B_CLIENT_ID}&redirect_uri={urllib.parse.quote(B2B_REDIRECT_URI)}"
        f"&response_type=code&state=asahi2026"
    )
    current_token = get_valid_b2b_access_token(ctx)
    if st.session_state.get("_b2b_token_notice"):
        st.info(st.session_state["_b2b_token_notice"])

    need_open_auth = (not bool(current_token)) or bool(st.session_state.get("_b2b_needs_reauth", False))
    with st.expander("🔑 API接続ステータス・トークン設定（100日間有効）", expanded=need_open_auth):
        if current_token and not st.session_state.get("_b2b_needs_reauth", False):
            t_info = load_b2b_token_info(ctx)
            saved_dt = (datetime.utcfromtimestamp(t_info.get("saved_at", time.time())) + timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
            st.success(f"✅ スマレジEC・B2B API 接続済み（トークン取得日時: {saved_dt} ／ 有効期間: 100日間）")
        else:
            st.warning("⚠️ アクセストークンが未設定または有効期限切れです。手順①から新しい認可コードを取得して保存してください。")

        st.markdown(f"**手順①：** [👉 ここをクリックしてスマレジEC・B2Bの認可画面を開く]({auth_url}) （承認すると `https://localhost:8501/?code=...` に移動します）")
        col_c_in, col_c_btn = st.columns([3.2, 1.2])
        with col_c_in:
            in_auth_code = st.text_input("手順②：移動後のアドレスバーのURL全体（または code= の後ろの文字列）をここに貼り付け", placeholder="例: https://localhost:8501/?code=abcdef123456&state=asahi2026")
        with col_c_btn:
            st.write("")
            if st.button("🚀 トークンを発行して保存", type="primary", use_container_width=True):
                if in_auth_code.strip():
                    try:
                        ok, res_obj = exchange_b2b_code_for_token(ctx, in_auth_code.strip())
                        if ok:
                            st.session_state["_b2b_needs_reauth"] = False
                            st.session_state["_b2b_token_notice"] = ""
                            st.success("✅ アクセストークンの取得・保存に成功しました！")
                            time.sleep(0.5)
                            st.rerun()
                        else:
                            st.warning(f"⚠️ トークンを取得できませんでした（使用済みコードの可能性があります）。手順①のリンクから新しく認可コードを取得してください。詳細: {res_obj}")
                    except Exception as e_auth:
                        st.warning(f"⚠️ 認可コードの有効期限切れ、またはすでに使用済みのコードです。手順①のリンクから再度開いて新しいURLを貼り付けてください。（{e_auth}）")

    if not current_token:
        st.stop()

    now_d = _now_jst().date()
    first_d = datetime(now_d.year, now_d.month, 1).date()
    c_ap1, c_ap2, c_ap3, c_ap4, c_ap5, c_ap6 = st.columns([1.0, 1.0, 1.4, 1.3, 1.2, 1.1])
    with c_ap1:
        api_d_from = st.date_input("📅 開始日", value=first_d, key="b2b_api_d_from")
    with c_ap2:
        api_d_to = st.date_input("📅 終了日", value=now_d, key="b2b_api_d_to")
    with c_ap3:
        date_basis_mode = st.selectbox(
            "📊 期間集計の基準日",
            ["🚚 出荷日基準（＋未出荷は受注日）", "🛒 受注日基準（注文日ベース）"],
            index=0
        )
    with c_ap4:
        api_status_filter = st.selectbox(
            "🎯 ステータス絞り込み",
            ["（すべて表示）", "⏳ 未出荷（見込み・出荷待ち）のみ", "✅ 出荷完了（売上確定済）のみ", "🆕 本日受注分のみ"]
        )

    d_from_str = api_d_from.strftime("%Y-%m-%d")
    d_to_str = api_d_to.strftime("%Y-%m-%d")
    today_jst_str = now_d.strftime("%Y-%m-%d")

    cache_obj = _load_b2b_orders_disk_cache(ctx)
    cached_orders_list = list(cache_obj.get("orders_map", {}).values())
    last_up_str = cache_obj.get("updated_at", "未取得")
    api_msg = "OK"

    last_sync_ts = st.session_state.get("_last_b2b_auto_sync_ts", 0.0)

    with c_ap5:
        st.write("")
        if st.button("⚡ ドライブから最新を読込", type="primary", use_container_width=True):
            cache_obj = _load_b2b_orders_disk_cache(ctx, check_drive=True, force_drive=True)
            _load_b2b_overwrite_alerts(ctx, check_drive=True, force_drive=True)
            cached_orders_list = list(cache_obj.get("orders_map", {}).values())
            last_up_str = cache_obj.get("updated_at", "未取得")
            st.rerun()
    with c_ap6:
        st.write("")
        _is_cloud_b2b = _is_b2b_cloud_env(ctx.get("BASE_SHARE", ""))
        _use_deep_180 = bool(st.session_state.get("b2b_deep_180_chk", False))
        if _is_cloud_b2b:
            st.button(
                "🔄 API直接取得(会社PC専用)",
                disabled=True,
                use_container_width=True,
                help="クラウド版は海外サーバー経由のためスマレジAPI側で403拒否されます。左の「⚡ ドライブから最新を読込」をご利用ください。",
            )
            st.checkbox(
                "180日深掘り",
                value=False,
                key="b2b_deep_180_chk",
                disabled=True,
                help="会社PCのローカル版でのみ使用できます。",
            )
            st.caption("ℹ️ クラウド版は左の「⚡ ドライブから最新を読込」を使用")
        else:
            if st.button("🔄 API直接取得(ローカル用)", use_container_width=True):
                cached_orders_list, api_msg, last_up_str = fetch_b2b_orders_into_cache(
                    ctx, d_from_str, d_to_str, current_token, max_pages=50, silent=False,
                    commit_from_str=d_from_str, deep_180=_use_deep_180,
                )
            st.checkbox(
                "180日深掘り",
                value=False,
                key="b2b_deep_180_chk",
                help="通常は直近75日分を高速照合します。3〜6ヶ月前受注の当月出荷漏れまで確認したい時だけONにしてください（約10分）。",
            )

    col_cap_l, col_cap_r = st.columns([3.8, 1.2])
    with col_cap_l:
        st.caption(f"⚡ **省メモリ高速モード** ｜ 最終API取得(日本時間): **{last_up_str}** ／ キャッシュ件数: **{len(cached_orders_list):,} 件**（60秒ごとにドライブの最新を自動検知／上部の4カードや会社名クリックで詳細POP）")
    with col_cap_r:
        enable_auto_timer = st.toggle("⏱️ 放置時も5分自動更新", value=True, key="b2b_auto_timer_toggle")

    if enable_auto_timer and hasattr(st, "fragment"):
        st.session_state.setdefault("_last_b2b_auto_sync_ts", time.time())

        @st.fragment(run_every=300)
        def _b2b_background_poller():
            import gc
            prev_ts = st.session_state.get("_last_b2b_auto_sync_ts", 0.0)
            if (time.time() - prev_ts) >= 290:
                updated_now = _sync_b2b_cache_from_source(ctx, force_drive=False, min_check_interval=0)
                alerts_updated_now = _sync_b2b_alerts_from_source(ctx, force_drive=False, min_check_interval=0)
                st.session_state["_last_b2b_auto_sync_ts"] = time.time()
                gc.collect()
                if updated_now or alerts_updated_now:
                    try:
                        st.rerun(scope="app")
                    except TypeError:
                        st.rerun()
        _b2b_background_poller()

    b2b_overwrite_alerts = _load_b2b_overwrite_alerts(ctx, check_drive=True, force_drive=False)
    _render_b2b_overwrite_alerts_section(ctx, b2b_overwrite_alerts)

    raw_orders = cached_orders_list
    if api_msg != "OK":
        if "AUTH_EXPIRED" in api_msg:
            st.session_state["_b2b_needs_reauth"] = True
            st.warning("⚠️ アクセストークンの有効期限が切れているため最新データを取得できませんでした。上の「🔑 API接続ステータス」から再連携してください（以下は保存済みキャッシュを表示しています）。")
        elif "HTTP 403" in api_msg:
            st.warning("⚠️ スマレジAPI側からアクセス拒否（HTTP 403）されました。クラウド版（海外IP）からは直接取得できないため、会社PCで同期後に左の「⚡ ドライブから最新を読込」をご利用ください（以下は保存済みキャッシュを表示しています）。")
        else:
            st.warning(f"⚠️ 最新API同期の注意: {api_msg}")
        if not raw_orders:
            st.stop()

    _b2b_sig = f"{last_up_str}_{len(raw_orders)}"
    hdr_df, det_df = _build_b2b_tables_cached(
        _b2b_sig, d_from_str, d_to_str, date_basis_mode, len(cost_master_dict), len(df),
        _raw_orders=raw_orders, _cost_master_dict=cost_master_dict, _cust_to_staff_map=cached_cust_to_staff_map,
    )
    hdr_df = hdr_df.copy()
    det_df = det_df.copy()

    sm_kakuho_rows = extract_smaregi_kakuho_rows(
        raw_orders, style="standard", cust_to_staff_map=cached_cust_to_staff_map
    )
    sm_kakuho_df = pd.DataFrame(sm_kakuho_rows) if sm_kakuho_rows else pd.DataFrame()
    if not sm_kakuho_df.empty:
        sm_kakuho_df.insert(
            sm_kakuho_df.columns.get_loc("担当者") if "担当者" in sm_kakuho_df.columns else len(sm_kakuho_df.columns),
            "課区分",
            sm_kakuho_df["担当者"].map(lambda x: classify_kakuho_staff_dept(x) or "未分類"),
        )

    if hdr_df.empty:
        st.info("指定期間の通常受注データはありませんでした。")
        if not sm_kakuho_df.empty:
            st.markdown(f"##### 🔒 スマレジ在庫確保フォルダ（現在 {len(sm_kakuho_df):,} 明細 / 合計 {int(sm_kakuho_df['確保残数'].sum()):,} 個）")
            st.caption("※在庫確保フォルダの伝票は見込売上には含めず、ダッシュボード全画面の「在庫確保数」へ自動反映しています。")
            render_universal_table(sm_kakuho_df, max_h=380)
        _render_b2b_overwrite_history_expander(ctx, b2b_overwrite_alerts)
        st.stop()

    # ========================================================
    # ★ 4大サマリーカード集計 ＆ クリックで即座に開く詳細POP（モーダル）データ構築
    # ========================================================
    today_str = now_d.strftime("%Y-%m-%d")
    today_slash = now_d.strftime("%Y/%m/%d")
    _kpi_res = compute_b2b_kpi_and_alerts_pure(
        hdr_df, det_df, today_str, today_slash, logi_inv_map, yayoi_kakuho_map
    )
    unshipped_df = _kpi_res["unshipped_df"]
    shipped_df = _kpi_res["shipped_df"]
    today_df = _kpi_res["today_df"]
    unshipped_amt = _kpi_res["unshipped_amt"]
    unshipped_prof = _kpi_res["unshipped_prof"]
    unshipped_mgn = _kpi_res["unshipped_mgn"]
    shipped_amt = _kpi_res["shipped_amt"]
    shipped_prof = _kpi_res["shipped_prof"]
    shipped_margin = _kpi_res["shipped_margin"]
    today_amt = _kpi_res["today_amt"]
    today_prof = _kpi_res["today_prof"]
    today_mgn = _kpi_res["today_mgn"]
    today_cnt = _kpi_res["today_cnt"]
    low_margin_det_df = _kpi_res["low_margin_det_df"]
    unship_det_df = _kpi_res["unship_det_df"]
    stock_short_rows = _kpi_res["stock_short_rows"]
    stock_alert_cnt = _kpi_res["stock_alert_cnt"]
    low_mgn_cnt = _kpi_res["low_mgn_cnt"]
    total_alert_cnt = _kpi_res["total_alert_cnt"]

    # ステータス絞り込み反映（下のメイン表用）
    if api_status_filter.startswith("⏳"):
        hdr_df = hdr_df[hdr_df["区分"].str.contains("未出荷")].copy()
        det_df = det_df[det_df["区分"].str.contains("未出荷")].copy()
    elif api_status_filter.startswith("✅"):
        hdr_df = hdr_df[hdr_df["区分"].str.contains("出荷済")].copy()
        det_df = det_df[det_df["区分"].str.contains("出荷済")].copy()
    elif api_status_filter.startswith("🆕"):
        hdr_df = hdr_df[hdr_df["受注日時"].str.startswith(today_str)].copy()
        det_df = det_df[det_df["受注日時"].str.startswith(today_str)].copy()

    # 得意先選択（ドリルダウン）＆ 昇順・降順ソートバー
    s_bar1, s_bar2, s_bar3, s_bar4 = st.columns([2.2, 1.2, 1.1, 1.3])
    cust_summary_df = hdr_df.groupby("得意先名", as_index=False)["商品代金(税別)"].sum().sort_values("商品代金(税別)", ascending=False)
    cust_options = ["（すべての得意先を表示）"] + [f"{r['得意先名']} （¥{int(r['商品代金(税別)']):,}）" for _, r in cust_summary_df.iterrows()]
    with s_bar1:
        sel_cust_label = st.selectbox("🏢 得意先を選択して『売れた商品』を確認（売上順）", cust_options, index=0, key="b2b_drill_cust")
    with s_bar2:
        b2b_staff_opts = ["（すべて）"] + sorted([s for s in hdr_df["担当者"].unique().tolist() if s])
        _b2b_def_st = active_bookmark_staff if active_bookmark_staff in b2b_staff_opts else "（すべて）"
        if st.session_state.get("b2b_drill_staff") not in b2b_staff_opts:
            st.session_state["b2b_drill_staff"] = _b2b_def_st
        sel_b2b_staff = st.selectbox("👤 担当者で絞り込み", b2b_staff_opts, key="b2b_drill_staff")
    with s_bar3:
        sort_col_choice = st.selectbox("🔃 並び替え項目", ["受注日時", "出荷日", "受注ID", "商品代金(税別)", "粗利額", "粗利率", "点数合計"], index=0, key="b2b_sort_col")
    with s_bar4:
        sort_order_choice = st.radio("順序", ["⬇️ 降順(最新・高い順)", "⬆️ 昇順(古い・低い順)"], horizontal=True, index=0, key="b2b_sort_dir")

    if sel_b2b_staff != "（すべて）":
        hdr_df = hdr_df[hdr_df["担当者"] == sel_b2b_staff].copy()
        det_df = det_df[det_df["担当者"] == sel_b2b_staff].copy()

    selected_comp_name = ""
    if sel_cust_label != "（すべての得意先を表示）":
        selected_comp_name = sel_cust_label.split(" （¥")[0]
        hdr_df = hdr_df[hdr_df["得意先名"] == selected_comp_name].copy()
        det_df = det_df[det_df["得意先名"] == selected_comp_name].copy()

    is_asc = sort_order_choice.startswith("⬆️")
    sort_target_hdr = "粗利率_数値" if sort_col_choice == "粗利率" else sort_col_choice
    if sort_target_hdr in hdr_df.columns:
        hdr_df = hdr_df.sort_values(by=[sort_target_hdr, "受注ID"], ascending=[is_asc, is_asc]).reset_index(drop=True)

    sort_map_det = {"商品代金(税別)": "金額(税別)", "点数合計": "数量", "粗利率": "粗利率_数値"}
    sort_target_det = sort_map_det.get(sort_col_choice, sort_col_choice)
    if sort_target_det in det_df.columns:
        det_df = det_df.sort_values(by=[sort_target_det, "受注ID"], ascending=[is_asc, is_asc]).reset_index(drop=True)

    # 売れた商品ランキング集計
    prod_agg_df = build_b2b_prod_ranking_pure(det_df, is_asc=is_asc)

    if selected_comp_name and not prod_agg_df.empty:
        c_tot_amt = int(prod_agg_df["金額(税別)"].sum())
        c_tot_prof = int(prod_agg_df["粗利額"].sum())
        c_tot_mgn = (c_tot_prof / c_tot_amt * 100.0) if c_tot_amt > 0 else 0.0
        st.markdown(f"""
        <div style="background:#f8fafc; border-left:5px solid #2563eb; padding:10px 14px; border-radius:4px; margin:8px 0;">
            <b>🏢 【{selected_comp_name}】の注文商品内訳（全 {len(prod_agg_df)} 品目）</b> &nbsp;|&nbsp;
            合計金額(税別): <b>¥{c_tot_amt:,}</b> &nbsp;|&nbsp;
            合計粗利額: <b>¥{c_tot_prof:,}</b>（粗利率: <b>{c_tot_mgn:.1f}%</b>）
        </div>
        """, unsafe_allow_html=True)
        render_universal_table(prod_agg_df, max_h=340)

    import html

    import html

    def render_b2b_dashboard_and_table(hdr_df_in, det_df_in, max_h=540, table_limit=200):
        # 1) 伝票別の明細辞書
        order_details_map = {}
        for oid_val, grp in det_df_in.groupby("受注ID"):
            items = []
            for _, r in grp.iterrows():
                items.append({
                    "sku": str(r.get("商品コード", "")),
                    "name": str(r.get("商品名", "")),
                    "jan": str(r.get("JANコード", "")),
                    "qty": int(clean_num(r.get("数量", 0))),
                    "price": int(clean_num(r.get("単価(税別)", 0))),
                    "amt": int(clean_num(r.get("金額(税別)", 0))),
                    "cost": int(clean_num(r.get("原価合計", 0))),
                    "prof": int(clean_num(r.get("粗利額", 0))),
                    "mgn": str(r.get("粗利率", "-"))
                })
            order_details_map[str(oid_val)] = items

        # 2) 得意先別の期間内商品集計辞書
        comp_summary_map = {}
        for comp_val, grp in det_df_in.groupby("得意先名"):
            p_agg = grp.groupby(["商品コード", "商品名", "JANコード"], as_index=False).agg(
                cnt=("受注ID", "nunique"),
                qty=("数量", "sum"),
                amt=("金額(税別)", "sum"),
                cost=("原価合計", "sum"),
                prof=("粗利額", "sum")
            ).sort_values("amt", ascending=False)
            c_items = []
            for _, r in p_agg.iterrows():
                a_v = int(r["amt"])
                p_v = int(r["prof"])
                m_str = f"{(p_v / a_v * 100):.1f}%" if a_v > 0 else "-"
                c_items.append({
                    "sku": str(r["商品コード"]),
                    "name": str(r["商品名"]),
                    "jan": str(r["JANコード"]),
                    "cnt": int(r["cnt"]),
                    "qty": int(r["qty"]),
                    "amt": a_v,
                    "cost": int(r["cost"]),
                    "prof": p_v,
                    "mgn": m_str
                })
            comp_summary_map[str(comp_val)] = c_items

        # 3) 上部4カードのPOP用データ作成
        # ① 本日受注POPデータ
        today_orders_js = []
        for _, r in today_df.sort_values("受注ID", ascending=False).iterrows():
            today_orders_js.append({
                "oid": str(r["受注ID"]), "dt": str(r["受注日時"]), "status": str(r["受注ステータス"]),
                "comp": str(r["得意先名"]), "items": str(r["注文商品内訳(抜粋)"]),
                "qty": int(r["点数合計"]), "amt": int(r["商品代金(税別)"]),
                "prof": int(r["粗利額"]), "mgn": str(r["粗利率"]), "staff": str(r["担当者"])
            })

        ## ② 未出荷受注残POPデータ（未出荷伝票リスト ＆ 出荷予定商品集計＋在庫照合）
        unship_orders_js = []
        for _, r in unshipped_df.sort_values(["出荷予定日", "受注ID"], ascending=[False, False]).iterrows():
            unship_orders_js.append({
                "oid": str(r["受注ID"]), "ord_dt": str(r["受注日時"]), "hasso_dt": str(r["出荷予定日"] or "未定"),
                "status": str(r["受注ステータス"]), "comp": str(r["得意先名"]),
                "items": str(r["注文商品内訳(抜粋)"]), "qty": int(r["点数合計"]),
                "amt": int(r["商品代金(税別)"]), "prof": int(r["粗利額"]),
                "mgn": str(r["粗利率"]), "staff": str(r["担当者"])
            })

        # ③ 出荷済・日別集計POPデータ
        daily_ship_js = []
        if not shipped_df.empty:
            d_agg = shipped_df.groupby("出荷日", as_index=False).agg(
                cnt=("受注ID", "count"),
                amt=("商品代金(税別)", "sum"),
                cost=("原価合計", "sum"),
                adj=("調整額", "sum"),
                prof=("粗利額", "sum")
            ).sort_values("出荷日", ascending=True)
            for _, r in d_agg.iterrows():
                a_v = int(r["amt"])
                p_v = int(r["prof"])
                daily_ship_js.append({
                    "date": str(r["出荷日"]),
                    "cnt": int(r["cnt"]),
                    "avg": int(round(a_v / max(1, int(r["cnt"])))),
                    "amt": a_v,
                    "cost": int(r["cost"]),
                    "adj": int(r["adj"]),
                    "prof": p_v,
                    "mgn": f"{(p_v / a_v * 100):.1f}%" if a_v > 0 else "-"
                })

        # ④ 要確認アラートPOPデータ
        low_mgn_js = []
        for _, r in low_margin_det_df.head(150).iterrows():
            low_mgn_js.append({
                "oid": str(r["受注ID"]), "dt": str(r["受注日時"]), "badge": str(r["区分"]),
                "comp": str(r["得意先名"]), "sku": str(r["商品コード"]), "name": str(r["商品名"]),
                "qty": int(r["数量"]), "price": int(r["単価(税別)"]), "amt": int(r["金額(税別)"]),
                "cost": int(r["原価合計"]), "prof": int(r["粗利額"]), "mgn": str(r["粗利率"]),
                "staff": str(r["担当者"])
            })

        disp_cols = [c for c in hdr_df_in.columns if c not in ["粗利率_数値", "調整額"]]
        num_cols = {"点数合計", "商品代金(税別)", "原価合計", "粗利額", "粗利率"}

        ths = "".join([
            f"<th class='{'num' if c in num_cols else ''}'>{html.escape(str(c))}</th>"
            for c in disp_cols
        ])

        trs_list = []
        hdr_meta_map = {}
        for row_idx, (_, r) in enumerate(hdr_df_in.iterrows()):
            oid_str = str(r.get("受注ID", ""))
            comp_str = str(r.get("得意先名", ""))
            hdr_meta_map[oid_str] = {
                "oid": oid_str,
                "comp": comp_str,
                "status": str(r.get("受注ステータス", "")),
                "badge": str(r.get("区分", "")),
                "ord_dt": str(r.get("受注日時", "")),
                "hasso_dt": str(r.get("出荷予定日", "")),
                "commit_dt": str(r.get("出荷日", "")),
                "staff": str(r.get("担当者", "")),
                "qty": int(clean_num(r.get("点数合計", 0))),
                "amt": int(clean_num(r.get("商品代金(税別)", 0))),
                "cost": int(clean_num(r.get("原価合計", 0))),
                "prof": int(clean_num(r.get("粗利額", 0))),
                "mgn": str(r.get("粗利率", "-"))
            }
            if table_limit != "全件" and row_idx >= int(table_limit):
                continue
            tds = []
            for c in disp_cols:
                val = r[c]
                if c in ["商品代金(税別)", "原価合計", "粗利額", "点数合計"]:
                    txt = f"{int(clean_num(val)):,}"
                    tds.append(f"<td class='num'>{txt}</td>")
                elif c == "粗利率":
                    tds.append(f"<td class='num'><b>{html.escape(str(val))}</b></td>")
                elif c in ["得意先名", "注文商品内訳(抜粋)"]:
                    safe_oid = html.escape(oid_str, quote=True)
                    tds.append(
                        f"<td><a href='javascript:void(0);' class='pop-link' onclick='openOrderModal(\"{safe_oid}\", \"\")'>"
                        f"🔍 {html.escape(str(val))}</a></td>"
                    )
                else:
                    tds.append(f"<td>{html.escape(str(val))}</td>")
            trs_list.append("<tr>" + "".join(tds) + "</tr>")

        payload_json = json.dumps({
            "headers": hdr_meta_map,
            "details": order_details_map,
            "comp_summary": comp_summary_map,
            "today_orders": today_orders_js,
            "unship_orders": unship_orders_js,
            "unship_skus": stock_short_rows,
            "daily_ship": daily_ship_js,
            "low_mgn": low_mgn_js
        }, ensure_ascii=False)

        html_code = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="utf-8">
        <style>
            body {{ font-family: "Meiryo UI", "Hiragino Sans", sans-serif; margin: 0; padding: 0; color: #0f172a; }}
            .top-cards {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin-bottom: 12px; }}
            .s-card {{
                border: 1px solid #cbd5e1; border-radius: 7px; padding: 10px 12px; cursor: pointer;
                transition: transform 0.12s ease, box-shadow 0.12s ease; position: relative;
            }}
            .s-card:hover {{ transform: translateY(-2px); box-shadow: 0 6px 14px rgba(0,0,0,0.12); }}
            .s-card .click-hint {{
                position: absolute; top: 8px; right: 10px; font-size: 11px; font-weight: 700;
                padding: 2px 6px; border-radius: 4px; background: rgba(255,255,255,0.85);
            }}
            .tbl-wrap {{ max-height: {max_h}px; overflow: auto; border: 1px solid #cbd5e1; border-radius: 6px; }}
            table.main-tbl {{ border-collapse: separate; border-spacing: 0; width: 100%; font-size: 12.5px; }}
            table.main-tbl th {{
                position: sticky; top: 0; z-index: 10; background: #e2e8f0; color: #0f172a;
                font-weight: 700; padding: 8px 10px; border-bottom: 2px solid #94a3b8;
                border-right: 1px solid #cbd5e1; text-align: left; white-space: nowrap;
            }}
            table.main-tbl td {{
                padding: 7px 10px; border-bottom: 1px solid #e2e8f0; border-right: 1px solid #f1f5f9;
                white-space: nowrap; background: #ffffff;
            }}
            table.main-tbl tr:nth-child(even) td {{ background: #f8fafc; }}
            table.main-tbl tr:hover td {{ background: #eff6ff; }}
            .num {{ text-align: right !important; font-variant-numeric: tabular-nums; }}
            .pop-link {{
                color: #1d4ed8; font-weight: 700; text-decoration: none; cursor: pointer;
                display: inline-block; padding: 2px 4px; border-radius: 4px;
            }}
            .pop-link:hover {{ background: #dbeafe; text-decoration: underline; }}
            .modal-backdrop {{
                display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%;
                background: rgba(15, 23, 42, 0.55); z-index: 9999; align-items: center; justify-content: center;
            }}
            .modal-card {{
                background: #ffffff; width: 95%; max-width: 1120px; max-height: 90vh;
                border-radius: 10px; box-shadow: 0 20px 30px rgba(0,0,0,0.28);
                display: flex; flex-direction: column; overflow: hidden;
            }}
            .modal-hdr {{
                display: flex; justify-content: space-between; align-items: center;
                padding: 13px 20px; border-bottom: 1px solid #e2e8f0; background: #f8fafc;
            }}
            .modal-title {{ font-size: 16.5px; font-weight: 800; color: #0f172a; }}
            .close-btn {{
                font-size: 22px; font-weight: bold; color: #64748b; cursor: pointer;
                border: none; background: none; line-height: 1; padding: 2px 8px;
            }}
            .close-btn:hover {{ color: #0f172a; }}
            .modal-body {{ padding: 15px 20px; overflow-y: auto; }}
            .kpi-grid {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 10px; margin-bottom: 14px; }}
            .kpi-box {{ border: 1px solid #cbd5e1; border-radius: 7px; padding: 10px 12px; background: #fff; }}
            .kpi-lbl {{ font-size: 11.5px; color: #475569; font-weight: 600; }}
            .kpi-val {{ font-size: 19px; font-weight: 800; margin-top: 3px; }}
            .kpi-sub {{ font-size: 11px; color: #64748b; margin-top: 3px; }}
            .sec-title {{ font-size: 13.5px; font-weight: 800; margin: 12px 0 6px 0; color: #1e293b; }}
            table.sub-tbl {{ width: 100%; border-collapse: collapse; font-size: 12.2px; margin-bottom: 12px; }}
            table.sub-tbl th {{ background: #f1f5f9; padding: 7px 9px; border: 1px solid #cbd5e1; text-align: left; position: sticky; top: 0; }}
            table.sub-tbl td {{ padding: 6px 9px; border: 1px solid #e2e8f0; }}
        </style>
        </head>
        <body>
            <div class="top-cards">
                <div class="s-card" style="border-top:4px solid #dc2626; background:#fef2f2;" onclick="openCardModal('today')">
                    <span class="click-hint" style="color:#dc2626;">🔍 クリックで内訳POP</span>
                    <div style="font-size:12px; color:#991b1b; font-weight:700;">🆕 本日受注速報（{now_d.strftime('%m/%d')}）</div>
                    <div style="font-size:21px; font-weight:800; color:#dc2626; margin-top:3px;">¥{today_amt:,}</div>
                    <div style="font-size:11px; color:#7f1d1d; margin-top:3px;">本日伝票: <b>{today_cnt:,} 件</b> ｜ 粗利: <b>¥{today_prof:,}</b> ({today_mgn:.1f}%)</div>
                </div>
                <div class="s-card" style="border-top:4px solid #ea580c; background:#fff7ed;" onclick="openCardModal('unshipped')">
                    <span class="click-hint" style="color:#ea580c;">🔍 クリックで内訳POP</span>
                    <div style="font-size:12px; color:#9a3412; font-weight:700;">⏳ B2B 未出荷受注残（見込み売上）</div>
                    <div style="font-size:21px; font-weight:800; color:#ea580c; margin-top:3px;">¥{unshipped_amt:,}</div>
                    <div style="font-size:11px; color:#7c2d12; margin-top:3px;">未出荷伝票: <b>{len(unshipped_df):,} 件</b> ｜ 見込粗利: <b>¥{unshipped_prof:,}</b> ({unshipped_mgn:.1f}%)</div>
                </div>
                <div class="s-card" style="border-top:4px solid #2563eb; background:#eff6ff;" onclick="openCardModal('shipped')">
                    <span class="click-hint" style="color:#1d4ed8;">🔍 日別売上POP</span>
                    <div style="font-size:12px; color:#1e40af; font-weight:700;">✅ B2B 期間内出荷済（税別）｜<b>{len(shipped_df):,} 件</b></div>
                    <div style="font-size:21px; font-weight:800; color:#1d4ed8; margin-top:3px;">¥{shipped_amt:,}</div>
                    <div style="font-size:11px; color:#1e3a8a; margin-top:3px;">粗利額: <b>¥{shipped_prof:,}</b>（粗利率: <b>{shipped_margin:.1f}%</b>）</div>
                </div>
                <div class="s-card" style="border-top:4px solid #7c3aed; background:#f5f3ff;" onclick="openCardModal('alerts')">
                    <span class="click-hint" style="color:#6d28d9;">🔍 クリックで確認POP</span>
                    <div style="font-size:12px; color:#5b21b6; font-weight:700;">🚨 要確認：低粗利・在庫引当チェック</div>
                    <div style="font-size:21px; font-weight:800; color:{'#dc2626' if total_alert_cnt > 0 else '#15803d'}; margin-top:3px;">{total_alert_cnt:,} 件 <span style="font-size:13px; font-weight:600;">の要注意明細</span></div>
                    <div style="font-size:11px; color:#4c1d95; margin-top:3px;">粗利30%未満: <b>{low_mgn_cnt:,} 行</b> ｜ 未出荷在庫不足: <b>{stock_alert_cnt:,} 品目</b></div>
                </div>
            </div>

            <div class="tbl-wrap">
                <table class="main-tbl">
                    <thead><tr>{ths}</tr></thead>
                    <tbody>{"".join(trs_list)}</tbody>
                </table>
            </div>

            <div id="orderModal" class="modal-backdrop" onclick="if(event.target===this)closeOrderModal()">
                <div class="modal-card">
                    <div class="modal-hdr">
                        <div class="modal-title" id="mTitle">🏢 注文詳細</div>
                        <button class="close-btn" onclick="closeOrderModal()">×</button>
                    </div>
                    <div class="modal-body" id="mBody"></div>
                </div>
            </div>

            <script>
            const DATA = {payload_json};
            let LAST_CARD_TYPE = "";
            function fmtNum(n) {{ return Number(n || 0).toLocaleString(); }}

            function openCardModal(cardType) {{
                LAST_CARD_TYPE = cardType;
                const titleEl = document.getElementById("mTitle");
                const bodyEl = document.getElementById("mBody");

                if (cardType === 'unshipped') {{
                    titleEl.innerHTML = `⏳ B2B 未出荷受注残（見込み売上）内訳一覧（全 ${{DATA.unship_orders.length}} 伝票 ／ ¥${{fmtNum({unshipped_amt})}}）`;
                    let ordRows = DATA.unship_orders.map(o => `
                        <tr>
                            <td><b>${{o.hasso_dt}}</b></td>
                            <td>${{o.ord_dt}}</td>
                            <td>${{o.oid}}</td>
                            <td><span style="background:#ffedd5; color:#9a3412; padding:2px 6px; border-radius:4px; font-weight:700;">${{o.status}}</span></td>
                            <td><a href="javascript:void(0);" class="pop-link" onclick="openOrderModal('${{o.oid}}', 'unshipped')">🔍 ${{o.comp}}</a></td>
                            <td>${{o.items}}</td>
                            <td class="num">${{fmtNum(o.qty)}}</td>
                            <td class="num"><b>¥${{fmtNum(o.amt)}}</b></td>
                            <td class="num" style="color:#15803d; font-weight:700;">¥${{fmtNum(o.prof)}}</td>
                            <td class="num">${{o.mgn}}</td>
                            <td>${{o.staff}}</td>
                        </tr>
                    `).join("");

                    let skuRows = DATA.unship_skus.map(s => `
                        <tr style="${{s.is_alert ? 'background:#fef2f2;' : ''}}">
                            <td><b>${{s.sku}}</b></td>
                            <td>${{s.name}}</td>
                            <td class="num">${{fmtNum(s.cnt)}}件</td>
                            <td class="num"><b style="color:#ea580c; font-size:13.5px;">${{fmtNum(s.req_qty)}} 個</b></td>
                            <td class="num">¥${{fmtNum(s.amt)}}</td>
                            <td class="num">${{fmtNum(s.good_qty)}}</td>
                            <td class="num">${{fmtNum(s.yayoi_res)}}</td>
                            <td class="num"><b>${{fmtNum(s.free_qty)}}</b></td>
                            <td class="num" style="color:${{s.after_qty < 0 ? '#dc2626' : '#15803d'}}; font-weight:800;">
                                ${{s.after_qty < 0 ? '🚨 ' + fmtNum(s.after_qty) + ' (不足)' : '✅ +' + fmtNum(s.after_qty)}}
                            </td>
                        </tr>
                    `).join("");

                    bodyEl.innerHTML = `
                        <div class="sec-title">📋 ① 未出荷の受注伝票一覧（得意先名をクリックするとその伝票の明細へ移動します）</div>
                        <table class="sub-tbl">
                            <thead>
                                <tr>
                                    <th>出荷予定日</th><th>受注日時</th><th>受注ID</th><th>ステータス</th>
                                    <th>得意先名(クリックで詳細)</th><th>注文商品内訳</th><th class="num">点数</th>
                                    <th class="num">商品代金(税別)</th><th class="num">粗利額</th><th class="num">粗利率</th><th>担当</th>
                                </tr>
                            </thead>
                            <tbody>${{ordRows || '<tr><td colspan="11">未出荷の伝票はありません</td></tr>'}}</tbody>
                        </table>

                        <div class="sec-title">📦 ② 未出荷商品のピッキング合計数 ＆ ロジザード有効フリー在庫照合（全 ${{DATA.unship_skus.length}} 品目）</div>
                        <table class="sub-tbl">
                            <thead>
                                <tr>
                                    <th>商品コード</th><th>商品名</th><th class="num">伝票数</th>
                                    <th class="num">未出荷 必要数</th><th class="num">見込金額(税別)</th>
                                    <th class="num">ロジ良品在庫</th><th class="num">弥生確保数</th>
                                    <th class="num">現在フリー在庫</th><th class="num">出荷後 残フリー在庫</th>
                                </tr>
                            </thead>
                            <tbody>${{skuRows || '<tr><td colspan="9">データなし</td></tr>'}}</tbody>
                        </table>
                    `;
                }} else if (cardType === 'shipped') {{
                    titleEl.innerHTML = `✅ B2B 期間内出荷済・出荷日別 売上集計表（スマレジ『期間別売上』突合用）`;
                    let dRows = DATA.daily_ship.map(d => `
                        <tr>
                            <td><b>${{d.date}}</b></td>
                            <td class="num"><b>${{fmtNum(d.cnt)}} 件</b></td>
                            <td class="num">¥${{fmtNum(d.avg)}}</td>
                            <td class="num"><b style="color:#1d4ed8;">¥${{fmtNum(d.amt)}}</b></td>
                            <td class="num">¥${{fmtNum(d.cost)}}</td>
                            <td class="num" style="color:${{d.adj < 0 ? '#dc2626' : '#475569'}};">¥${{fmtNum(d.adj)}}</td>
                            <td class="num" style="color:#15803d; font-weight:700;">¥${{fmtNum(d.prof)}}</td>
                            <td class="num"><b>${{d.mgn}}</b></td>
                        </tr>
                    `).join("");
                    bodyEl.innerHTML = `
                        <div class="sec-title">📅 出荷日（commit_date）別の件数・商品代金合計（税別）・原価・調整額・粗利合計</div>
                        <table class="sub-tbl">
                            <thead>
                                <tr>
                                    <th>出荷日</th><th class="num">受注件数</th><th class="num">受注額平均(税別)</th>
                                    <th class="num">商品代金合計(税別)</th><th class="num">原価合計(税別)</th>
                                    <th class="num">調整額</th><th class="num">粗利合計</th><th class="num">粗利率</th>
                                </tr>
                            </thead>
                            <tbody>${{dRows}}</tbody>
                        </table>
                    `;
                }} else if (cardType === 'today') {{
                    titleEl.innerHTML = `🆕 本日受注速報（{now_d.strftime('%Y/%m/%d')}）注文伝票一覧（全 ${{DATA.today_orders.length}} 件）`;
                    let tRows = DATA.today_orders.map(o => `
                        <tr>
                            <td>${{o.dt}}</td><td>${{o.oid}}</td><td>${{o.status}}</td>
                            <td><a href="javascript:void(0);" class="pop-link" onclick="openOrderModal('${{o.oid}}', 'today')">🔍 ${{o.comp}}</a></td>
                            <td>${{o.items}}</td><td class="num">${{fmtNum(o.qty)}}</td>
                            <td class="num"><b>¥${{fmtNum(o.amt)}}</b></td>
                            <td class="num" style="color:#15803d; font-weight:700;">¥${{fmtNum(o.prof)}}</td>
                            <td class="num">${{o.mgn}}</td><td>${{o.staff}}</td>
                        </tr>
                    `).join("");
                    bodyEl.innerHTML = `
                        <table class="sub-tbl">
                            <thead>
                                <tr>
                                    <th>受注日時</th><th>受注ID</th><th>ステータス</th><th>得意先名(クリックで詳細)</th>
                                    <th>注文商品内訳</th><th class="num">点数</th><th class="num">商品代金(税別)</th>
                                    <th class="num">粗利額</th><th class="num">粗利率</th><th>担当</th>
                                </tr>
                            </thead>
                            <tbody>${{tRows || '<tr><td colspan="10">本日の受注はまだありません</td></tr>'}}</tbody>
                        </table>
                    `;
                }} else if (cardType === 'alerts') {{
                    titleEl.innerHTML = `🚨 要確認アラート詳細（粗利率30%未満・原価割れ明細 ＆ 未出荷商品の在庫不足リスト）`;
                    let lRows = DATA.low_mgn.map(x => `
                        <tr style="${{x.prof <= 0 ? 'background:#fef2f2;' : ''}}">
                            <td>${{x.dt}}</td><td>${{x.badge}}</td>
                            <td><a href="javascript:void(0);" class="pop-link" onclick="openOrderModal('${{x.oid}}', 'alerts')">🔍 ${{x.comp}}</a></td>
                            <td><b>${{x.sku}}</b></td><td>${{x.name}}</td>
                            <td class="num">${{fmtNum(x.qty)}}</td>
                            <td class="num"><b>¥${{fmtNum(x.price)}}</b></td>
                            <td class="num">¥${{fmtNum(x.amt)}}</td>
                            <td class="num">¥${{fmtNum(x.cost)}}</td>
                            <td class="num" style="color:#dc2626; font-weight:700;">¥${{fmtNum(x.prof)}}</td>
                            <td class="num"><b style="color:#dc2626;">${{x.mgn}}</b></td>
                            <td>${{x.staff}}</td>
                        </tr>
                    `).join("");

                    let alertSkus = DATA.unship_skus.filter(s => s.is_alert).map(s => `
                        <tr style="background:#fef2f2;">
                            <td><b>${{s.sku}}</b></td><td>${{s.name}}</td>
                            <td class="num">${{fmtNum(s.cnt)}}件</td>
                            <td class="num"><b style="color:#dc2626;">${{fmtNum(s.req_qty)}} 個</b></td>
                            <td class="num">${{fmtNum(s.good_qty)}}</td>
                            <td class="num">${{fmtNum(s.yayoi_res)}}</td>
                            <td class="num"><b>${{fmtNum(s.free_qty)}}</b></td>
                            <td class="num" style="color:#dc2626; font-weight:800;">🚨 ${{fmtNum(s.after_qty)}} 個</td>
                        </tr>
                    `).join("");

                    bodyEl.innerHTML = `
                        <div class="sec-title">⚠️ ① 粗利率30%未満・原価割れの注文明細（単価設定ミスや特価品の確認用：全 ${{DATA.low_mgn.length}} 行）</div>
                        <table class="sub-tbl">
                            <thead>
                                <tr>
                                    <th>受注日時</th><th>区分</th><th>得意先名(クリックで伝票詳細)</th>
                                    <th>商品コード</th><th>商品名</th><th class="num">数量</th><th class="num">販売単価</th>
                                    <th class="num">金額(税別)</th><th class="num">原価合計</th><th class="num">粗利額</th>
                                    <th class="num">粗利率</th><th>担当</th>
                                </tr>
                            </thead>
                            <tbody>${{lRows || '<tr><td colspan="12">粗利率30%未満の明細はありません</td></tr>'}}</tbody>
                        </table>

                        <div class="sec-title">🚨 ② 未出荷の商品で「ロジザード有効フリー在庫」が不足する要注意商品（全 ${{DATA.unship_skus.filter(s=>s.is_alert).length}} 品目）</div>
                        <table class="sub-tbl">
                            <thead>
                                <tr>
                                    <th>商品コード</th><th>商品名</th><th class="num">未出荷伝票数</th>
                                    <th class="num">未出荷 必要数</th><th class="num">ロジ良品在庫</th>
                                    <th class="num">弥生確保数</th><th class="num">現在フリー在庫</th><th class="num">出荷後 過不足</th>
                                </tr>
                            </thead>
                            <tbody>${{alertSkus || '<tr><td colspan="8">現在、在庫不足になる未出荷商品はありません</td></tr>'}}</tbody>
                        </table>
                    `;
                }}
                document.getElementById("orderModal").style.display = "flex";
            }}

            function openOrderModal(oid, fromCard) {{
                const h = DATA.headers[String(oid)];
                if (!h) return;
                const items = DATA.details[String(oid)] || [];
                const compItems = DATA.comp_summary[h.comp] || [];
                const backTarget = (fromCard !== undefined && fromCard !== "") ? fromCard : LAST_CARD_TYPE;

                let backBtnHtml = "";
                if (backTarget) {{
                    backBtnHtml = `<button onclick="openCardModal('${{backTarget}}')" style="margin-right:10px; padding:4px 10px; background:#e2e8f0; border:1px solid #94a3b8; border-radius:5px; font-size:12.5px; font-weight:700; cursor:pointer; color:#0f172a;">⬅️ 一覧POPへ戻る</button>`;
                }}

                document.getElementById("mTitle").innerHTML =
                    `${{backBtnHtml}}🏢 【${{h.comp}}】 注文商品・粗利ステータス詳細 <span style="font-size:13px; font-weight:600; color:#2563eb; margin-left:8px;">${{h.badge}}（受注ID: ${{h.oid}}）</span>`;

                let rowsHtml = items.map(it => `
                    <tr>
                        <td><b>${{it.sku}}</b></td>
                        <td>${{it.name}}</td>
                        <td>${{it.jan}}</td>
                        <td class="num"><b>${{fmtNum(it.qty)}}</b></td>
                        <td class="num">¥${{fmtNum(it.price)}}</td>
                        <td class="num"><b>¥${{fmtNum(it.amt)}}</b></td>
                        <td class="num">¥${{fmtNum(it.cost)}}</td>
                        <td class="num" style="color:#15803d; font-weight:700;">¥${{fmtNum(it.prof)}}</td>
                        <td class="num"><b>${{it.mgn}}</b></td>
                    </tr>
                `).join("");

                let compRowsHtml = compItems.map(it => `
                    <tr>
                        <td><b>${{it.sku}}</b></td>
                        <td>${{it.name}}</td>
                        <td>${{it.jan}}</td>
                        <td class="num">${{fmtNum(it.cnt)}}回</td>
                        <td class="num"><b>${{fmtNum(it.qty)}}</b></td>
                        <td class="num"><b>¥${{fmtNum(it.amt)}}</b></td>
                        <td class="num">¥${{fmtNum(it.cost)}}</td>
                        <td class="num" style="color:#15803d; font-weight:700;">¥${{fmtNum(it.prof)}}</td>
                        <td class="num"><b>${{it.mgn}}</b></td>
                    </tr>
                `).join("");

                document.getElementById("mBody").innerHTML = `
                    <div class="kpi-grid">
                        <div class="kpi-box" style="border-top:4px solid #2563eb;">
                            <div class="kpi-lbl">💰 今回伝票 商品代金(税別)</div>
                            <div class="kpi-val" style="color:#1d4ed8;">¥${{fmtNum(h.amt)}}</div>
                            <div class="kpi-sub">受注日時: ${{h.ord_dt || '-'}} | 担当: ${{h.staff || '-'}}</div>
                        </div>
                        <div class="kpi-box" style="border-top:4px solid #64748b;">
                            <div class="kpi-lbl">📦 注文点数 / 出荷日程</div>
                            <div class="kpi-val">${{fmtNum(h.qty)}} 個（${{items.length}} 品目）</div>
                            <div class="kpi-sub">出荷予定: ${{h.hasso_dt || '-'}} | 出荷日: ${{h.commit_dt || '-'}}</div>
                        </div>
                        <div class="kpi-box" style="border-top:4px solid #dc2626;">
                            <div class="kpi-lbl">🏭 原価合計(税別)</div>
                            <div class="kpi-val" style="color:#b91c1c;">¥${{fmtNum(h.cost)}}</div>
                            <div class="kpi-sub">ステータス: ${{h.status}}</div>
                        </div>
                        <div class="kpi-box" style="border-top:4px solid #16a34a;">
                            <div class="kpi-lbl">✨ 粗利額 ＆ 粗利率</div>
                            <div class="kpi-val" style="color:#15803d;">¥${{fmtNum(h.prof)}}（${{h.mgn}}）</div>
                            <div class="kpi-sub">受注ID: ${{h.oid}}</div>
                        </div>
                    </div>

                    <div class="sec-title">🛒 ① この伝票（受注ID: ${{h.oid}}）の注文商品内訳</div>
                    <table class="sub-tbl">
                        <thead>
                            <tr>
                                <th>商品コード</th><th>商品名</th><th>JANコード</th>
                                <th class="num">数量</th><th class="num">単価(税別)</th>
                                <th class="num">金額(税別)</th><th class="num">原価合計</th>
                                <th class="num">粗利額</th><th class="num">粗利率</th>
                            </tr>
                        </thead>
                        <tbody>${{rowsHtml}}</tbody>
                    </table>

                    <div class="sec-title">🏆 ② 【${{h.comp}}】の期間内・全注文商品ランキング（全 ${{compItems.length}} 品目）</div>
                    <table class="sub-tbl">
                        <thead>
                            <tr>
                                <th>商品コード</th><th>商品名</th><th>JANコード</th>
                                <th class="num">注文回数</th><th class="num">合計数量</th>
                                <th class="num">合計金額(税別)</th><th class="num">原価合計</th>
                                <th class="num">粗利額</th><th class="num">粗利率</th>
                            </tr>
                        </thead>
                        <tbody>${{compRowsHtml}}</tbody>
                    </table>
                `;
                document.getElementById("orderModal").style.display = "flex";
            }}

            function closeOrderModal() {{
                LAST_CARD_TYPE = "";
                document.getElementById("orderModal").style.display = "none";
            }}
            </script>
        </body>
        </html>
        """
        components.html(html_code, height=max_h + 135, scrolling=False)

    _tab_labels_b2b = [
        f"📋 ① 受注伝票一覧（{len(hdr_df):,} 件｜上部の4カードや会社名クリックでPOP表示）",
        f"🏆 ② 売れた商品ランキング（{len(prod_agg_df):,} 品目）",
        f"📦 ③ 商品明細・リアルタイム注文一覧（{len(det_df):,} 行）",
        f"🔒 ④ 在庫確保フォルダ一覧（{len(sm_kakuho_df):,} 行｜見込売上外）",
    ]
    tab_b2b_1, tab_b2b_2, tab_b2b_3, tab_b2b_4 = st.tabs(_tab_labels_b2b)

    with tab_b2b_1:
        c_lim1, c_lim2 = st.columns([3.8, 1.2])
        with c_lim1:
            st.caption("💡 上の **4つのサマリーカード（本日受注／未出荷受注残／期間内出荷済／要確認アラート）** や表の **「🔍 得意先名」** をクリックすると、待ち時間ゼロで詳細POPが開きます！")
        with c_lim2:
            b2b_disp_lim = st.selectbox("表の表示件数（省メモリ）", [200, 500, "全件"], index=0, key="b2b_tbl_lim_sel", label_visibility="collapsed")
        render_b2b_dashboard_and_table(hdr_df, det_df, max_h=520, table_limit=b2b_disp_lim)

    with tab_b2b_2:
        render_universal_table(prod_agg_df.head(300), max_h=520)

    with tab_b2b_3:
        render_universal_table(det_df.drop(columns=["粗利率_数値"], errors="ignore").head(500), max_h=520)

    with tab_b2b_4:
        if not sm_kakuho_df.empty:
            _k_d1_qty = int(sm_kakuho_df.loc[sm_kakuho_df["課区分"] == "1課", "確保残数"].sum()) if "課区分" in sm_kakuho_df.columns else 0
            _k_d2_qty = int(sm_kakuho_df.loc[sm_kakuho_df["課区分"] == "2課", "確保残数"].sum()) if "課区分" in sm_kakuho_df.columns else 0
            _k_oth_qty = int(sm_kakuho_df.loc[~sm_kakuho_df["課区分"].isin(["1課", "2課"]), "確保残数"].sum()) if "課区分" in sm_kakuho_df.columns else 0
            _k_dept_txt = f"（**1課：{ _k_d1_qty:,}個** ／ **2課：{ _k_d2_qty:,}個**" + (f" ／ 未分類：{_k_oth_qty:,}個）" if _k_oth_qty > 0 else "）")
            st.info(
                f"🔒 スマレジの「在庫確保」フォルダに入っている有効伝票です（全 **{len(sm_kakuho_df):,} 明細** ／ 合計 **{int(sm_kakuho_df['確保残数'].sum()):,} 個** {_k_dept_txt}）。"
                f" 通常の見込み売上・未出荷受注残からは除外し、在庫チャット・在庫アラート・発注検討表の確保数へ自動合算しています。"
            )
            _k_dept_sel = st.radio(
                "課区分で絞り込み",
                ["すべて", "1課のみ", "2課のみ", "未分類のみ"],
                horizontal=True,
                key="b2b_kakuho_dept_filter",
            )
            _sm_k_disp = sm_kakuho_df
            if _k_dept_sel == "1課のみ":
                _sm_k_disp = sm_kakuho_df[sm_kakuho_df["課区分"] == "1課"]
            elif _k_dept_sel == "2課のみ":
                _sm_k_disp = sm_kakuho_df[sm_kakuho_df["課区分"] == "2課"]
            elif _k_dept_sel == "未分類のみ":
                _sm_k_disp = sm_kakuho_df[~sm_kakuho_df["課区分"].isin(["1課", "2課"])]
            render_universal_table(_sm_k_disp, max_h=500)
        else:
            st.info("現在、スマレジの「在庫確保」フォルダに入っている有効伝票はありません。")
    _render_b2b_overwrite_history_expander(ctx, b2b_overwrite_alerts)
    st.stop()