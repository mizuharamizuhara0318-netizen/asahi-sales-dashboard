import os
import io
import gc
import hmac
import hashlib
import math
import numbers
import shutil
import threading
import time
import json
import glob
import re
import unicodedata
import base64
import warnings
from datetime import datetime, timedelta
from concurrent.futures import ThreadPoolExecutor
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore")
_init_mob_qp = False
_init_view_qp = ""
try:
    _raw_m_init = st.query_params.get("mobile", "")
    _raw_m_str = _raw_m_init[0] if isinstance(_raw_m_init, list) else str(_raw_m_init or "")
    _init_mob_qp = _raw_m_str.strip().lower() in ("1", "true", "yes", "on")
    _raw_v_init = st.query_params.get("view", "")
    _init_view_qp = (_raw_v_init[0] if isinstance(_raw_v_init, list) else str(_raw_v_init or "")).strip().lower()
except Exception:
    _init_mob_qp = False
    _init_view_qp = ""
if _init_mob_qp:
    st.session_state["_mobile_mode_locked"] = True
    if "mobile_opt_toggle" not in st.session_state:
        st.session_state["mobile_opt_toggle"] = True
if _init_view_qp in ("stock", "在庫", "在庫チャット"):
    st.session_state["_mobile_init_stock_view"] = True
_sidebar_collapsed_init = _init_mob_qp or bool(st.session_state.get("_mobile_mode_locked", False))
st.set_page_config(
    page_title="売上管理＆営業分析表",
    page_icon="📦",
    layout="wide",
    initial_sidebar_state="collapsed" if _sidebar_collapsed_init else "expanded",
)

st.markdown("""
<style>
    /* Phase 1 色ルール統一：削除・危険操作ボタンは primaryColor(青) と分離して必ず赤で表示 */
    :root {
        --asahi-action: #2563eb;
        --asahi-sales: #1e3a8a;
        --asahi-danger: #dc2626;
        --asahi-profit: #15803d;
        --asahi-warn: #c2410c;
    }
    div[data-testid="stElementContainer"]:has(.asahi-danger-btn-marker) + div[data-testid="stElementContainer"] button,
    div.element-container:has(.asahi-danger-btn-marker) + div.element-container button {
        background-color: #dc2626 !important;
        border-color: #b91c1c !important;
        color: #ffffff !important;
        font-weight: 800 !important;
    }
    div[data-testid="stElementContainer"]:has(.asahi-danger-btn-marker) + div[data-testid="stElementContainer"] button:hover,
    div.element-container:has(.asahi-danger-btn-marker) + div.element-container button:hover {
        background-color: #b91c1c !important;
        border-color: #991b1b !important;
    }
    /* 非表示マーカーのラッパー枠自体を完全非表示（高さ0・余白0）にして、横並び先頭ボタンの高さズレを全画面で解消 */
    div[data-testid="stElementContainer"]:has(.mob-keep-row-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div[data-testid="stElementContainer"]:has(.mob-ratio-row-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div[data-testid="stElementContainer"]:has(.mob-util-row-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div[data-testid="stElementContainer"]:has(.ana-align-bottom-row):not(:has(button)):not(:has(input)):not(:has(select)),
    div[data-testid="stElementContainer"]:has(.asahi-danger-btn-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div.element-container:has(.mob-keep-row-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div.element-container:has(.mob-ratio-row-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div.element-container:has(.mob-util-row-marker):not(:has(button)):not(:has(input)):not(:has(select)),
    div.element-container:has(.ana-align-bottom-row):not(:has(button)):not(:has(input)):not(:has(select)),
    div.element-container:has(.asahi-danger-btn-marker):not(:has(button)):not(:has(input)):not(:has(select)) {
        display: none !important;
        height: 0 !important;
        min-height: 0 !important;
        margin: 0 !important;
        padding: 0 !important;
    }
    .main-header { background-color: #1e3a8a; color: white; padding: 8px 15px; font-size: 19px; font-weight: bold; border-radius: 4px; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }
    .total-card { background-color: #f0f4f8; padding: 10px 14px; border-radius: 7px; border-left: 5px solid #2a75d3; margin-bottom: 8px; font-size: 14.5px; line-height: 1.5; color: #0f172a; }
    .side-panel-header { background: linear-gradient(135deg, #1e3a8a, #2563eb); color: white; padding: 8px 14px; border-radius: 6px; font-size: 15px; font-weight: bold; margin-bottom: 8px; }
    .est-card { border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff; margin-bottom: 16px; overflow: hidden; }
    .est-header { background-color: #f8fafc; padding: 10px 14px; border-bottom: 1px solid #cbd5e1; display: flex; justify-content: space-between; align-items: center; }
    .badge-green { background-color: #16a34a; color: white; padding: 2px 6px; border-radius: 3px; font-size: 11px; font-weight: bold; }
    /* Phase 2: 同期鮮度アラートバー */
    .health-bar { display: flex; flex-wrap: wrap; gap: 5px; align-items: center; margin-bottom: 4px; padding: 4px 8px; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px; font-size: 11.5px; }
    .h-pill { display: inline-flex; align-items: center; gap: 4px; padding: 2px 8px; border-radius: 999px; font-weight: 600; white-space: nowrap; }
    .h-ok { background: #ecfdf5; color: #065f46; border: 1px solid #a7f3d0; }
    .h-info { background: #eff6ff; color: #1e40af; border: 1px solid #bfdbfe; }
    .h-warn { background: #fffbeb; color: #92400e; border: 1px solid #fde68a; }
    .h-err { background: #fef2f2; color: #991b1b; border: 1px solid #fecaca; font-weight: 700; }
    /* Phase 1 UI第2・3弾：商談モード緑帯 ＆ PCコンパクトヘッダー */
    .client-safe-banner {
        background: linear-gradient(90deg, #065f46, #15803d);
        color: #ffffff;
        border-radius: 8px;
        padding: 6px 12px;
        margin: 0 0 6px 0;
        font-size: 12.5px;
        font-weight: 800;
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 6px;
        box-shadow: 0 1px 4px rgba(6, 95, 70, 0.22);
    }
    .pc-hdr-title-line {
        font-size: 13px;
        color: #334155;
        line-height: 1.35;
        padding-top: 6px;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
    }
    /* Phase 2: サイドバーのカテゴリメニュー調整 */
    .sb-cat-title { font-size: 12px; font-weight: 800; color: #475569; margin: 10px 0 4px 2px; padding-bottom: 2px; border-bottom: 1px solid #e2e8f0; letter-spacing: 0.3px; }
    .sb-quick-title { font-size: 12.5px; font-weight: 900; color: #1d4ed8; margin: 6px 0 6px 2px; letter-spacing: 0.2px; }
    section[data-testid="stSidebar"] div.stButton > button { justify-content: flex-start; text-align: left; padding: 6px 10px; font-size: 13px; min-height: 34px; margin-bottom: 3px; font-weight: 600; }
    section[data-testid="stSidebar"] div[data-testid="stExpander"] { border: 1px solid #cbd5e1; border-radius: 8px; margin-bottom: 6px; background: #ffffff; }
    section[data-testid="stSidebar"] div[data-testid="stExpander"] summary { padding: 6px 10px !important; font-size: 12.5px !important; font-weight: 800 !important; color: #1e293b !important; }
    .active-mode-banner { background: #eff6ff; border: 1px solid #bfdbfe; border-left: 5px solid #2563eb; border-radius: 6px; padding: 7px 12px; font-size: 14px; font-weight: 700; color: #1e3a8a; }
    /* サイドバー収納中：左上の展開ボタンを青い「☰ 全メニュー」ピルへ強化（見失い防止） */
    [data-testid="stSidebarCollapsedControl"] button,
    [data-testid="collapsedControl"] button,
    button[data-testid="stExpandSidebarButton"],
    [data-testid="stExpandSidebarButton"] button {
        background: #2563eb !important;
        color: #ffffff !important;
        border: 1.5px solid #1d4ed8 !important;
        border-radius: 999px !important;
        padding: 4px 12px 4px 10px !important;
        width: auto !important;
        min-height: 34px !important;
        box-shadow: 0 2px 8px rgba(37, 99, 235, 0.35) !important;
        display: inline-flex !important;
        align-items: center !important;
        gap: 4px !important;
    }
    [data-testid="stSidebarCollapsedControl"] button svg,
    [data-testid="collapsedControl"] button svg,
    button[data-testid="stExpandSidebarButton"] svg,
    [data-testid="stExpandSidebarButton"] button svg {
        color: #ffffff !important;
        fill: #ffffff !important;
    }
    [data-testid="stSidebarCollapsedControl"] button::after,
    [data-testid="collapsedControl"] button::after,
    button[data-testid="stExpandSidebarButton"]::after,
    [data-testid="stExpandSidebarButton"] button::after {
        content: "☰ 全メニュー";
        font-size: 12.5px;
        font-weight: 800;
        color: #ffffff;
        white-space: nowrap;
        margin-left: 2px;
    }
    /* PC常設トップクイックバー ＆ メニュー開閉ボタン */
    @keyframes asahiMenuPulse {
        0% { box-shadow: 0 0 0 0 rgba(37, 99, 235, 0.45); }
        70% { box-shadow: 0 0 0 8px rgba(37, 99, 235, 0); }
        100% { box-shadow: 0 0 0 0 rgba(37, 99, 235, 0); }
    }
    .asahi-pc-menu-btn {
        width: 100%;
        height: 38px !important;
        min-height: 38px !important;
        margin: 0 !important;
        padding: 0 10px;
        box-sizing: border-box !important;
        border-radius: 8px;
        border: 1.5px solid #1d4ed8;
        background: #2563eb;
        color: #ffffff;
        font-size: 13px;
        font-weight: 800;
        cursor: pointer;
        display: flex;
        align-items: center;
        justify-content: center;
        gap: 5px;
        white-space: nowrap;
        line-height: 1 !important;
        transition: background 0.15s ease, transform 0.1s ease;
    }
    .asahi-pc-menu-btn:hover { background: #1d4ed8; }
    .asahi-pc-menu-btn.is-closed { animation: asahiMenuPulse 2.4s infinite; }
    .asahi-pc-menu-btn.is-open {
        background: #f1f5f9;
        color: #1e293b;
        border-color: #cbd5e1;
        animation: none;
    }
    .asahi-pc-menu-btn.is-open:hover { background: #e2e8f0; }
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) {
        background: #f8fafc;
        border: 1px solid #cbd5e1;
        border-radius: 10px;
        padding: 6px 8px;
        margin-bottom: 6px;
        align-items: center !important;
        gap: 6px !important;
    }
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) [data-testid="stVerticalBlock"],
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) [data-testid="stElementContainer"],
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) [data-testid="stMarkdownContainer"],
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) [data-testid="stMarkdownContainer"] p,
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) div.stButton {
        margin: 0 !important;
        padding: 0 !important;
        gap: 0 !important;
        line-height: 1 !important;
    }
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) div.stButton > button {
        height: 38px !important;
        min-height: 38px !important;
        margin: 0 !important;
        box-sizing: border-box !important;
    }
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker).asahi-qn-hidden {
        display: none !important;
    }
    div[data-testid="stHorizontalBlock"]:has(.ana-align-bottom-row) {
        align-items: flex-end !important;
    }
    div[data-testid="stHorizontalBlock"]:has(.ana-align-bottom-row) div[data-testid="stCheckbox"] {
        padding-bottom: 6px;
    }
    div[data-testid="stHorizontalBlock"]:has(.pc-quick-nav-marker) div.stButton > button {
        min-height: 38px !important;
        padding: 4px 8px !important;
        font-size: 12.5px !important;
        font-weight: 800 !important;
        white-space: nowrap !important;
    }
    /* Amazon広告 ROAS変動NEWSパネル */
    .ad-news-wrap { border: 1px solid #cbd5e1; border-radius: 8px; background: #ffffff; margin: 8px 0 12px 0; overflow: hidden; box-shadow: 0 1px 3px rgba(15,23,42,0.06); }
    .ad-news-hdr { background: linear-gradient(90deg, #0f172a, #1e3a8a); color: #ffffff; padding: 8px 14px; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; font-size: 13px; }
    .ad-news-badge { background: #ef4444; color: #ffffff; padding: 2px 7px; border-radius: 4px; font-size: 11px; font-weight: 800; letter-spacing: 0.5px; margin-right: 6px; }
    .ad-news-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; padding: 10px 12px; background: #f8fafc; }
    .ad-news-col-bad { background: #fff5f5; border: 1px solid #fecaca; border-top: 3px solid #dc2626; border-radius: 6px; padding: 8px 10px; }
    .ad-news-col-good { background: #f0fdf4; border: 1px solid #bbf7d0; border-top: 3px solid #16a34a; border-radius: 6px; padding: 8px 10px; }
    .ad-news-col-title { font-size: 13px; font-weight: 800; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: center; }
    .ad-news-item { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 5px; padding: 6px 9px; margin-bottom: 6px; font-size: 12px; line-height: 1.45; }
    .ad-news-item:last-child { margin-bottom: 0; }
    .ad-tag { display: inline-block; padding: 1px 6px; border-radius: 3px; font-size: 11px; font-weight: 700; margin-right: 4px; }
    .ad-tag-bad { background: #fee2e2; color: #991b1b; }
    .ad-tag-warn { background: #fef3c7; color: #92400e; }
    .ad-tag-good { background: #dcfce7; color: #166534; }
    .ad-tag-ch { background: #e2e8f0; color: #334155; }
    @media (max-width: 768px) { .ad-news-grid { grid-template-columns: 1fr; } }
    .ad-advice-wrap { border: 1px solid #bfdbfe; border-left: 5px solid #2563eb; border-radius: 7px; background: #f8fafc; padding: 10px 14px; margin: 0 0 12px 0; font-size: 12.5px; line-height: 1.55; color: #1e293b; }
    .ad-advice-title { font-size: 13px; font-weight: 800; color: #1e3a8a; margin-bottom: 5px; display: flex; justify-content: space-between; align-items: center; }
    .ad-advice-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
    .ad-advice-card { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 5px; padding: 7px 10px; }
    @media (max-width: 768px) { .ad-advice-grid { grid-template-columns: 1fr; } }
    /* 🏛️ 営業会議統合ダッシュボード専用スタイル */
    .mtg-kpi-grid { display: grid; grid-template-columns: repeat(5, 1fr); gap: 9px; margin: 6px 0 10px 0; }
    .mtg-kpi-card { background: #ffffff; border: 1px solid #cbd5e1; border-top: 4px solid #2563eb; border-radius: 8px; padding: 10px 13px; box-shadow: 0 1px 3px rgba(15,23,42,0.06); }
    .mtg-kpi-lbl { font-size: 13px; font-weight: 800; color: #334155; margin-bottom: 3px; }
    .mtg-kpi-val { font-size: 22px; font-weight: 900; color: #0f172a; font-variant-numeric: tabular-nums; line-height: 1.2; }
    .mtg-kpi-sub { font-size: 13.5px; font-weight: 700; color: #1e293b; margin-top: 5px; line-height: 1.4; font-variant-numeric: tabular-nums; }
    .mtg-proj-hdr { background: linear-gradient(90deg, #0f172a, #1e3a8a); color: #ffffff; padding: 7px 14px; border-radius: 6px; margin-bottom: 8px; display: flex; justify-content: space-between; align-items: center; }
    .mtg-topic-hdr-bad { background: #fef2f2; border: 1px solid #fecaca; border-left: 5px solid #dc2626; border-radius: 6px; padding: 6px 11px; font-weight: 800; color: #991b1b; margin-bottom: 6px; font-size: 13.5px; }
    .mtg-topic-hdr-good { background: #f0fdf4; border: 1px solid #bbf7d0; border-left: 5px solid #16a34a; border-radius: 6px; padding: 6px 11px; font-weight: 800; color: #166534; margin-bottom: 6px; font-size: 13.5px; }
    .mtg-topic-hdr-info { background: #eff6ff; border: 1px solid #bfdbfe; border-left: 5px solid #2563eb; border-radius: 6px; padding: 6px 11px; font-weight: 800; color: #1e40af; margin-bottom: 6px; font-size: 13.5px; }
    .mtg-topic-hdr-warn { background: #fffbeb; border: 1px solid #fde68a; border-left: 5px solid #d97706; border-radius: 6px; padding: 6px 11px; font-weight: 800; color: #92400e; margin-bottom: 6px; font-size: 13.5px; }
    @media (max-width: 1100px) { .mtg-kpi-grid { grid-template-columns: repeat(2, 1fr); } }
    @media (max-width: 768px) {
        .main-header { font-size: 16px; padding: 6px 10px; }
        .total-card { font-size: 12px; padding: 8px 10px; }
        .health-bar { font-size: 11px; padding: 5px 7px; }
        .mtg-kpi-grid { grid-template-columns: 1fr; }
    }

</style>
""", unsafe_allow_html=True)

LOCAL_MEETING_MODE = os.environ.get("ASAHI_LOCAL_MEETING_MODE", "").strip().lower() in ("1", "true", "yes")

# ========================================================
# ★ 🔐 2ロール認証ゲート（管理人：自動同期ON ／ スタッフ：自動同期OFF・手動更新）
# ========================================================
_AUTH_PW_SALT = "asahi-dash-auth-v1:"
_BUILT_IN_ADMIN_PW_HASH = "eab531f6a183336eff2a84c5fa7445a635d2d05cdde2e32fd11c8b03a8e09434"
_BUILT_IN_STAFF_PW_HASH = "18e0889dd7a931081d87a5ac2fe28c5c3097c7220e62a0123e07516dcc71ac4c"

def _hash_auth_pw(raw_pw):
    return hashlib.sha256((_AUTH_PW_SALT + str(raw_pw or "")).encode("utf-8")).hexdigest()

def _get_auth_credentials():
    def _pick(secret_key, env_key, default_val=""):
        try:
            v = str(st.secrets.get(secret_key, "") or "").strip()
            if v:
                return v
        except Exception:
            pass
        ev = os.environ.get(env_key, "").strip()
        if ev:
            return ev
        return default_val

    admin_id = _pick("admin_id", "ASAHI_ADMIN_ID", "admin")
    admin_pw = _pick("admin_password", "ASAHI_ADMIN_PASSWORD", "")
    staff_id = _pick("staff_id", "ASAHI_STAFF_ID", "staff")
    staff_pw = _pick("staff_password", "ASAHI_STAFF_PASSWORD", "")
    return {
        "admin_id": admin_id,
        "admin_pw_hash": _hash_auth_pw(admin_pw) if admin_pw else _BUILT_IN_ADMIN_PW_HASH,
        "staff_id": staff_id,
        "staff_pw_hash": _hash_auth_pw(staff_pw) if staff_pw else _BUILT_IN_STAFF_PW_HASH,
        "using_defaults": False,
    }

def _verify_login_credentials(selected_role_or_id, input_pw, creds):
    uid = str(selected_role_or_id or "").strip().lower()
    upw = str(input_pw or "").strip()
    if not uid or not upw:
        return None
    in_hash = _hash_auth_pw(upw)
    is_admin_sel = (uid in (str(creds["admin_id"]).strip().lower(), "admin", "管理人")) or ("管理人" in uid)
    is_staff_sel = (uid in (str(creds["staff_id"]).strip().lower(), "staff", "スタッフ")) or ("スタッフ" in uid)
    if is_admin_sel and hmac.compare_digest(in_hash, str(creds["admin_pw_hash"])):
        return "admin"
    if is_staff_sel and hmac.compare_digest(in_hash, str(creds["staff_pw_hash"])):
        return "staff"
    return None

_AUTH_COOKIE_NAME = "asahi_dash_session_v2"
_LEGACY_AUTH_COOKIE_NAME = "asahi_dash_auth_v1"
_AUTH_SESSION_MAX_SEC = 12 * 3600  # 復元・スリープ対策の安全上限（最大12時間 or 翌朝4時JST）

def _auth_signing_key(creds):
    return f"{creds['admin_pw_hash']}:{creds['staff_pw_hash']}:asahi-session-v2".encode("utf-8")

def _calc_session_expiry_ts(now_epoch=None, max_sec=_AUTH_SESSION_MAX_SEC):
    """最大12時間、または翌朝4:00(JST)の早い方を安全上限にする"""
    now_t = int(time.time()) if now_epoch is None else int(now_epoch)
    cap_12h = now_t + int(max_sec)
    jst_now = datetime.utcfromtimestamp(now_t) + timedelta(hours=9)
    next_4am_jst = jst_now.replace(hour=4, minute=0, second=0, microsecond=0)
    if jst_now >= next_4am_jst:
        next_4am_jst = next_4am_jst + timedelta(days=1)
    delta_4am = int((next_4am_jst - jst_now).total_seconds())
    return min(cap_12h, now_t + max(60, delta_4am))

def _make_auth_token(role, creds, exp_ts=None):
    exp_val = _calc_session_expiry_ts() if exp_ts is None else int(exp_ts)
    payload = f"{role}.{exp_val}"
    sig = hmac.new(_auth_signing_key(creds), payload.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{payload}.{sig}", exp_val

def _verify_auth_token(token_str, creds):
    s = str(token_str or "").strip()
    if not s or s.count(".") != 2:
        return None, 0
    role, exp_s, sig = s.split(".", 2)
    if role not in ("admin", "staff") or not exp_s.isdigit():
        return None, 0
    exp_val = int(exp_s)
    if exp_val <= int(time.time()):
        return None, 0
    expected = hmac.new(_auth_signing_key(creds), f"{role}.{exp_s}".encode("utf-8"), hashlib.sha256).hexdigest()
    if hmac.compare_digest(sig, expected):
        return role, exp_val
    return None, 0

def _read_auth_cookie_safe():
    try:
        ctx = getattr(st, "context", None)
        cookies = getattr(ctx, "cookies", None) if ctx is not None else None
        if cookies is not None:
            return str(cookies.get(_AUTH_COOKIE_NAME, "") or "")
    except Exception:
        pass
    return ""

_AUTH_BRIDGE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_auth_session_bridge_v2")
os.makedirs(_AUTH_BRIDGE_DIR, exist_ok=True)
_AUTH_BRIDGE_HTML = os.path.join(_AUTH_BRIDGE_DIR, "index.html")
_AUTH_BRIDGE_CONTENT = r"""<!DOCTYPE html>
<html>
<head><meta charset="utf-8"></head>
<body style="margin:0;padding:0;overflow:hidden;background:transparent;">
<script>
function sendMsg(type, data) {
  window.parent.postMessage(Object.assign({ isStreamlitMessage: true, type: type }, data), "*");
}
function sendValue(v) { sendMsg("streamlit:setComponentValue", { value: v }); }
function readCookie(name) {
  try {
    var parts = (document.cookie || "").split(";");
    for (var i = 0; i < parts.length; i++) {
      var kv = parts[i].trim();
      if (kv.indexOf(name + "=") === 0) return kv.substring(name.length + 1);
    }
  } catch (e) {}
  return "";
}
function setSessionCookie(name, val) {
  try {
    var isHttps = (window.location.protocol === "https:");
    if (isHttps) {
      document.cookie = name + "=" + val + "; path=/; SameSite=None; Secure";
      document.cookie = name + "=" + val + "; path=/; SameSite=Lax; Secure";
    } else {
      document.cookie = name + "=" + val + "; path=/; SameSite=Lax";
    }
  } catch (e) {}
}
function clearCookie(name) {
  try {
    var isHttps = (window.location.protocol === "https:");
    var exp = "; path=/; expires=Thu, 01 Jan 1970 00:00:00 GMT; max-age=0";
    if (isHttps) {
      document.cookie = name + "=" + exp + "; SameSite=None; Secure";
      document.cookie = name + "=" + exp + "; SameSite=Lax; Secure";
    } else {
      document.cookie = name + "=" + exp + "; SameSite=Lax";
    }
  } catch (e) {}
}

var lastSavedTok = "";
var sentRead = false;

window.addEventListener("message", function(event) {
  if (!event.data || event.data.type !== "streamlit:render") return;
  var args = event.data.args || {};
  var action = args.action || "noop";
  var name = args.name || "asahi_dash_session_v2";
  var legacy = args.legacy || "asahi_dash_auth_v1";
  var token = args.token || "";

  if (action === "set" && token) {
    if (lastSavedTok !== token) {
      lastSavedTok = token;
      try { window.sessionStorage.setItem(name, token); } catch (e) {}
      try { window.sessionStorage.removeItem(legacy); } catch (e) {}
      clearCookie(legacy);
      setSessionCookie(name, token);
    }
  } else if (action === "clear") {
    lastSavedTok = "";
    try { window.sessionStorage.removeItem(name); } catch (e) {}
    try { window.sessionStorage.removeItem(legacy); } catch (e) {}
    clearCookie(name);
    clearCookie(legacy);
  } else if (action === "read" && !sentRead) {
    sentRead = true;
    var found = "";
    try { found = window.sessionStorage.getItem(name) || ""; } catch (e) {}
    if (!found) found = readCookie(name);
    // トークンが空でも checked:true を即時返却し、更新時のログイン画面チラつきを完全防止する
    sendValue({ token: found || "", checked: true, ts: Date.now() });
  }
  sendMsg("streamlit:setFrameHeight", { height: 0 });
});

sendMsg("streamlit:componentReady", { apiVersion: 1 });
sendMsg("streamlit:setFrameHeight", { height: 0 });
</script>
</body>
</html>"""
try:
    _need_w_ab = True
    if os.path.exists(_AUTH_BRIDGE_HTML):
        with open(_AUTH_BRIDGE_HTML, "r", encoding="utf-8") as _fab_r:
            if _fab_r.read() == _AUTH_BRIDGE_CONTENT:
                _need_w_ab = False
    if _need_w_ab:
        with open(_AUTH_BRIDGE_HTML, "w", encoding="utf-8") as _fab_w:
            _fab_w.write(_AUTH_BRIDGE_CONTENT)
except Exception:
    pass
_auth_session_bridge_func = components.declare_component("auth_session_bridge_v2", path=_AUTH_BRIDGE_DIR)

_AUTH_CREDS = _get_auth_credentials()
_AUTH_USING_DEFAULT_PW = bool(_AUTH_CREDS["using_defaults"])

if LOCAL_MEETING_MODE:
    st.session_state["auth_role"] = "staff"
else:
    # 開きっぱなし＋PCスリープで翌朝を迎えた場合も確実に期限切れログアウトさせる
    if st.session_state.get("auth_role") in ("admin", "staff"):
        _cur_exp = int(st.session_state.get("_auth_exp_ts", 0) or 0)
        if _cur_exp > 0 and _cur_exp <= int(time.time()):
            st.session_state.pop("auth_role", None)
            st.session_state.pop("_auth_exp_ts", None)
            st.session_state.pop("_auth_session_tok", None)
            st.session_state["_pending_clear_auth_cookie"] = True

    # ① まずセッションCookie（st.context.cookies）から即復元（リラン不要・最速）
    if (
        st.session_state.get("auth_role") not in ("admin", "staff")
        and not st.session_state.get("_logged_out_explicitly", False)
    ):
        _raw_ck_tok = _read_auth_cookie_safe()
        _cookie_role, _cookie_exp = _verify_auth_token(_raw_ck_tok, _AUTH_CREDS)
        if _cookie_role in ("admin", "staff"):
            st.session_state["auth_role"] = _cookie_role
            st.session_state["_auth_exp_ts"] = _cookie_exp
            st.session_state["_auth_session_tok"] = _raw_ck_tok

    if st.session_state.get("auth_role") not in ("admin", "staff"):
        # ② Cookieが読めない環境（Streamlit Cloudのiframe等）でも同一オリジンのsessionStorageから自動復元
        if st.session_state.pop("_pending_clear_auth_cookie", False):
            _auth_session_bridge_func(
                action="clear",
                name=_AUTH_COOKIE_NAME,
                legacy=_LEGACY_AUTH_COOKIE_NAME,
                key="auth_bridge_gate_v2",
                default=None,
            )
        elif not st.session_state.get("_logged_out_explicitly", False):
            _br_res = _auth_session_bridge_func(
                action="read",
                name=_AUTH_COOKIE_NAME,
                legacy=_LEGACY_AUTH_COOKIE_NAME,
                key="auth_bridge_gate_v2",
                default=None,
            )
            if isinstance(_br_res, dict) and _br_res.get("checked"):
                if _br_res.get("token") and _br_res.get("ts") != st.session_state.get("_auth_bridge_last_ts"):
                    st.session_state["_auth_bridge_last_ts"] = _br_res.get("ts")
                    _br_role, _br_exp = _verify_auth_token(_br_res.get("token"), _AUTH_CREDS)
                    if _br_role in ("admin", "staff"):
                        st.session_state["auth_role"] = _br_role
                        st.session_state["_auth_exp_ts"] = _br_exp
                        st.session_state["_auth_session_tok"] = str(_br_res.get("token"))
                        st.rerun()
            else:
                # 更新直後の約0.1秒間はログイン画面を描画せずセッション確認中のみ表示（チラつき防止）
                st.markdown(
                    "<style>section[data-testid='stSidebar'], div[data-testid='collapsedControl'] { display: none !important; }</style>"
                    "<div style='text-align:center; padding:90px 0; color:#64748b; font-size:13px;'>🔄 セッションを確認しています...</div>",
                    unsafe_allow_html=True,
                )
                st.stop()

        st.markdown(
            """
            <style>
                section[data-testid="stSidebar"] { display: none !important; }
                div[data-testid="collapsedControl"] { display: none !important; }
                .login-card-hdr {
                    background: linear-gradient(135deg, #1e3a8a, #2563eb);
                    color: #ffffff; padding: 18px 22px; border-radius: 10px 10px 0 0;
                    text-align: center; margin-top: 24px;
                }
                .login-card-body {
                    background: #ffffff; border: 1px solid #cbd5e1; border-top: none;
                    border-radius: 0 0 10px 10px; padding: 18px 22px 14px 22px;
                    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.08);
                }
                .login-role-note {
                    background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px;
                    padding: 10px 12px; font-size: 12px; color: #334155; line-height: 1.6; margin-top: 10px;
                }
            </style>
            """,
            unsafe_allow_html=True,
        )
        _, _lc_mid, _ = st.columns([1.15, 1.5, 1.15])
        with _lc_mid:
            st.markdown(
                "<div class='login-card-hdr'>"
                "<div style='font-size:21px; font-weight:800;'>🔐 売上管理＆営業分析表</div>"
                "<div style='font-size:12.5px; color:#dbeafe; margin-top:4px;'>社内専用ダッシュボード ログイン</div>"
                "</div>",
                unsafe_allow_html=True,
            )
            with st.form("asahi_login_form", clear_on_submit=False):
                _in_role = st.selectbox(
                    "ログイン種別を選択",
                    ["👤 スタッフ（高速・手動同期）", "🔑 管理人（自動同期ON・データ管理）"],
                    index=0,
                    key="login_role_dropdown",
                )
                _in_upw = st.text_input("パスワード", type="password", placeholder="パスワードを入力")
                _login_sub = st.form_submit_button("🔓 ログイン", type="primary", use_container_width=True)
                if _login_sub:
                    _matched_role = _verify_login_credentials(_in_role, _in_upw, _AUTH_CREDS)
                    if _matched_role in ("admin", "staff"):
                        _new_tok, _new_exp = _make_auth_token(_matched_role, _AUTH_CREDS)
                        st.session_state["auth_role"] = _matched_role
                        st.session_state["_auth_exp_ts"] = _new_exp
                        st.session_state["_auth_session_tok"] = _new_tok
                        st.session_state.pop("_logged_out_explicitly", None)
                        st.rerun()
                    else:
                        st.error("❌ 選択した種別のパスワードが正しくありません。")
            st.markdown(
                "<div class='login-role-note'>"
                "<b>👤 スタッフログイン：</b>自動同期OFFでサクサク動作（必要な時だけ手動更新）<br>"
                "<b>🔑 管理人ログイン：</b>裏処理でGoogleドライブ自動差分同期・データ管理対応<br>"
                "<span style='color:#475569;'><b>🔒 自動ログアウト：</b>タブ・ブラウザ・PCを閉じると自動ログアウトされます"
                "（作業中の画面更新では切れません／スリープ対策で最大12時間・翌朝4時にも自動リセット）。</span>"
                "</div>",
                unsafe_allow_html=True,
            )
        st.stop()

    # ログイン中は同一オリジンブリッジへセッション情報を確実に保存（更新時に維持・タブ/PC終了で消滅）
    if st.session_state.get("_auth_session_tok"):
        _auth_session_bridge_func(
            action="set",
            token=st.session_state["_auth_session_tok"],
            name=_AUTH_COOKIE_NAME,
            legacy=_LEGACY_AUTH_COOKIE_NAME,
            key="auth_bridge_save_v2",
            default=None,
        )

AUTH_ROLE = st.session_state.get("auth_role", "staff")
IS_ADMIN_ROLE = (AUTH_ROLE == "admin") and (not LOCAL_MEETING_MODE)
IS_STAFF_ROLE = not IS_ADMIN_ROLE

_early_qp_v = st.query_params.get("view", "")
_early_qp_v = _early_qp_v[0] if isinstance(_early_qp_v, list) else str(_early_qp_v or "")
_early_active_v = st.session_state.get("active_view_mode") or _early_qp_v or (
    '🏛️ 営業会議ダッシュボード（統合版）' if LOCAL_MEETING_MODE else ""
)
_is_mtg_proj_clean = bool(
    st.session_state.get("mtg_clean_proj_mode", False)
    and _early_active_v == '🏛️ 営業会議ダッシュボード（統合版）'
)
if _is_mtg_proj_clean:
    st.markdown("<style>.block-container { padding-top: 1.0rem !important; }</style>", unsafe_allow_html=True)
else:
    if LOCAL_MEETING_MODE:
        _hdr_badge = " <span style='font-size:12px; background:#15803d; padding:3px 9px; border-radius:999px;'>⚡ ローカル会議モード（同期OFF）</span>"
    elif IS_ADMIN_ROLE:
        _hdr_badge = " <span style='font-size:12px; background:#b45309; padding:3px 9px; border-radius:999px;'>🔑 管理人モード（自動同期ON）</span>"
    else:
        _hdr_badge = " <span style='font-size:12px; background:#15803d; padding:3px 9px; border-radius:999px;'>👤 スタッフモード（手動同期・高速）</span>"
    st.markdown(f'<div class="main-header"><span>売上管理＆営業分析表</span>{_hdr_badge}</div>', unsafe_allow_html=True)

BASE_SHARE = os.environ.get("ASAHI_DATA_DIR", "").strip() or r"G:\マイドライブ\売上ダッシュボード"
OTHER_DATA_DIR = os.path.join(BASE_SHARE, "その他データ")
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
GDRIVE_SYNC_DIR = os.path.join(BASE_DIR, "_gdrive_sync_cache")
os.makedirs(GDRIVE_SYNC_DIR, exist_ok=True)
AMZ_DAILY_STORE_DIR = os.path.join(BASE_DIR, "amazon_daily_csvs")
os.makedirs(AMZ_DAILY_STORE_DIR, exist_ok=True)
AMZ_DAILY_SYNC_DIR = os.path.join(GDRIVE_SYNC_DIR, "amazon_daily")
os.makedirs(AMZ_DAILY_SYNC_DIR, exist_ok=True)
AMZ_SHIP_CACHE_DIR = os.path.join(GDRIVE_SYNC_DIR, "amazon_shipments")
os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
RAKUTEN_CACHE_DIR = os.path.join(GDRIVE_SYNC_DIR, "rakuten_data")
os.makedirs(RAKUTEN_CACHE_DIR, exist_ok=True)

CACHE_FILE = os.path.join(BASE_DIR, "sales_cache.parquet")
SAVED_QUOTES_FILE = os.path.join(BASE_SHARE, "saved_estimates.json")
LOCAL_QUOTES_FILE = os.path.join(BASE_DIR, "saved_estimates.json")
SAVED_MEETING_FILE = os.path.join(BASE_SHARE, "saved_meeting_sheet.json")
LOCAL_MEETING_FILE = os.path.join(BASE_DIR, "saved_meeting_sheet.json")

from core.chat_datagen import (
    build_customer_master_entries,
)
from core.inventory_calc import (
    extract_smaregi_kakuho_rows,
    format_smaregi_dept_breakdown_text,
    parse_logizard_dataframe_into_map,
    resolve_valid_incoming_qty,
    split_kakuho_breakdown_for_sku,
)
from core.normalizers import (
    STAFF_MAP,
    DEFAULT_STAFF_TARGETS,
    ORDER_CSV_COLUMNS,
    LOTMEMBER_CSV_COLUMNS,
    ALLOWED_EXACT_RANKS,
    clean_cust_name,
    _exclude_smilekids_cust,
    clean_num,
    clean_code_str,
    convert_staff_name,
    normalize_target_staff_name,
    clean_product_name,
    _is_amazon_ad_csv_name,
    _is_rakuten_item_csv_name,
    _now_jst_safe,
    _infer_fiscal_year_for_month,
)
from core.sales_calc import (
    _parse_ym_from_filename_or_override,
    _parse_raw_df_to_standard,
    finalize_sales_df,
    _dedupe_amazon_seller_monthly,
    _purge_future_amazon_seller_rows,
    _purge_mismatched_year_amazon_seller_rows,
    _parse_amazon_seller_dataframe,
    _is_amazon_monthly_csv_candidate,
    _should_replace_amazon_monthly_cache,
    build_customer_all_products_df,
    build_product_customers_df,
    build_staff_customers_sales_df,
    _extract_top5_and_other,
    _build_meeting_inventory_alert_summary,
)
from core.phase1_helpers import (
    append_feedback_entry,
    append_zero_hit_query_to_usage_dict,
    compute_column_max_positive,
    count_active_sales_detail_filters,
    evaluate_table_cell_visuals,
    format_sales_detail_expander_label,
    is_client_safe_supported_view,
    mask_df_for_client_safe_mode,
    record_page_view_to_usage_dict,
    should_record_zero_hit_query,
    toggle_feedback_status,
)
from core.csv_inspector import inspect_csv_or_excel
from core.health_monitor import (
    ALERT_NOTIFICATION_LOG_FILENAME,
    ALERT_STATE_FILENAME,
    HEALTH_BASELINE_FILENAME,
    compute_sales_health_snapshot,
    evaluate_health_checks,
    reconcile_alert_state,
)
from core.alert_notifier import LogFileNotificationAdapter, dispatch_alerts
from exports.excel_export import (
    generate_excel_bytes,
    build_meeting_comparison_card_data,
    render_meeting_card_html,
    generate_meeting_comparison_excel,
    generate_meeting_top_cust_excel,
)
from exports.pptx_meeting import (
    generate_sales_meeting_pptx,
)
from views.rakuten_view import (
    _extract_rakuten_ym_from_meta_or_name,
    _parse_rakuten_item_csv_cached,
    _aggregate_rakuten_period_cached,
    _shift_ym_ja,
    _diagnose_rakuten_items,
    _classify_rk_decline_driver,
    build_rakuten_notebook_markdown,
    render_rakuten_analysis_view,
)
from views.amazon_research_view import (
    _clean_ss_pct,
    _format_amz_file_label,
    _vec_clean_num,
    _vec_clean_ss_pct,
    _parse_one_sellersprite_excel,
    load_sellersprite_competitor_files,
    _get_amz_research_base_cached,
    _clear_sellersprite_caches_only,
    build_amazon_research_notebook_markdown,
    render_amazon_research_view,
)
from views.amazon_ads_view import (
    _parse_gdrive_mtime_ts,
    _normalize_ad_fname_digits,
    _parse_ad_ym_from_filename,
    _ym_to_abs_month,
    _extract_sku_from_ad_campaign,
    _lookup_sku_in_map,
    _load_amazon_ad_csv_cached,
    _build_amazon_hist_price_maps,
    _evaluate_amazon_ads_profitability,
    _ad_campaign_key,
    _compute_ad_dataset_hash,
    _build_ad_snapshot,
    _prune_ad_history_1year,
    _compute_ad_roas_news,
    render_amazon_ads_view,
)
from views.amazon_orders_view import (
    _parse_fba_ym_from_filename,
    load_fba_detail_df,
    load_fba_summary_df,
    load_amz_order_detail_df,
    load_amz_order_summary_df,
    build_fba_sku_summary_from_detail,
    build_amz_order_summary_from_detail,
    load_amazon_fee_master_from_excel,
    load_amz_fee_summary_map,
    load_amz_fee_estimate_map,
    compute_sku_fee_and_profit,
    compute_sku_unit_comparison,
    enrich_fba_summary_table,
    enrich_amz_order_summary_table,
    render_amazon_orders_view,
)
from views.proposals_view import (
    PROPOSAL_STATUS_LIST,
    PROPOSAL_POINT_MAP,
    PROPOSAL_CLOSED_STATUSES,
    _get_proposal_stale_days,
    _get_proposal_ym,
    _parse_drive_extracted_proposals_cached,
    apply_proposals_mutations,
    load_saved_proposals as _load_saved_proposals_view,
    merge_and_save_proposals as _merge_and_save_proposals_view,
    build_proposals_notebook_markdown,
    render_proposals_view,
)
from views.meeting_dashboard_view import (
    build_meeting_notebook_markdown,
    compute_meeting_core_pure,
    compute_meeting_topics_pure,
    build_mtg_top_cust_pure,
    render_meeting_dashboard_view,
)
try:
    from views.quotation_view import (
        EST_UNREGISTERED_LABEL,
        EST_UNREGISTERED_PRICE,
        EST_MANUAL_LABEL,
        EST_AUTO_BULK_LABEL,
        STANDARD_RANKS,
        BULK_RANK_OPTIONS,
        build_simulator_master_maps,
        resolve_customer_rank_for_comp,
        resolve_lot_price_for_comp_sku,
        resolve_rank_price_for_sku,
        resolve_sku_details,
        generate_quote_excel_bytes,
        format_inventory_freshness_badge,
        render_quotation_view,
    )
except ImportError:
    import importlib as _qv_importlib
    import views.quotation_view as _qv_mod
    _qv_importlib.reload(_qv_mod)
    from views.quotation_view import (
        EST_UNREGISTERED_LABEL,
        EST_UNREGISTERED_PRICE,
        EST_MANUAL_LABEL,
        EST_AUTO_BULK_LABEL,
        STANDARD_RANKS,
        BULK_RANK_OPTIONS,
        build_simulator_master_maps,
        resolve_customer_rank_for_comp,
        resolve_lot_price_for_comp_sku,
        resolve_rank_price_for_sku,
        resolve_sku_details,
        generate_quote_excel_bytes,
        format_inventory_freshness_badge,
        render_quotation_view,
    )
from views.b2b_realtime_view import (
    _extract_token_dict,
    _slim_b2b_order,
    _parse_b2b_orders_json_cached,
    _build_b2b_tables_cached,
    build_b2b_tables_pure,
    compute_b2b_kpi_and_alerts_pure,
    build_b2b_prod_ranking_pure,
    get_valid_b2b_access_token as _get_valid_b2b_access_token_view,
    render_b2b_realtime_view,
)
from views.amazon_daily_view import (
    parse_month_day_from_csv_name,
    parse_ymd_from_daily_csv_path,
    read_seller_daily_business_report,
    _calc_sp_tax_inc_amount,
    _parse_sp_all_orders_tsv_app,
    _load_amazon_daily_month_cached,
    render_amazon_daily_view,
)
from views.inventory_alert_view import (
    build_inventory_code_to_name_map,
    build_inventory_alert_df,
    filter_and_sort_inventory_df,
    select_inventory_display_df,
    build_sku_kakuho_detail_df,
    render_inventory_alert_view,
)
from views.rank_price_view import (
    build_rank_code_to_name_map,
    prepare_rank_price_df,
    filter_and_format_rank_price_df,
    render_rank_price_view,
)
from views.sales_analysis_view import (
    SALES_ANALYSIS_VIEW_TYPES,
    _calc_b2b_unship_raw_all_cached,
    build_sales_analysis_notebook_markdown,
    build_meeting_top_customers_summary_df,
    build_yoy_product_comparison_df,
    build_yoy_customer_comparison_df,
    render_sales_analysis_views,
)
from views.ai_assistant_view import (
    AI_ASSISTANT_VIEW_NAME,
    parse_sales_query,
    execute_customer_price_query,
    execute_product_sales_query,
    execute_customer_sales_query,
    execute_staff_summary_query,
    execute_inventory_query,
    render_ai_assistant_view,
)
from views.procurement_view import PROCUREMENT_VIEW_NAME, render_procurement_view
from views.manual_view import (
    MANUAL_VIEW_NAME,
    MANUAL_VERSION,
    MANUAL_UPDATED_AT,
    build_manual_version_badge_text,
    render_manual_view,
)


# generate_excel_bytes は exports.excel_export からインポート済み


# ========================================================
# ★ 🛡️ Phase 1 安全基盤（年度動的判定・原子的保存・3世代バックアップ・マージ保存）
# ========================================================

def _get_backup_dir():
    base = BASE_SHARE if os.path.exists(BASE_SHARE) else GDRIVE_SYNC_DIR
    bdir = os.path.join(base, "_backups")
    try:
        os.makedirs(bdir, exist_ok=True)
    except Exception:
        bdir = os.path.join(GDRIVE_SYNC_DIR, "_backups")
        os.makedirs(bdir, exist_ok=True)
    return bdir

def _rotate_json_backups(target_path, keep=3):
    """上書き前に既存JSONを _backups フォルダへ退避し、最新 keep 世代のみ保持する"""
    if not target_path or not os.path.exists(target_path) or os.path.getsize(target_path) == 0:
        return
    try:
        bdir = _get_backup_dir()
        base_name = os.path.basename(target_path)
        stem, _ = os.path.splitext(base_name)
        ts = _now_jst_safe().strftime("%Y%m%d_%H%M%S")
        bak_path = os.path.join(bdir, f"{stem}_{ts}.bak.json")
        # 同一秒内の連続保存時は連番を付与
        seq = 1
        while os.path.exists(bak_path):
            bak_path = os.path.join(bdir, f"{stem}_{ts}_{seq}.bak.json")
            seq += 1
        with open(target_path, "rb") as f_in, open(bak_path, "wb") as f_out:
            f_out.write(f_in.read())
        existing_baks = sorted(
            glob.glob(os.path.join(bdir, f"{stem}_*.bak.json")),
            key=lambda p: os.path.getmtime(p),
            reverse=True
        )
        for old_bak in existing_baks[keep:]:
            try:
                os.remove(old_bak)
            except Exception:
                pass
    except Exception:
        pass

def _atomic_write_json(target_path, data, keep_backups=3):
    """過去3世代バックアップ＋一時ファイル経由の原子的書き込みでJSON破損を防止する"""
    parent = os.path.dirname(target_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    if keep_backups > 0:
        _rotate_json_backups(target_path, keep=keep_backups)
    tmp_path = f"{target_path}.{os.getpid()}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as fp:
        json.dump(data, fp, ensure_ascii=False, indent=2)
        fp.flush()
        try:
            os.fsync(fp.fileno())
        except Exception:
            pass
    os.replace(tmp_path, target_path)

def _mirror_json_to_sync_cache(data, filename):
    """読み込みキャッシュとのズレを防ぐため GDRIVE_SYNC_DIR にも原子的反映する"""
    try:
        dst = os.path.join(GDRIVE_SYNC_DIR, filename)
        _atomic_write_json(dst, data, keep_backups=0)
    except Exception:
        pass

def _load_newest_json_from_paths(paths, expected_type=None):
    """複数候補パスのうち、更新日時が最も新しい有効JSONを読み込む"""
    existing = [p for p in paths if p and os.path.exists(p)]
    existing.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    for p in existing:
        try:
            with open(p, "r", encoding="utf-8") as fp:
                data = json.load(fp)
            if expected_type is None or isinstance(data, expected_type):
                return data
        except Exception:
            continue
    return None

_LAST_GDRIVE_FETCH_STATUS = ""
_LAST_GDRIVE_UPLOAD_ERR = ""


def get_last_gdrive_upload_error():
    """直近の Googleドライブ保存エラー詳細（成功時は空文字）を返す"""
    return str(_LAST_GDRIVE_UPLOAD_ERR or "")


def _fetch_latest_json_from_gdrive(drive_filename, expected_type=None):
    """マージ保存直前にGoogleドライブ上の最新JSONを直接取得する（同時編集の上書き防止）"""
    global _LAST_GDRIVE_FETCH_STATUS
    if os.path.exists(BASE_SHARE):
        # 社内PC（Gドライブ直結環境）ではローカルファイルが最新のため通信を省略
        _LAST_GDRIVE_FETCH_STATUS = "local_share"
        return None
    try:
        service, folder_id = get_gdrive_service_and_folder()
        if not service or not folder_id:
            _LAST_GDRIVE_FETCH_STATUS = "error:Googleドライブ未接続(secrets未設定または認証失敗)"
            return None
        from googleapiclient.http import MediaIoBaseDownload
        esc_fn = drive_filename.replace("'", "\\'")
        q = f"'{folder_id}' in parents and name = '{esc_fn}' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, mimeType, modifiedTime, shortcutDetails)",
            orderBy="modifiedTime desc",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True
        ).execute().get("files", [])
        if not res:
            _LAST_GDRIVE_FETCH_STATUS = "not_found"
            return None
        f0 = res[0]
        fid = f0["id"]
        if f0.get("mimeType") == "application/vnd.google-apps.shortcut":
            sc_tid = (f0.get("shortcutDetails") or {}).get("targetId")
            if sc_tid:
                fid = sc_tid
        req = service.files().get_media(fileId=fid, supportsAllDrives=True)
        fh = io.BytesIO()
        dl = MediaIoBaseDownload(fh, req)
        done = False
        while not done:
            _, done = dl.next_chunk()
        raw_txt = fh.getvalue().decode("utf-8-sig", errors="replace").strip()
        if not raw_txt:
            _LAST_GDRIVE_FETCH_STATUS = "ok"
            return {} if expected_type is dict else ([] if expected_type is list else None)
        data = json.loads(raw_txt)
        if expected_type is None or isinstance(data, expected_type):
            _LAST_GDRIVE_FETCH_STATUS = "ok"
            return data
        _LAST_GDRIVE_FETCH_STATUS = f"error:JSON型不一致({type(data).__name__})"
    except Exception as _ex:
        _LAST_GDRIVE_FETCH_STATUS = f"error:{type(_ex).__name__}: {_ex}"
    return None

# ========================================================
# ★ 📡 Phase 2 同期鮮度アラートバー（高速・軽量監視エンジン）
# ========================================================
def _read_b2b_cache_updated_at_fast():
    """巨大なb2b_orders_cache.jsonを全読込せず、末尾からupdated_atだけを高速取得する"""
    cands = [
        os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json"),
        os.path.join(BASE_DIR, "b2b_orders_cache.json"),
        os.path.join(BASE_SHARE, "b2b_orders_cache.json"),
    ]
    existing = [p for p in cands if os.path.exists(p)]
    if not existing:
        return None, 0.0
    existing.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    best_p = existing[0]
    mt = os.path.getmtime(best_p)
    try:
        fsize = os.path.getsize(best_p)
        with open(best_p, "rb") as fp:
            if fsize > 1024:
                fp.seek(fsize - 1024)
            tail = fp.read().decode("utf-8", errors="ignore")
        m = re.search(r'"updated_at"\s*:\s*"([^"]+)"', tail)
        if not m and fsize > 1024:
            with open(best_p, "rb") as fp:
                head = fp.read(1024).decode("utf-8", errors="ignore")
            m = re.search(r'"updated_at"\s*:\s*"([^"]+)"', head)
        if m:
            return m.group(1).strip(), mt
    except Exception:
        pass
    return None, mt

def _read_b2b_token_remaining_days():
    """b2b_oauth_token.json から残日数を算出する"""
    cands = [
        os.path.join(GDRIVE_SYNC_DIR, "b2b_oauth_token.json"),
        os.path.join(BASE_DIR, "b2b_oauth_token.json"),
        os.path.join(BASE_SHARE, "b2b_oauth_token.json"),
    ]
    existing = [p for p in cands if os.path.exists(p)]
    existing.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    for p in existing:
        try:
            with open(p, "r", encoding="utf-8") as fp:
                raw = json.load(fp)
            d = raw.get("data") if isinstance(raw.get("data"), dict) else raw
            if isinstance(d, dict) and str(d.get("access_token", "")).strip():
                saved_at = float(d.get("saved_at") or os.path.getmtime(p))
                expires_in = float(d.get("expires_in") or 8640000)
                rem_sec = (saved_at + expires_in) - time.time()
                return int(rem_sec // 86400), "file"
        except Exception:
            continue
    try:
        if str(st.secrets.get("b2b_access_token", "") or "").strip():
            return None, "secret"
    except Exception:
        pass
    return None, "missing"

USAGE_STATS_FILENAME = "usage_stats.json"
USER_FEEDBACK_FILENAME = "user_feedback_log.json"


def _get_lightweight_log_paths(filename):
    return [
        os.path.join(BASE_SHARE, filename),
        os.path.join(BASE_DIR, filename),
        os.path.join(GDRIVE_SYNC_DIR, filename),
    ]


def _get_lightweight_log_primary_path(filename):
    return os.path.join(BASE_SHARE, filename) if os.path.exists(BASE_SHARE) else os.path.join(BASE_DIR, filename)


def _load_usage_stats_data(prefer_drive=False):
    if prefer_drive:
        try:
            d_gd = _fetch_latest_json_from_gdrive(USAGE_STATS_FILENAME, dict)
            if isinstance(d_gd, dict):
                return d_gd
        except Exception:
            pass
    d = _load_newest_json_from_paths(_get_lightweight_log_paths(USAGE_STATS_FILENAME), dict)
    return d if isinstance(d, dict) else {}


def _save_usage_stats_data(data_dict):
    try:
        target_p = _get_lightweight_log_primary_path(USAGE_STATS_FILENAME)
        _atomic_write_json(target_p, data_dict, keep_backups=2)
        _mirror_json_to_sync_cache(data_dict, USAGE_STATS_FILENAME)
        try:
            upload_file_to_gdrive(target_p, USAGE_STATS_FILENAME)
        except Exception:
            pass
    except Exception:
        pass


def _record_staff_page_view_if_changed(view_name, is_mobile=False):
    """IS_STAFF_ROLE かつ非ローカル会議モード時のみ、セッション内の画面切替ごとに日別アクセスを1カウント記録。"""
    if (not IS_STAFF_ROLE) or LOCAL_MEETING_MODE:
        return
    vn = str(view_name or "").strip()
    if not vn:
        return
    if st.session_state.get("_last_logged_view_name") == vn:
        return
    st.session_state["_last_logged_view_name"] = vn
    try:
        cur = _load_usage_stats_data(prefer_drive=False)
        today_iso = _now_jst_safe().strftime("%Y-%m-%d")
        nxt = record_page_view_to_usage_dict(cur, vn, today_iso, is_mobile=bool(is_mobile))
        _save_usage_stats_data(nxt)
    except Exception:
        pass


def _record_zero_hit_query_safe(query_text, is_mobile=False):
    """0件検索語ログへ安全記録（30文字超・電話番号・郵便番号は自動除外）。"""
    q_s = str(query_text or "").strip()
    if not should_record_zero_hit_query(q_s):
        return False
    _dedupe_k = f"{q_s}|{'m' if is_mobile else 'p'}"
    if st.session_state.get("_last_logged_zero_hit_key") == _dedupe_k:
        return False
    st.session_state["_last_logged_zero_hit_key"] = _dedupe_k
    try:
        cur = _load_usage_stats_data(prefer_drive=False)
        ts_s = _now_jst_safe().strftime("%Y-%m-%d %H:%M")
        nxt, recorded = append_zero_hit_query_to_usage_dict(cur, q_s, ts_s, is_mobile=bool(is_mobile), max_items=80)
        if recorded:
            _save_usage_stats_data(nxt)
        return recorded
    except Exception:
        return False


def _load_user_feedback_list(prefer_drive=False):
    if prefer_drive:
        try:
            d_gd = _fetch_latest_json_from_gdrive(USER_FEEDBACK_FILENAME, list)
            if isinstance(d_gd, list):
                return d_gd
        except Exception:
            pass
    d = _load_newest_json_from_paths(_get_lightweight_log_paths(USER_FEEDBACK_FILENAME), list)
    return d if isinstance(d, list) else []


def _save_user_feedback_list(items):
    try:
        target_p = _get_lightweight_log_primary_path(USER_FEEDBACK_FILENAME)
        _atomic_write_json(target_p, items, keep_backups=2)
        _mirror_json_to_sync_cache(items, USER_FEEDBACK_FILENAME)
        try:
            upload_file_to_gdrive(target_p, USER_FEEDBACK_FILENAME)
        except Exception:
            pass
        return True
    except Exception:
        return False


def _append_user_feedback_safe(text, staff="", view_name="", is_mobile=False):
    body = str(text or "").strip()
    if not body:
        return False
    cur = _load_user_feedback_list(prefer_drive=True)
    ts_s = _now_jst_safe().strftime("%Y-%m-%d %H:%M")
    nxt = append_feedback_entry(cur, body, staff=staff, view_name=view_name, ts_str=ts_s, is_mobile=bool(is_mobile))
    return _save_user_feedback_list(nxt)


def _toggle_user_feedback_status_safe(entry_id):
    cur = _load_user_feedback_list(prefer_drive=True)
    nxt = toggle_feedback_status(cur, entry_id)
    return _save_user_feedback_list(nxt)


@st.cache_data(ttl=30, show_spinner=False, max_entries=8)
def build_sync_health_bar_html(max_yayoi_dt, ao_mtime, ng_mtime, active_staff="", is_staff_role=False):
    now_jst = _now_jst_safe()
    pills = []

    # 1. B2B同期鮮度
    b2b_up_str, b2b_mt = _read_b2b_cache_updated_at_fast()
    b2b_dt = None
    if b2b_up_str:
        for fmt in ("%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M"):
            try:
                b2b_dt = datetime.strptime(b2b_up_str, fmt)
                break
            except Exception:
                continue
    if b2b_dt is None and b2b_mt > 0:
        b2b_dt = datetime.utcfromtimestamp(b2b_mt) + timedelta(hours=9)

    if b2b_dt is None:
        pills.append('<span class="h-pill h-err">🚨 B2B同期: 未取得</span>')
    else:
        diff_min = max(0, int((now_jst - b2b_dt).total_seconds() // 60))
        is_biz_hours = (now_jst.weekday() < 5) and (9 <= now_jst.hour < 19)
        if diff_min <= 35:
            pills.append(f'<span class="h-pill h-ok">⚡ B2B同期: 正常 ({diff_min}分前)</span>')
        elif diff_min < 60:
            cls = "h-warn" if is_biz_hours else "h-ok"
            icon = "⚠️" if cls == "h-warn" else "⚡"
            pills.append(f'<span class="h-pill {cls}">{icon} B2B同期: {diff_min}分前</span>')
        elif diff_min < 1440:
            hrs = diff_min // 60
            mins = diff_min % 60
            lbl = f"{hrs}時間{mins}分前" if (hrs < 3 and mins > 0) else f"{hrs}時間前"
            if is_biz_hours:
                pills.append(f'<span class="h-pill h-err">🚨 B2B同期停止注意: {lbl} ({b2b_dt.strftime("%H:%M")})</span>')
            else:
                pills.append(f'<span class="h-pill h-info">⚡ B2B同期: {lbl} ({b2b_dt.strftime("%H:%M")})</span>')
        else:
            days = diff_min // 1440
            pills.append(f'<span class="h-pill h-err">🚨 B2B同期停止注意: {days}日前 ({b2b_dt.strftime("%m/%d %H:%M")})</span>')

    # 2. B2Bトークン残日数（一般スタッフ時はノイズ削減のため正常時非表示・期限7日以内等の異常時のみ警告表示）
    rem_days, tok_src = _read_b2b_token_remaining_days()
    if tok_src == "file" and rem_days is not None:
        if rem_days > 14:
            if not is_staff_role:
                pills.append(f'<span class="h-pill h-ok">🔑 トークン残: {rem_days}日</span>')
        elif rem_days >= 1:
            if (not is_staff_role) or rem_days <= 7:
                pills.append(f'<span class="h-pill h-warn">⚠️ トークン残: {rem_days}日 (更新間近)</span>')
        else:
            pills.append('<span class="h-pill h-err">🚨 トークン期限切れ (要再認可)</span>')
    elif tok_src == "secret":
        if not is_staff_role:
            pills.append('<span class="h-pill h-info">🔑 トークン: Secrets設定済</span>')
    else:
        if not is_staff_role:
            pills.append('<span class="h-pill h-warn">🔑 トークン: 未設定</span>')

    # 3. ロジザード在庫更新日（平日10時以降に前日以前のままなら即警告）
    inv_mt = max(float(ao_mtime or 0), float(ng_mtime or 0))
    if inv_mt > 0:
        inv_dt = datetime.utcfromtimestamp(inv_mt) + timedelta(hours=9)
        inv_days = (now_jst.date() - inv_dt.date()).days
        is_weekday_after_10 = (now_jst.weekday() < 5) and (now_jst.hour >= 10)
        if inv_days <= 0:
            pills.append(f'<span class="h-pill h-ok">📦 ロジザード在庫: 今日 {inv_dt.strftime("%H:%M")}更新</span>')
        elif inv_days == 1:
            if is_weekday_after_10:
                pills.append(f'<span class="h-pill h-warn">⚠️ ロジザード在庫: {inv_dt.strftime("%m/%d")} (前日のまま・要更新)</span>')
            else:
                pills.append(f'<span class="h-pill h-info">📦 ロジザード在庫: {inv_dt.strftime("%m/%d")} (1日前)</span>')
        elif inv_days <= 3:
            if is_weekday_after_10:
                pills.append(f'<span class="h-pill h-err">🚨 ロジザード在庫: {inv_dt.strftime("%m/%d")} ({inv_days}日前・要更新)</span>')
            else:
                pills.append(f'<span class="h-pill h-info">📦 ロジザード在庫: {inv_dt.strftime("%m/%d")} ({inv_days}日前)</span>')
        elif inv_days <= 7:
            pills.append(f'<span class="h-pill h-warn">⚠️ ロジザード在庫: {inv_dt.strftime("%m/%d")} ({inv_days}日前)</span>')
        else:
            pills.append(f'<span class="h-pill h-err">🚨 ロジザード在庫: {inv_dt.strftime("%m/%d")} ({inv_days}日前)</span>')
    else:
        pills.append('<span class="h-pill h-warn">📦 ロジザード在庫: 未検出</span>')

    # 4. 弥生売上最新日
    if max_yayoi_dt is not None and pd.notna(max_yayoi_dt):
        y_date = max_yayoi_dt.date() if hasattr(max_yayoi_dt, "date") else max_yayoi_dt
        y_days = (now_jst.date() - y_date).days
        if y_days <= 4:
            pills.append(f'<span class="h-pill h-ok">📊 弥生売上最新: {y_date.strftime("%m/%d")}</span>')
        elif y_days <= 10:
            pills.append(f'<span class="h-pill h-warn">⚠️ 弥生売上最新: {y_date.strftime("%m/%d")} ({y_days}日前)</span>')
        else:
            pills.append(f'<span class="h-pill h-err">🚨 弥生売上最新: {y_date.strftime("%m/%d")} ({y_days}日前)</span>')

    # 5. Amazon注文・FBA出荷CSV更新日（sync_amazon_sp_local.py連動）
    fba_mt = 0.0
    for _fba_d in [os.path.join(BASE_SHARE, "アマゾン出荷"), AMZ_SHIP_CACHE_DIR]:
        if os.path.exists(_fba_d):
            for _pat in ("*Amazon注文*.csv", "*FBA出荷*.csv"):
                for _fp in glob.glob(os.path.join(_fba_d, _pat)):
                    try:
                        _mt = os.path.getmtime(_fp)
                        if _mt > fba_mt:
                            fba_mt = _mt
                    except Exception:
                        pass
    if fba_mt > 0:
        fba_dt = datetime.utcfromtimestamp(fba_mt) + timedelta(hours=9)
        fba_days = (now_jst.date() - fba_dt.date()).days
        if fba_days <= 0:
            pills.append(f'<span class="h-pill h-ok">📦 Amazon注文/FBA: 今日 {fba_dt.strftime("%H:%M")}更新</span>')
        elif fba_days <= 2:
            pills.append(f'<span class="h-pill h-info">📦 Amazon注文/FBA: {fba_dt.strftime("%m/%d")} ({fba_days}日前)</span>')
        else:
            pills.append(f'<span class="h-pill h-warn">⚠️ Amazon注文/FBA: {fba_dt.strftime("%m/%d")} ({fba_days}日前)</span>')

    if active_staff:
        pills.append(f'<span class="h-pill h-info">👤 ブックマーク担当: {active_staff}</span>')

    return f'<div class="health-bar">{"".join(pills)}</div>'


@st.cache_data(ttl=(86400 if LOCAL_MEETING_MODE else 120), show_spinner=False)
def find_file_multidir(filename_pattern, exclude_substr=None):
    dir_tiers = (
        [BASE_SHARE, GDRIVE_SYNC_DIR],
        [BASE_DIR, OTHER_DATA_DIR],
    )
    excl_list = (
        [exclude_substr] if isinstance(exclude_substr, str)
        else (list(exclude_substr) if exclude_substr else [])
    )
    for search_dirs in dir_tiers:
        best_file, best_mtime = None, 0
        for d in search_dirs:
            if d and os.path.exists(d):
                fl = glob.glob(os.path.join(d, filename_pattern))
                if fl:
                    _is_xls_pat = ".xls" in str(filename_pattern or "").lower()
                    fl = [
                        f for f in fl
                        if not os.path.basename(f).startswith(("~$", ".~"))
                        and not os.path.basename(f).lower().endswith((".drive_mtime", ".tmp", ".part", ".bak", ".lock"))
                        and ((not _is_xls_pat) or os.path.basename(f).lower().endswith((".xlsx", ".xls", ".xlsm")))
                    ]
                if excl_list and fl:
                    fl = [f for f in fl if not any(ex in os.path.basename(f) for ex in excl_list)]
                for f in fl:
                    try:
                        mt = os.path.getmtime(f)
                    except Exception:
                        continue
                    if mt > best_mtime:
                        best_file, best_mtime = f, mt
        if best_file:
            return best_file, best_mtime
    return None, 0

# ========================================================
# ★ ☁️ Googleドライブ 双方向・高速差分同期エンジン
# =======================================================
@st.cache_data(show_spinner=False)
def _get_gdrive_creds_info():
    try:
        folder_id = st.secrets.get("folder_id", "").strip()
        raw_json = st.secrets.get("gcp_service_account_json", "")
        if not folder_id:
            return None, None
        if raw_json:
            info = json.loads(raw_json, strict=False)
        elif "gcp_service_account" in st.secrets:
            info = dict(st.secrets["gcp_service_account"])
        else:
            return None, None
        return info, folder_id
    except Exception:
        return None, None

@st.cache_resource(show_spinner=False)
def _get_gdrive_sync_lock():
    return threading.Lock()

def clear_all_app_caches():
    """キャッシュデータおよび省メモリ共有リソースキャッシュを安全に一括クリアする"""
    try:
        st.cache_data.clear()
    except Exception:
        pass
    for _fn_name in (
        "load_and_prep_data",
        "_load_order_r_all_sheets",
        "_build_raw_prod_title_map_cached",
        "_build_simulator_master_cache",
        "load_inventory_and_order_data",
        "_parse_b2b_orders_json_cached",
        "load_sellersprite_competitor_files",
        "_get_meeting_clean_df_cached",
    ):
        _fn_obj = globals().get(_fn_name)
        if _fn_obj is not None and hasattr(_fn_obj, "clear"):
            try:
                _fn_obj.clear()
            except Exception:
                pass
    gc.collect()

def clear_caches_for_changed_files(changed_files):
    """更新されたファイル種別に応じて必要最小限のキャッシュだけをクリア（会議中の全キャッシュ消失を防止）"""
    if not changed_files:
        return
    need_full = False
    need_inv = False
    need_b2b = False
    need_fba = False
    for fn in changed_files:
        s = str(fn or "").lower()
        bn = os.path.basename(s)
        if "b2b_orders_cache.json" in bn or "b2b_oauth_token.json" in bn:
            need_b2b = True
        elif bn.startswith(("saved_", "meeting_", "smaregi_order_seq")):
            continue
        elif "ロジザード" in fn or "在庫確保" in fn or "発注検討" in fn:
            need_inv = True
        elif s.startswith("アマゾン出荷/") or "fba出荷" in s or "amazon注文" in s or "手数料" in s:
            need_fba = True
        else:
            need_full = True
            break

    if need_full:
        clear_all_app_caches()
        return

    if need_b2b:
        for _fn_name in (
            "_parse_b2b_orders_json_cached",
            "_read_b2b_json_slim_cached",
            "_extract_smaregi_kakuho_rows_fast",
            "_build_meeting_inventory_alert_cached",
            "_calc_b2b_unship_raw_all_global",
            "_calc_b2b_unship_raw_all_cached",
            "_build_b2b_tables_cached",
        ):
            _fn_obj = globals().get(_fn_name)
            if _fn_obj is not None and hasattr(_fn_obj, "clear"):
                try:
                    _fn_obj.clear()
                except Exception:
                    pass
    if need_inv:
        for _fn_name in ("load_inventory_and_order_data", "_build_meeting_inventory_alert_cached", "find_file_multidir"):
            _fn_obj = globals().get(_fn_name)
            if _fn_obj is not None and hasattr(_fn_obj, "clear"):
                try:
                    _fn_obj.clear()
                except Exception:
                    pass
    if need_fba:
        for _fn_name in ("load_fba_detail_df", "load_fba_summary_df", "load_amz_order_detail_df", "load_amz_order_summary_df", "load_amz_fee_summary_map", "load_amz_fee_estimate_map"):
            _fn_obj = globals().get(_fn_name)
            if _fn_obj is not None and hasattr(_fn_obj, "clear"):
                try:
                    _fn_obj.clear()
                except Exception:
                    pass
    gc.collect()

def get_gdrive_service_and_folder(timeout_sec=25):
    if LOCAL_MEETING_MODE:
        return None, None
    info, folder_id = _get_gdrive_creds_info()
    if not info or not folder_id:
        return None, None
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        creds = service_account.Credentials.from_service_account_info(
            info, scopes=["https://www.googleapis.com/auth/drive"]
        )
        try:
            import httplib2
            import google_auth_httplib2
            authed_http = google_auth_httplib2.AuthorizedHttp(creds, http=httplib2.Http(timeout=timeout_sec))
            service = build("drive", "v3", http=authed_http, cache_discovery=False)
        except Exception:
            service = build("drive", "v3", credentials=creds, cache_discovery=False)
        return service, folder_id
    except Exception:
        # Excelロック中などで一時的に読めなかった場合でも、既存の正常pklキャッシュがあれば復旧利用する
        if os.path.exists(pkl_path):
            try:
                with open(pkl_path, "rb") as fp_fb:
                    cached_fb = pickle.load(fp_fb)
                if isinstance(cached_fb, dict) and isinstance(cached_fb.get("data"), dict):
                    return cached_fb["data"]
            except Exception:
                pass
        return None, None

def _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=False, is_gsheet=False, drive_mtime=""):
    """メモリ消費を抑えるため一時ファイルへ直接ストリームDLし、完了後に原子置換する"""
    from googleapiclient.http import MediaIoBaseDownload
    parent_d = os.path.dirname(target_path)
    if parent_d:
        os.makedirs(parent_d, exist_ok=True)
    if is_gsheet:
        req = service.files().export_media(
            fileId=fid,
            mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        req = service.files().get_media(fileId=fid, supportsAllDrives=True)

    tmp_path = f"{target_path}.{os.getpid()}.{threading.get_ident()}.tmp"
    try:
        with open(tmp_path, "wb") as out_f:
            downloader = MediaIoBaseDownload(out_f, req, chunksize=5 * 1024 * 1024)
            done = False
            while not done:
                _, done = downloader.next_chunk()
        os.replace(tmp_path, target_path)
    except Exception:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        raise

    # Drive の実更新時刻（modifiedTime）をファイル mtime ＆ .drive_mtime へ反映（クラウドDL時刻による偽最新を防止！）
    if drive_mtime:
        try:
            _s_iso = str(drive_mtime).strip()
            if _s_iso.endswith("Z"):
                _s_iso = _s_iso[:-1] + "+00:00"
            _dt_dm = datetime.fromisoformat(_s_iso)
            _ts_dm = _dt_dm.timestamp()
            os.utime(target_path, (_ts_dm, _ts_dm))
        except Exception:
            pass
        try:
            with open(f"{target_path}.drive_mtime", "w", encoding="utf-8") as _dmf:
                _dmf.write(str(drive_mtime).strip())
        except Exception:
            pass

    # 10MB未満の小ファイルのみ BASE_DIR へ複製（大型Excelは GDRIVE_SYNC_DIR から直接読むため二重保持しない）
    if copy_to_base:
        try:
            if os.path.getsize(target_path) < 10 * 1024 * 1024:
                dst_b = os.path.join(BASE_DIR, os.path.basename(target_path))
                tmp_b = f"{dst_b}.{os.getpid()}.tmp"
                shutil.copy2(target_path, tmp_b)
                os.replace(tmp_b, dst_b)
                if drive_mtime:
                    try:
                        with open(f"{dst_b}.drive_mtime", "w", encoding="utf-8") as _dmf2:
                            _dmf2.write(str(drive_mtime).strip())
                    except Exception:
                        pass
        except Exception:
            pass

def _list_drive_children_all_global(service, parent_fid):
    out_all = []
    page_tok = None
    while True:
        kwargs_q = dict(
            q=f"'{parent_fid}' in parents and trashed = false",
            fields="nextPageToken, files(id, name, mimeType, modifiedTime, shortcutDetails)",
            pageSize=300,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        )
        if page_tok:
            kwargs_q["pageToken"] = page_tok
        r_p = service.files().list(**kwargs_q).execute()
        out_all.extend(r_p.get("files", []))
        page_tok = r_p.get("nextPageToken")
        if not page_tok:
            break
    return out_all

def _find_direct_subfolder_ids_global(service, parent_fid, folder_name):
    esc_fn = folder_name.replace("'", "\\'")
    q_f = (
        f"'{parent_fid}' in parents and name = '{esc_fn}' and trashed = false "
        f"and (mimeType = 'application/vnd.google-apps.folder' or mimeType = 'application/vnd.google-apps.shortcut')"
    )
    f_res = service.files().list(
        q=q_f,
        fields="files(id, name, mimeType, shortcutDetails)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
    ).execute().get("files", [])
    out_ids = []
    for fi in f_res:
        if fi.get("mimeType") == "application/vnd.google-apps.shortcut":
            tid = (fi.get("shortcutDetails") or {}).get("targetId")
            if tid:
                out_ids.append(tid)
        else:
            out_ids.append(fi["id"])
    return out_ids

def _is_heavy_price_revision_file(fname):
    s = str(fname or "").lower()
    return ("自動見積書原紙" in s) or s.startswith("aaaa")

DEFAULT_AUTO_SYNC_INTERVAL_MIN = 15
AUTO_SYNC_STATE_FILE = os.path.join(GDRIVE_SYNC_DIR, "_auto_sync_state.json")

def _load_auto_sync_state():
    state = {"last_sync_ts": 0.0, "interval_min": DEFAULT_AUTO_SYNC_INTERVAL_MIN, "last_sync_jst": "", "last_diag": ""}
    if os.path.exists(AUTO_SYNC_STATE_FILE):
        try:
            with open(AUTO_SYNC_STATE_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                state.update(loaded)
        except Exception:
            pass
    try:
        state["interval_min"] = int(state.get("interval_min", DEFAULT_AUTO_SYNC_INTERVAL_MIN))
    except Exception:
        state["interval_min"] = DEFAULT_AUTO_SYNC_INTERVAL_MIN
    try:
        state["last_sync_ts"] = float(state.get("last_sync_ts", 0.0))
    except Exception:
        state["last_sync_ts"] = 0.0
    return state

def _save_auto_sync_state(state_dict):
    try:
        _atomic_write_json(AUTO_SYNC_STATE_FILE, state_dict, keep_backups=0)
    except Exception:
        pass

def sync_all_from_gdrive(force=False, ignore_interval=False):
    if LOCAL_MEETING_MODE:
        st.session_state["_last_gdrive_sync_ts"] = time.time()
        st.session_state["_gdrive_diag"] = "⚡ ローカル会議モード（自動同期OFF・PCメモリ直結で高速動作中）"
        return True
    sync_meta_file = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")
    auto_state = _load_auto_sync_state()
    interval_min = int(auto_state.get("interval_min", DEFAULT_AUTO_SYNC_INTERVAL_MIN))
    now_ts = time.time()

    # 手動同期直後のリラン時は、直前の同期結果メッセージをそのまま1回表示する
    just_msg = st.session_state.pop("_just_gdrive_sync_msg", None)
    if just_msg and not force and not ignore_interval:
        st.session_state["_last_gdrive_sync_ts"] = float(auto_state.get("last_sync_ts", now_ts))
        st.session_state["_gdrive_diag"] = just_msg
        return True

    # 社内PC（Gドライブ直結環境）ではローカルファイルが最新のため自動API同期を省略
    if not force and not ignore_interval and os.path.exists(BASE_SHARE):
        st.session_state["_last_gdrive_sync_ts"] = now_ts
        st.session_state["_gdrive_diag"] = "💻 ローカルGドライブ直結モード（PC側Googleドライブと常時連動）"
        return True

    # スタッフモードは自動同期OFF（※ただしデプロイ直後でGoogleドライブから未同期の初回のみ必ず同期する）
    _has_gdrive_synced_pq = (
        os.path.exists(sync_meta_file)
        and os.path.exists(os.path.join(GDRIVE_SYNC_DIR, "sales_cache.parquet"))
    )
    if IS_STAFF_ROLE and (not force) and (not ignore_interval) and _has_gdrive_synced_pq:
        last_ts = float(auto_state.get("last_sync_ts", 0.0)) or now_ts
        last_jst = str(auto_state.get("last_sync_jst", "") or "")
        st.session_state["_last_gdrive_sync_ts"] = last_ts
        st.session_state["_gdrive_diag"] = (
            f"⚡ スタッフモード（自動同期OFF・高速表示／最終同期: {last_jst or '済'}｜"
            f"最新化は右上の「🔄 最新データに更新」から）"
        )
        return True

    # 営業会議ダッシュボードで「会議中ロック」ON時は自動API同期を一時停止し、会議中のフリーズ・再読込を防ぐ
    if (
        (not force)
        and (not ignore_interval)
        and os.path.exists(sync_meta_file)
        and _early_active_v == '🏛️ 営業会議ダッシュボード（統合版）'
        and st.session_state.get("mtg_freeze_sync", True)
    ):
        last_ts = float(auto_state.get("last_sync_ts", 0.0)) or now_ts
        last_jst = str(auto_state.get("last_sync_jst", "") or "")
        st.session_state["_last_gdrive_sync_ts"] = last_ts
        st.session_state["_gdrive_diag"] = f"🔒 会議中ロック動作中（自動同期停止・高速安定モード／最終同期: {last_jst or '済'}）"
        return True

    if not force and not ignore_interval and os.path.exists(sync_meta_file):
        last_ts = float(auto_state.get("last_sync_ts", 0.0))
        if last_ts <= 0.0:
            try:
                last_ts = os.path.getmtime(sync_meta_file)
            except Exception:
                last_ts = 0.0
        last_jst = str(auto_state.get("last_sync_jst", "") or "")
        if not last_jst and last_ts > 0.0:
            last_jst = (datetime.utcfromtimestamp(last_ts) + timedelta(hours=9)).strftime("%H:%M:%S")

        if interval_min <= 0:
            st.session_state["_last_gdrive_sync_ts"] = last_ts or now_ts
            st.session_state["_gdrive_diag"] = f"⚡ 高速起動モード（自動同期OFF／前回同期: {last_jst or '未記録'}｜右上の同期ボタンで更新）"
            return True

        elapsed = now_ts - last_ts
        interval_sec = interval_min * 60
        if last_ts > 0.0 and elapsed < interval_sec:
            rem_min = max(1, int(math.ceil((interval_sec - elapsed) / 60.0)))
            st.session_state["_last_gdrive_sync_ts"] = last_ts
            st.session_state["_gdrive_diag"] = f"⚡ 自動同期待機中（前回同期: {last_jst} JST ｜ 次回自動確認まで約{rem_min}分 ｜ 間隔:{interval_min}分）"
            return True

    # ★ 高速ログイン＆無停止化：すでにGoogleドライブから同期済みのキャッシュがある場合のみ裏スレッド同期
    # （※デプロイ直後の初回にGitHubの古いCACHE_FILEだけで先に起動→Driveを上書きする事故を完全防止！）
    _has_sales_pq_fast = (
        os.path.exists(sync_meta_file)
        and os.path.exists(os.path.join(GDRIVE_SYNC_DIR, "sales_cache.parquet"))
    )
    if (not force) and (not ignore_interval) and _has_sales_pq_fast:
        _bg_info, _bg_fid = _get_gdrive_creds_info()
        if _bg_info and _bg_fid:
            sync_lock = _get_gdrive_sync_lock()
            if sync_lock.acquire(blocking=False):
                # 二重起動を防ぐため先にタイムスタンプを仮更新
                auto_state["last_sync_ts"] = now_ts
                _save_auto_sync_state(auto_state)

                def _bg_gdrive_sync_worker():
                    try:
                        _run_gdrive_sync_core(_bg_info, _bg_fid, force=False, mode_lbl="自動差分同期(裏処理)OK", interval_min=interval_min)
                    except Exception:
                        pass
                    finally:
                        try:
                            sync_lock.release()
                        except Exception:
                            pass

                threading.Thread(target=_bg_gdrive_sync_worker, daemon=True).start()
                st.session_state["_last_gdrive_sync_ts"] = now_ts
                st.session_state["_gdrive_diag"] = "⚡ キャッシュから即起動（裏でGoogleドライブ最新確認中…）"
                return True
            else:
                st.session_state["_gdrive_diag"] = "⚡ 裏でGoogleドライブ同期中（キャッシュで高速表示中）"
                return True

    # 同時アクセス時の二重同期・メモリスパイクを排他ロックで防止
    sync_lock = _get_gdrive_sync_lock()
    acquired = sync_lock.acquire(blocking=(force or ignore_interval))
    if not acquired:
        st.session_state["_gdrive_diag"] = "⚡ 他の画面で同期処理中のためキャッシュを表示しています"
        return True

    try:
        _c_info, _c_fid = _get_gdrive_creds_info()
        if not _c_info or not _c_fid:
            st.session_state["_gdrive_diag"] = "❌ Googleドライブ未接続（st.secrets の設定を確認してください）"
            return False
        mode_lbl = "全件再同期OK" if force else ("手動差分同期OK" if ignore_interval else "自動差分同期OK")
        ok_sync, diag_str = _run_gdrive_sync_core(_c_info, _c_fid, force=force, mode_lbl=mode_lbl, interval_min=interval_min)
        st.session_state["_gdrive_diag"] = diag_str
        st.session_state["_last_gdrive_sync_ts"] = time.time()
        return ok_sync
    finally:
        try:
            sync_lock.release()
        except Exception:
            pass


def _run_gdrive_sync_core(creds_info, folder_id, force=False, mode_lbl="自動差分同期OK", interval_min=DEFAULT_AUTO_SYNC_INTERVAL_MIN):
    """スレッドセーフなGoogleドライブ差分同期コア（st.session_stateへ一切アクセスしない）"""
    auto_state = _load_auto_sync_state()
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        creds = service_account.Credentials.from_service_account_info(
            creds_info, scopes=["https://www.googleapis.com/auth/drive"]
        )
        try:
            import httplib2
            import google_auth_httplib2
            authed_http = google_auth_httplib2.AuthorizedHttp(creds, http=httplib2.Http(timeout=45))
            service = build("drive", "v3", http=authed_http, cache_discovery=False)
        except Exception:
            service = build("drive", "v3", credentials=creds, cache_discovery=False)
        os.makedirs(GDRIVE_SYNC_DIR, exist_ok=True)
        meta_path = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}

        # メインフォルダ直下のファイル一覧を取得
        q = f"'{folder_id}' in parents and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, mimeType, modifiedTime, shortcutDetails)",
            pageSize=300,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        items = res.get("files", [])

        # ローカルに残っている古い yayoi_*.csv / 旧直下日別 {M}-{D}.csv のうち、今ドライブ直下に無い（移動済）ものを掃除
        current_drive_names = {it.get("name", "") for it in items}
        removed_files = []
        for old_f in glob.glob(os.path.join(GDRIVE_SYNC_DIR, "*.csv")):
            bn_old = os.path.basename(old_f)
            if (bn_old.startswith("yayoi_") or re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', bn_old)) and bn_old not in current_drive_names:
                try:
                    os.remove(old_f)
                    removed_files.append(bn_old)
                except Exception:
                    pass

        downloaded_files = []

        # ① sales_cache.parquet の同期
        for item in items:
            if item.get("name") == "sales_cache.parquet":
                fid, mtime = item["id"], item.get("modifiedTime", "")
                t_path = os.path.join(GDRIVE_SYNC_DIR, "sales_cache.parquet")
                if force or not os.path.exists(t_path) or local_meta.get(fid) != mtime:
                    _download_gdrive_file_atomic(service, fid, t_path, copy_to_base=False)
                    local_meta[fid] = mtime
                    downloaded_files.append("sales_cache.parquet")
                break

        # ② ドライブ直下の売上CSV・コアマスタ類を同期（※34MB超の価格改定原紙Excelは該当画面でオンデマンド取得）
        ignore_prefixes = ("app", "requirements", "run_all", "silent_start", "item_class_lotmember", "sync_")
        drive_csv_names = []
        master_detected_name = "未検出"

        def _sync_priority_key(_it):
            _nm = str(_it.get("name", "") or "")
            if any(k in _nm for k in ("在庫確保", "発注検討", "ロジザード", "b2b_orders_cache", "procurement_shared_edits", "order_r", "マスター")):
                return 0
            return 1
        items = sorted(items, key=_sync_priority_key)
        for item in items:
            mtype = item.get("mimeType", "")
            if mtype == "application/vnd.google-apps.folder":
                continue

            fname = item.get("name", "")
            fid = item["id"]
            mtime = item.get("modifiedTime", "")

            if fname == "sales_cache.parquet":
                continue
            if (not force) and _is_heavy_price_revision_file(fname):
                continue

            # ショートカットの場合はリンク先（本体）のIDと最新更新日時を取得
            if mtype == "application/vnd.google-apps.shortcut":
                sc_info = item.get("shortcutDetails", {})
                target_id = sc_info.get("targetId")
                if target_id:
                    fid = target_id
                    mtype = sc_info.get("targetMimeType", "")
                    try:
                        t_meta = service.files().get(
                            fileId=fid,
                            fields="name, mimeType, modifiedTime",
                            supportsAllDrives=True,
                        ).execute()
                        mtime = t_meta.get("modifiedTime", mtime)
                        mtype = t_meta.get("mimeType", mtype)
                    except Exception:
                        pass

            is_gsheet = (mtype == "application/vnd.google-apps.spreadsheet")
            if is_gsheet:
                if any(k in fname.lower() for k in ["order_r", "マスター", "在庫確保", "発注検討"]):
                    if not fname.lower().endswith(".xlsx"):
                        fname = fname + ".xlsx"
                else:
                    continue

            if ("order_r" in fname.lower() or "マスター" in fname) and not fname.lower().endswith((".xlsx", ".xls")):
                fname = fname + ".xlsx"

            if fname.lower().startswith(ignore_prefixes):
                continue
            if fname.lower().startswith("order_") and "order_r" not in fname.lower() and "マスター" not in fname:
                continue
            if not fname.lower().endswith((".csv", ".xlsx", ".xls", ".json", ".png", ".jpg", ".jpeg", ".pdf")):
                continue

            is_order_r_master = ("order_r" in fname.lower() or "マスター" in fname)
            if is_order_r_master:
                master_detected_name = fname

            target_path = os.path.join(GDRIVE_SYNC_DIR, fname)
            is_inventory_or_master = ("ロジザード" in fname or "在庫" in fname or "ランク" in fname or fname.lower().endswith((".xlsx", ".xls", ".json", ".png", ".jpg", ".jpeg", ".pdf")))

            try:
                if fname.lower().endswith(".csv") and not is_inventory_or_master:
                    drive_csv_names.append(fname)
                    if force or not os.path.exists(target_path) or local_meta.get(fid) != mtime:
                        _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=False, is_gsheet=False, drive_mtime=mtime)
                        local_meta[fid] = mtime
                        downloaded_files.append(fname)
                else:
                    if mtime:
                        local_meta[f"__name__:{fname}"] = mtime
                    if force or not os.path.exists(target_path) or local_meta.get(fid) != mtime:
                        _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=True, is_gsheet=is_gsheet, drive_mtime=mtime)
                        local_meta[fid] = mtime
                        downloaded_files.append(fname)
                    if is_order_r_master and os.path.exists(target_path):
                        globals()["_LAST_ORDER_R_ERR"] = ""
                        try:
                            _d_st = _get_order_r_diag_state()
                            _d_st["err"] = ""
                            _d_st["path"] = target_path
                            _d_st["size"] = os.path.getsize(target_path)
                        except Exception:
                            pass
            except Exception as _dl_ex:
                if is_order_r_master:
                    _err_m = f"Drive同期失敗({fname}): {type(_dl_ex).__name__}: {_dl_ex}"
                    globals()["_LAST_ORDER_R_ERR"] = _err_m
                    try:
                        _get_order_r_diag_state()["err"] = _err_m
                    except Exception:
                        pass
                    master_detected_name = f"{fname} (DL失敗:{type(_dl_ex).__name__})"
                continue

        # ③ 「アマゾン売上」直下および年別フォルダ（2026年・2025年等）の月次売上CSVのみ同期
        # （※「日別（24ヶ月・数百ファイル）」「広告」「セラースプライト」は起動遅延・メモリ圧迫を防ぐため各画面でオンデマンド同期）
        for amz_fid in _find_direct_subfolder_ids_global(service, folder_id, "アマゾン売上"):
            amz_scan_targets = [(amz_fid, "")]
            top_items = _list_drive_children_all_global(service, amz_fid)
            for top_it in top_items:
                if top_it.get("mimeType") == "application/vnd.google-apps.folder":
                    t_cname = str(top_it.get("name", "")).strip()
                    if re.match(r'^20\d{2}年?$', t_cname):
                        amz_scan_targets.append((top_it["id"], t_cname))

            for scan_fid, y_prefix in amz_scan_targets:
                sub_items = top_items if scan_fid == amz_fid else _list_drive_children_all_global(service, scan_fid)
                for sub_it in sub_items:
                    s_mtype = sub_it.get("mimeType", "")
                    s_name = sub_it.get("name", "")
                    s_fid = sub_it["id"]
                    s_mtime = sub_it.get("modifiedTime", "")

                    if s_mtype == "application/vnd.google-apps.folder":
                        continue
                    if s_mtype == "application/vnd.google-apps.shortcut":
                        sc_i = sub_it.get("shortcutDetails") or {}
                        t_id = sc_i.get("targetId")
                        if t_id:
                            s_fid = t_id
                            s_mtype = sc_i.get("targetMimeType", s_mtype)
                            if s_mtype == "application/vnd.google-apps.folder":
                                continue
                            try:
                                tm = service.files().get(
                                    fileId=s_fid, fields="name, mimeType, modifiedTime", supportsAllDrives=True
                                ).execute()
                                s_mtime = tm.get("modifiedTime", s_mtime)
                                s_mtype = tm.get("mimeType", s_mtype)
                            except Exception:
                                pass
                    if s_mtype == "application/vnd.google-apps.folder":
                        continue
                    if (
                        not s_name.lower().endswith(".csv")
                        or _is_amazon_ad_csv_name(s_name)
                        or "yayoi" in s_name.lower()
                        or re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', s_name)
                    ):
                        continue
                    if y_prefix and not re.search(r'20\d{2}', s_name):
                        base_amz_name = f"{y_prefix}_{s_name}"
                    else:
                        base_amz_name = s_name
                    save_amz_name = base_amz_name if base_amz_name.startswith("amz_") else f"amz_{base_amz_name}"
                    t_amz_path = os.path.join(GDRIVE_SYNC_DIR, save_amz_name)
                    if force or not os.path.exists(t_amz_path) or local_meta.get(s_fid) != s_mtime:
                        _download_gdrive_file_atomic(service, s_fid, t_amz_path, copy_to_base=False, is_gsheet=False)
                        local_meta[s_fid] = s_mtime
                        downloaded_files.append(save_amz_name)

        # ④ 「アマゾン出荷」フォルダは直近2ヶ月＋手数料見積のみ軽量同期（過去月・全件はFBA画面でオンデマンド取得）
        os.makedirs(AMZ_SHIP_CACHE_DIR, exist_ok=True)
        _now_j_sync = _now_jst_safe()
        _prev_j_sync = _now_j_sync.replace(day=1) - timedelta(days=1)
        _recent_ym_prefixes = (
            f"{_now_j_sync.year:04d}年{_now_j_sync.month:02d}月",
            f"{_prev_j_sync.year:04d}年{_prev_j_sync.month:02d}月",
        )
        fba_folder_ids = _find_direct_subfolder_ids_global(service, folder_id, "アマゾン出荷")
        if fba_folder_ids:
            for fba_fid in fba_folder_ids:
                for f_it in _list_drive_children_all_global(service, fba_fid):
                    fmtype = f_it.get("mimeType", "")
                    if fmtype == "application/vnd.google-apps.folder":
                        continue
                    ffname = f_it.get("name", "")
                    if not ffname.lower().endswith(".csv"):
                        continue
                    if (not force) and (not any(ffname.startswith(p) for p in _recent_ym_prefixes)) and ("手数料見積" not in ffname):
                        continue
                    ffid = f_it["id"]
                    fmtime = f_it.get("modifiedTime", "")
                    if fmtype == "application/vnd.google-apps.shortcut":
                        t_id = (f_it.get("shortcutDetails") or {}).get("targetId")
                        if t_id:
                            ffid = t_id
                            try:
                                tm_f = service.files().get(
                                    fileId=ffid, fields="name, mimeType, modifiedTime", supportsAllDrives=True
                                ).execute()
                                fmtime = tm_f.get("modifiedTime", fmtime)
                            except Exception:
                                pass
                    ftarget_p = os.path.join(AMZ_SHIP_CACHE_DIR, ffname)
                    if force or not os.path.exists(ftarget_p) or local_meta.get(ffid) != fmtime:
                        _download_gdrive_file_atomic(service, ffid, ftarget_p, copy_to_base=False, is_gsheet=False)
                        local_meta[ffid] = fmtime
                        downloaded_files.append(f"アマゾン出荷/{ffname}")

        _atomic_write_json(meta_path, local_meta, keep_backups=0)

        now_jst_str = _now_jst_safe().strftime("%H:%M:%S")
        diag_str = (
            f"☁️ {mode_lbl}（{now_jst_str} JST）｜"
            f"マスターExcel: {master_detected_name} ｜ "
            f"直下の売上CSV: {sorted(drive_csv_names)} ｜ "
            f"今回DL: {downloaded_files if downloaded_files else '変更なし'}"
        )
        auto_state["last_sync_ts"] = time.time()
        auto_state["last_sync_jst"] = now_jst_str
        auto_state["last_diag"] = diag_str
        _save_auto_sync_state(auto_state)
        if downloaded_files or removed_files:
            if force:
                clear_all_app_caches()
            else:
                clear_caches_for_changed_files(list(downloaded_files) + list(removed_files))
        return True, diag_str
    except Exception as e:
        if interval_min > 0:
            auto_state["last_sync_ts"] = time.time() - max(0, (interval_min * 60) - 180)
            _save_auto_sync_state(auto_state)
        return False, f"❌ ドライブ同期エラー: {str(e)}"

@st.cache_data(ttl=600, show_spinner=False, max_entries=1)
def _list_amazon_daily_ym_folders_from_gdrive():
    """Googleドライブの アマゾン売上/日別/{YYYY}年/{M}月 フォルダ名一覧だけを超軽量取得（CSV本体はDLしない）"""
    if os.path.exists(BASE_SHARE):
        return []
    out_yms = []
    service, folder_id = get_gdrive_service_and_folder(timeout_sec=20)
    if not service or not folder_id:
        return out_yms
    try:
        for amz_fid in _find_direct_subfolder_ids_global(service, folder_id, "アマゾン売上"):
            for d_fid in _find_direct_subfolder_ids_global(service, amz_fid, "日別"):
                for y_it in _list_drive_children_all_global(service, d_fid):
                    if y_it.get("mimeType") != "application/vnd.google-apps.folder":
                        continue
                    ym_m = re.match(r'^(20\d{2})年?$', str(y_it.get("name", "")).strip())
                    if not ym_m:
                        continue
                    y_int = int(ym_m.group(1))
                    for m_it in _list_drive_children_all_global(service, y_it["id"]):
                        if m_it.get("mimeType") != "application/vnd.google-apps.folder":
                            continue
                        mm_m = re.match(r'^(1[0-2]|0?[1-9])月$', str(m_it.get("name", "")).strip())
                        if mm_m:
                            out_yms.append(f"{y_int:04d}年{int(mm_m.group(1)):02d}月")
    except Exception:
        pass
    return sorted(set(out_yms), reverse=True)

def _sync_amazon_daily_month_from_gdrive(year_int, month_int, force=False):
    """選択された1ヶ月分（アマゾン売上/日別/{YYYY}年/{M}月）の日別CSVだけをオンデマンド差分同期する"""
    if os.path.exists(BASE_SHARE):
        return False
    ym_key = f"{int(year_int):04d}-{int(month_int):02d}"
    _staff_m_dir = os.path.join(AMZ_DAILY_SYNC_DIR, f"{int(year_int)}年", f"{int(month_int)}月")
    if IS_STAFF_ROLE and (not force) and os.path.exists(_staff_m_dir) and glob.glob(os.path.join(_staff_m_dir, "*.csv")):
        return False
    ts_map = st.session_state.setdefault("_amz_daily_month_sync_ts", {})
    now_ts = time.time()
    if (not force) and (now_ts - float(ts_map.get(ym_key, 0.0)) < 600):
        return False

    service, folder_id = get_gdrive_service_and_folder(timeout_sec=25)
    if not service or not folder_id:
        return False

    try:
        meta_path = os.path.join(AMZ_DAILY_SYNC_DIR, "_daily_sync_meta.json")
        local_meta = {}
        if os.path.exists(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
            except Exception:
                local_meta = {}

        y_folder = f"{int(year_int)}年"
        m_folder = f"{int(month_int)}月"
        target_dir = os.path.join(AMZ_DAILY_SYNC_DIR, y_folder, m_folder)
        os.makedirs(target_dir, exist_ok=True)

        downloaded = []
        current_names = set()
        found_month_folder = False
        for amz_fid in _find_direct_subfolder_ids_global(service, folder_id, "アマゾン売上"):
            for d_fid in _find_direct_subfolder_ids_global(service, amz_fid, "日別"):
                y_ids = _find_direct_subfolder_ids_global(service, d_fid, y_folder) or _find_direct_subfolder_ids_global(service, d_fid, str(int(year_int)))
                for y_fid in y_ids:
                    m_ids = _find_direct_subfolder_ids_global(service, y_fid, m_folder) or _find_direct_subfolder_ids_global(service, y_fid, f"{int(month_int):02d}月")
                    for m_fid in m_ids:
                        found_month_folder = True
                        for it in _list_drive_children_all_global(service, m_fid):
                            if it.get("mimeType") == "application/vnd.google-apps.folder":
                                continue
                            fn = it.get("name", "")
                            if not fn.lower().endswith(".csv"):
                                continue
                            fid = it["id"]
                            mtime = it.get("modifiedTime", "")
                            current_names.add(fn)
                            dst_p = os.path.join(target_dir, fn)
                            if force or (not os.path.exists(dst_p)) or local_meta.get(fid) != mtime:
                                _download_gdrive_file_atomic(service, fid, dst_p, copy_to_base=False, is_gsheet=False)
                                local_meta[fid] = mtime
                                downloaded.append(fn)

        if found_month_folder:
            for old_f in glob.glob(os.path.join(target_dir, "*.csv")):
                if os.path.basename(old_f) not in current_names:
                    try:
                        os.remove(old_f)
                    except Exception:
                        pass
            _atomic_write_json(meta_path, local_meta, keep_backups=0)

        ts_map[ym_key] = now_ts
        return bool(downloaded)
    except Exception:
        ts_map[ym_key] = now_ts - 480
        return False

# _sync_price_revision_master_from_gdrive は views/price_revision_view.py へ分離済み

# _clear_sellersprite_caches_only / _sync_sellersprite_from_gdrive は views/amazon_research_view.py へ分離済み

def _ensure_gdrive_subfolder_path(service, root_folder_id, subfolder_parts):
    cur_fid = root_folder_id
    for part in (subfolder_parts or []):
        pname = str(part or "").strip()
        if not pname:
            continue
        esc_p = pname.replace("'", "\'")
        q_f = (
            f"'{cur_fid}' in parents and name = '{esc_p}' and trashed = false "
            f"and (mimeType = 'application/vnd.google-apps.folder' or mimeType = 'application/vnd.google-apps.shortcut')"
        )
        found = service.files().list(
            q=q_f,
            fields="files(id, name, mimeType, shortcutDetails)",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])
        if found:
            f0 = found[0]
            if f0.get("mimeType") == "application/vnd.google-apps.shortcut":
                cur_fid = (f0.get("shortcutDetails") or {}).get("targetId") or f0["id"]
            else:
                cur_fid = f0["id"]
        else:
            created = service.files().create(
                body={"name": pname, "mimeType": "application/vnd.google-apps.folder", "parents": [cur_fid]},
                fields="id",
                supportsAllDrives=True,
            ).execute()
            cur_fid = created["id"]
    return cur_fid

def upload_file_to_gdrive(local_path, drive_filename=None, subfolder_parts=None):
    global _LAST_GDRIVE_UPLOAD_ERR
    _LAST_GDRIVE_UPLOAD_ERR = ""
    if LOCAL_MEETING_MODE:
        _LAST_GDRIVE_UPLOAD_ERR = "ローカル会議モードのためDriveアップロード無効"
        return False
    service, folder_id = get_gdrive_service_and_folder()
    if not service or not folder_id or not os.path.exists(local_path):
        _LAST_GDRIVE_UPLOAD_ERR = "Googleドライブ未接続または送信元ファイル不在"
        return False
    try:
        from googleapiclient.http import MediaFileUpload, MediaInMemoryUpload
        target_parent_id = _ensure_gdrive_subfolder_path(service, folder_id, subfolder_parts) if subfolder_parts else folder_id
        fname = drive_filename or os.path.basename(local_path)
        esc_fn = fname.replace("'", "\\'")
        q = f"'{target_parent_id}' in parents and name = '{esc_fn}' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, mimeType, modifiedTime, shortcutDetails)",
            orderBy="modifiedTime desc",
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        existing = res.get("files", [])
        is_small_json = fname.lower().endswith(".json") and (os.path.getsize(local_path) < 2 * 1024 * 1024)
        if is_small_json:
            with open(local_path, "rb") as _fp_up:
                media = MediaInMemoryUpload(_fp_up.read(), mimetype="application/json", resumable=False)
        else:
            media = MediaFileUpload(local_path, resumable=True)
        if existing:
            ex0 = existing[0]
            target_fid = ex0["id"]
            if ex0.get("mimeType") == "application/vnd.google-apps.shortcut":
                sc_tid = (ex0.get("shortcutDetails") or {}).get("targetId")
                if sc_tid:
                    target_fid = sc_tid
            up_res = service.files().update(
                fileId=target_fid, media_body=media, fields="id, modifiedTime", supportsAllDrives=True
            ).execute()
        else:
            meta = {"name": fname, "parents": [target_parent_id]}
            up_res = service.files().create(
                body=meta, media_body=media, fields="id, modifiedTime", supportsAllDrives=True
            ).execute()

        meta_path = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")
        if os.path.exists(meta_path) and up_res.get("id"):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    local_meta = json.load(f)
                local_meta[up_res["id"]] = up_res.get("modifiedTime", "")
                with open(meta_path, "w", encoding="utf-8") as f:
                    json.dump(local_meta, f, ensure_ascii=False, indent=2)
            except Exception:
                pass
        return True
    except Exception as _ex:
        _LAST_GDRIVE_UPLOAD_ERR = f"{type(_ex).__name__}: {_ex}"
        return False

def _get_gdrive_file_size_safe(drive_filename):
    """Googleドライブ上の既存ファイルサイズ(bytes)を取得（上書き破壊防止ガード用）"""
    try:
        service, folder_id = get_gdrive_service_and_folder(timeout_sec=15)
        if not service or not folder_id:
            return 0
        esc_fn = drive_filename.replace("'", "\'")
        q = f"'{folder_id}' in parents and name = '{esc_fn}' and trashed = false"
        files = service.files().list(
            q=q, fields="files(id, name, size)", supportsAllDrives=True, includeItemsFromAllDrives=True
        ).execute().get("files", [])
        if files and files[0].get("size"):
            return int(files[0]["size"])
    except Exception:
        pass
    return 0

def save_parquet_and_sync(target_df, local_path, drive_filename="sales_cache.parquet", allow_shrink=False):
    try:
        if target_df is None or target_df.empty:
            return False
        sync_copy = os.path.join(GDRIVE_SYNC_DIR, drive_filename)
        meta_file = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")

        # 🛡️ 安全ガード①：クラウド環境でGoogleドライブ初回同期が完了する前は絶対にDriveへ上書きしない
        if (not os.path.exists(BASE_SHARE)) and (not LOCAL_MEETING_MODE) and (not allow_shrink):
            if not os.path.exists(meta_file):
                return False

        # 🛡️ 安全ガード②：既存の同期済みParquetより大幅に件数が減る場合は破損上書きを拒否
        if (not allow_shrink) and os.path.exists(sync_copy):
            try:
                _prev_rows = len(pd.read_parquet(sync_copy, columns=["日付"]))
                if _prev_rows > 10000 and len(target_df) < int(_prev_rows * 0.95):
                    return False
            except Exception:
                pass

        tmp_local = f"{local_path}.{os.getpid()}.tmp"
        target_df.to_parquet(tmp_local, index=False)
        new_size = os.path.getsize(tmp_local)

        # 🛡️ 安全ガード③：クラウド環境でGoogleドライブ上の既存ファイルより5%以上小さくなる上書きを拒否
        if (not os.path.exists(BASE_SHARE)) and (not LOCAL_MEETING_MODE) and (not allow_shrink):
            drive_sz = _get_gdrive_file_size_safe(drive_filename)
            if drive_sz > 500_000 and new_size < int(drive_sz * 0.95):
                try:
                    os.remove(tmp_local)
                except Exception:
                    pass
                return False

        os.replace(tmp_local, local_path)
        if os.path.abspath(sync_copy) != os.path.abspath(local_path):
            tmp_sc = f"{sync_copy}.{os.getpid()}.tmp"
            shutil.copy2(local_path, tmp_sc)
            os.replace(tmp_sc, sync_copy)
        if os.path.exists(BASE_SHARE):
            share_pq = os.path.join(BASE_SHARE, drive_filename)
            if os.path.abspath(share_pq) != os.path.abspath(local_path):
                tmp_sp = f"{share_pq}.{os.getpid()}.tmp"
                shutil.copy2(local_path, tmp_sp)
                os.replace(tmp_sp, share_pq)
            return True
        if not LOCAL_MEETING_MODE:
            upload_file_to_gdrive(local_path, drive_filename)
        return True
    except Exception:
        return False

def recover_missing_sales_from_gdrive_and_local(current_df, days_back=120):
    """
    欠損した売上データ（11月・12月等）を以下2系統から安全に自動復元・マージする：
      ① Googleドライブの sales_cache.parquet 過去版（リビジョン履歴）のうち最大サイズ版
      ② Googleドライブ全体（『済』フォルダ・年別サブフォルダ含む）＆ローカルの弥生CSV・アマゾン月次CSV
    """
    logs = []
    before_rows = len(current_df) if current_df is not None else 0
    merged_df = current_df.copy() if (current_df is not None and not current_df.empty) else pd.DataFrame()

    def _merge_parquet_supplement(base_d, supp_d):
        if supp_d is None or supp_d.empty:
            return base_d, 0
        if base_d is None or base_d.empty:
            return supp_d.copy(), len(supp_d)
        if all(c in base_d.columns and c in supp_d.columns for c in ("日付", "_source_file")):
            b_keys = set(zip(base_d["日付"].fillna("").astype(str), base_d["_source_file"].fillna("").astype(str).map(lambda s: re.sub(r'^amz_', '', s))))
            s_keys = list(zip(supp_d["日付"].fillna("").astype(str), supp_d["_source_file"].fillna("").astype(str).map(lambda s: re.sub(r'^amz_', '', s))))
            b_amz_yms = set(base_d.loc[base_d["得意先名"].astype(str) == "アマゾンセラー", "年月"].dropna().astype(str)) if ("得意先名" in base_d.columns and "年月" in base_d.columns) else set()
            s_is_dup_amz = (
                (supp_d["得意先名"].astype(str) == "アマゾンセラー") & (supp_d["年月"].astype(str).isin(b_amz_yms))
                if ("得意先名" in supp_d.columns and "年月" in supp_d.columns) else pd.Series([False] * len(supp_d), index=supp_d.index)
            )
            add_mask = [(k not in b_keys) and (not da) for k, da in zip(s_keys, s_is_dup_amz.tolist())]
            add_part = supp_d[add_mask]
            if not add_part.empty:
                return pd.concat([base_d, add_part], ignore_index=True), len(add_part)
            return base_d, 0
        return (supp_d.copy(), len(supp_d) - len(base_d)) if len(supp_d) > len(base_d) else (base_d, 0)

    service, folder_id = get_gdrive_service_and_folder(timeout_sec=35)

    # ① Googleドライブの sales_cache.parquet リビジョン履歴から最大版を補完
    if service and folder_id:
        try:
            from googleapiclient.http import MediaIoBaseDownload
            q_pq = f"'{folder_id}' in parents and name = 'sales_cache.parquet' and trashed = false"
            pq_files = service.files().list(
                q=q_pq, fields="files(id, name, size, modifiedTime)",
                supportsAllDrives=True, includeItemsFromAllDrives=True
            ).execute().get("files", [])
            if pq_files:
                pq_fid = pq_files[0]["id"]
                revs = service.revisions().list(
                    fileId=pq_fid, fields="revisions(id, modifiedTime, size)", pageSize=100
                ).execute().get("revisions", [])
                if revs:
                    revs_sized = [rv for rv in revs if str(rv.get("size", "")).isdigit() and int(rv["size"]) > 0]
                    if revs_sized:
                        best_rev = max(revs_sized, key=lambda rv: (int(rv["size"]), rv.get("modifiedTime", "")))
                        req_rv = service.revisions().get_media(fileId=pq_fid, revisionId=best_rev["id"])
                        fh_rv = io.BytesIO()
                        dl_rv = MediaIoBaseDownload(fh_rv, req_rv, chunksize=5 * 1024 * 1024)
                        done_rv = False
                        while not done_rv:
                            _, done_rv = dl_rv.next_chunk()
                        fh_rv.seek(0)
                        rev_df = pd.read_parquet(fh_rv)
                        merged_df, added_rv = _merge_parquet_supplement(merged_df, rev_df)
                        logs.append(f"ドライブ過去版（{best_rev.get('modifiedTime', '')[:16]} / {len(rev_df):,}行）から **{added_rv:,}行** 復元")
        except Exception as e_rev:
            logs.append(f"過去版確認スキップ（{str(e_rev)[:60]}）→ 原本CSVから復元します")

    # ② Googleドライブ全体（『済』フォルダ・年別サブフォルダ含む）から直近 days_back 日の弥生CSV＋アマゾン月次CSVを取得
    cutoff_iso = (datetime.utcnow() - timedelta(days=int(days_back))).strftime("%Y-%m-%dT00:00:00Z")
    rec_yayoi_parts = []
    rec_amz_parts = []

    if service and folder_id:
        try:
            from googleapiclient.http import MediaIoBaseDownload
            y_items = []
            page_tok = None
            q_y = f"name contains 'yayoi_' and trashed = false and modifiedTime >= '{cutoff_iso}'"
            while True:
                kw = dict(
                    q=q_y, fields="nextPageToken, files(id, name, modifiedTime)",
                    orderBy="modifiedTime desc", pageSize=200,
                    supportsAllDrives=True, includeItemsFromAllDrives=True,
                )
                if page_tok:
                    kw["pageToken"] = page_tok
                r_y = service.files().list(**kw).execute()
                y_items.extend(r_y.get("files", []))
                page_tok = r_y.get("nextPageToken")
                if not page_tok or len(y_items) >= 400:
                    break

            existing_dt_src = set()
            if not merged_df.empty and "日付" in merged_df.columns and "_source_file" in merged_df.columns:
                existing_dt_src = set(zip(merged_df["日付"].fillna("").astype(str), merged_df["_source_file"].fillna("").astype(str)))

            seen_fid = set()
            dl_y_cnt = 0
            for it in y_items:
                fn = str(it.get("name", "")).strip()
                fid = it.get("id", "")
                if not fn.lower().endswith(".csv") or fid in seen_fid:
                    continue
                seen_fid.add(fid)
                # すでに日付・ファイル名で存在しているならスキップ判定（ただしmodifiedTimeの年で照合）
                m_y = re.search(r'yayoi_(\d{2})(\d{2})', fn, re.IGNORECASE)
                mod_y = int(str(it.get("modifiedTime", ""))[:4]) if str(it.get("modifiedTime", ""))[:4].isdigit() else _now_jst_safe().year
                if m_y:
                    mm_s, dd_s = m_y.group(1), m_y.group(2)
                    cand_dt = f"{mod_y}/{mm_s}/{dd_s}"
                    if (cand_dt, fn) in existing_dt_src:
                        continue
                try:
                    req_y = service.files().get_media(fileId=fid, supportsAllDrives=True)
                    fh_y = io.BytesIO()
                    dl_y = MediaIoBaseDownload(fh_y, req_y)
                    done_y = False
                    while not done_y:
                        _, done_y = dl_y.next_chunk()
                    fh_y.seek(0)
                    raw_d = _read_single_csv(fh_y, explicit_name=f"{mod_y}年/{fn}")
                    if raw_d is not None and not raw_d.empty:
                        raw_d["_source_file"] = fn
                        rec_yayoi_parts.append(_parse_raw_df_to_standard(raw_d))
                        dl_y_cnt += 1
                except Exception:
                    continue
            if dl_y_cnt > 0:
                logs.append(f"Googleドライブ（済フォルダ含む）から欠損弥生CSV **{dl_y_cnt}ファイル** を復元")

            # アマゾン売上（直下＋年フォルダ：2026年・2025年）から不足月のセラー売上CSVを復元
            amz_existing_yms = set(merged_df.loc[merged_df["得意先名"].astype(str) == "アマゾンセラー", "年月"].dropna().astype(str)) if (not merged_df.empty and "得意先名" in merged_df.columns and "年月" in merged_df.columns) else set()
            amz_dl_cnt = 0
            for amz_fid in _find_direct_subfolder_ids_global(service, folder_id, "アマゾン売上"):
                amz_scan_fids = [(amz_fid, "")]
                for ch in _list_drive_children_all_global(service, amz_fid):
                    if ch.get("mimeType") == "application/vnd.google-apps.folder":
                        cn = str(ch.get("name", "")).strip()
                        if re.match(r'^20\d{2}年?$', cn):
                            amz_scan_fids.append((ch["id"], cn))
                for sfid, y_prefix in amz_scan_fids:
                    for it in _list_drive_children_all_global(service, sfid):
                        if it.get("mimeType") == "application/vnd.google-apps.folder":
                            continue
                        sfn = str(it.get("name", "")).strip()
                        if not sfn.lower().endswith(".csv") or _is_amazon_ad_csv_name(sfn):
                            continue
                        if re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', sfn):
                            continue
                        virt_path = f"{y_prefix}/{sfn}" if y_prefix else sfn
                        yi, mi = _parse_ym_from_filename_or_override(virt_path)
                        ym_s = f"{yi}年{mi:02d}月"
                        if ym_s in amz_existing_yms:
                            continue
                        try:
                            req_a = service.files().get_media(fileId=it["id"], supportsAllDrives=True)
                            fh_a = io.BytesIO()
                            dl_a = MediaIoBaseDownload(fh_a, req_a)
                            done_a = False
                            while not done_a:
                                _, done_a = dl_a.next_chunk()
                            fh_a.seek(0)
                            ad_df = _read_amazon_seller_csv(fh_a, explicit_name=virt_path)
                            if ad_df is not None and not ad_df.empty:
                                rec_amz_parts.append(ad_df)
                                amz_existing_yms.add(ym_s)
                                amz_dl_cnt += 1
                        except Exception:
                            continue
            if amz_dl_cnt > 0:
                logs.append(f"アマゾン売上フォルダ（年別フォルダ含む）から欠損月次CSV **{amz_dl_cnt}ファイル** を復元")
        except Exception as e_csv:
            logs.append(f"ドライブCSVスキャン一部エラー: {str(e_csv)[:80]}")

    # ローカルGドライブ直結環境ならローカルのサブフォルダ（済など）からも補完
    if os.path.exists(BASE_SHARE):
        try:
            existing_dt_src = set(zip(merged_df["日付"].fillna("").astype(str), merged_df["_source_file"].fillna("").astype(str))) if (not merged_df.empty and "日付" in merged_df.columns and "_source_file" in merged_df.columns) else set()
            loc_cnt = 0
            cutoff_ts = time.time() - int(days_back) * 86400
            for lp in glob.glob(os.path.join(BASE_SHARE, "**", "yayoi_*.csv"), recursive=True):
                try:
                    if os.path.getmtime(lp) < cutoff_ts:
                        continue
                except Exception:
                    pass
                bn = os.path.basename(lp)
                raw_d = _read_single_csv(lp)
                if raw_d is not None and not raw_d.empty:
                    std_d = _parse_raw_df_to_standard(raw_d)
                    if not std_d.empty:
                        dt_v = str(std_d["日付"].iloc[0])
                        if (dt_v, bn) not in existing_dt_src:
                            rec_yayoi_parts.append(std_d)
                            existing_dt_src.add((dt_v, bn))
                            loc_cnt += 1
            if loc_cnt > 0:
                logs.append(f"ローカルGドライブ配下から欠損弥生CSV **{loc_cnt}ファイル** を復元")
        except Exception:
            pass

    if rec_yayoi_parts:
        y_add = pd.concat(rec_yayoi_parts, ignore_index=True)
        if not merged_df.empty:
            new_k = set(zip(y_add["日付"].astype(str), y_add["_source_file"].astype(str)))
            old_k = list(zip(merged_df["日付"].astype(str), merged_df["_source_file"].astype(str)))
            merged_df = merged_df[[k not in new_k for k in old_k]].copy()
        merged_df = pd.concat([merged_df, y_add], ignore_index=True)

    if rec_amz_parts:
        a_add = pd.concat(rec_amz_parts, ignore_index=True)
        if not merged_df.empty:
            a_yms = set(a_add["年月"].dropna().unique())
            merged_df = merged_df[~((merged_df["得意先名"] == "アマゾンセラー") & (merged_df["年月"].isin(a_yms)))].copy()
        merged_df = pd.concat([merged_df, a_add], ignore_index=True)

    if merged_df.empty:
        return False, "復元できるデータが見つかりませんでした。"

    merged_df, _ = _dedupe_amazon_seller_monthly(merged_df)
    ensure_cost_master()
    ensure_jan_master()
    name_lookup = dict(jan_title_dict or {})
    valid_names = merged_df[(merged_df["商品名"].notna()) & (merged_df["商品名"].astype(str) != merged_df["商品コード"].astype(str)) & (merged_df["商品名"].astype(str).str.strip() != "")]
    if not valid_names.empty:
        name_lookup.update(valid_names.drop_duplicates("商品コード").set_index("商品コード")["商品名"].to_dict())
    merged_df = finalize_sales_df(merged_df, cost_master_dict, name_lookup)

    after_rows = len(merged_df)
    if after_rows < before_rows:
        return False, f"安全のため保存を中止しました（現在 {before_rows:,}行 ＞ 復元候補 {after_rows:,}行）。"

    save_parquet_and_sync(merged_df, CACHE_FILE, "sales_cache.parquet", allow_shrink=True)
    clear_all_app_caches()

    # 2026年11月・12月の復元後の日付範囲を診断表示
    ym_diag = []
    for chk_ym in ("2026年11月", "2026年12月"):
        sub_c = merged_df[(merged_df["年月"] == chk_ym) & (merged_df["得意先名"] != "アマゾンセラー")]
        if not sub_c.empty:
            ym_diag.append(f"{chk_ym}弥生: {sub_c['日付'].min()}〜{sub_c['日付'].max()} ({len(sub_c):,}行)")
    summary = f"✅ 復旧完了：{before_rows:,}行 ➔ **{after_rows:,}行**（+{after_rows - before_rows:,}行）｜" + " ／ ".join(logs or ["変更なし"])
    if ym_diag:
        summary += " ｜ " + " / ".join(ym_diag)
    return True, summary

_gdrive_ok = sync_all_from_gdrive(force=False)

# ========================================================
# ★ 在庫・確保数・発注検討表 データ読込エンジン
# ========================================================
def get_inventory_files_info():
    p_ao, m_ao = find_file_multidir("*ロジザード在庫*青山*.csv")
    p_ng, m_ng = find_file_multidir("*ロジザード在庫*名古屋*.csv")
    p_kk, m_kk = find_file_multidir("*在庫確保*.xls*")
    p_hc, m_hc = find_file_multidir("*発注検討表*.xls*")
    if (not p_kk or not os.path.exists(p_kk)) and "_direct_fetch_core_file_from_gdrive" in globals():
        p_kk, m_kk = _direct_fetch_core_file_from_gdrive("在庫確保", "在庫確保.xlsx")
    if (not p_hc or not os.path.exists(p_hc)) and "_direct_fetch_core_file_from_gdrive" in globals():
        p_hc, m_hc = _direct_fetch_core_file_from_gdrive("発注検討", "発注検討表.xlsx")
    return (p_ao, m_ao), (p_ng, m_ng), (p_kk, m_kk), (p_hc, m_hc)

_LAST_INV_LOAD_DIAG = ""


def _fetch_drive_file_bytes_direct(keyword, exact_name):
    if os.path.exists(BASE_SHARE):
        return None, "", "local_share"
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaIoBaseDownload
        folder_id = str(st.secrets.get("folder_id", "")).strip()
        raw_json = st.secrets.get("gcp_service_account_json", "")
        if not folder_id:
            return None, "", "no_folder_id"
        if raw_json:
            info = json.loads(raw_json, strict=False)
        elif "gcp_service_account" in st.secrets:
            info = dict(st.secrets["gcp_service_account"])
        else:
            return None, "", "no_sa"
        creds = service_account.Credentials.from_service_account_info(
            info, scopes=["https://www.googleapis.com/auth/drive.readonly"]
        )
        service = build("drive", "v3", credentials=creds, cache_discovery=False)
        esc_kw = keyword.replace("'", "\\'")
        q = f"'{folder_id}' in parents and name contains '{esc_kw}' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, mimeType, modifiedTime, shortcutDetails)",
            orderBy="modifiedTime desc",
            pageSize=20,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        files = [f for f in res.get("files", []) if f.get("mimeType") != "application/vnd.google-apps.folder"]
        if not files:
            return None, "", f"not_found:{keyword}"
        picked = next((f for f in files if f.get("name") == exact_name), files[0])
        fid = picked["id"]
        mtype = picked.get("mimeType", "")
        if mtype == "application/vnd.google-apps.shortcut":
            sc = picked.get("shortcutDetails") or {}
            if sc.get("targetId"):
                fid = sc["targetId"]
                mtype = sc.get("targetMimeType", mtype)
        buf = io.BytesIO()
        if mtype == "application/vnd.google-apps.spreadsheet":
            req = service.files().export_media(
                fileId=fid,
                mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        else:
            req = service.files().get_media(fileId=fid, supportsAllDrives=True)
        dl = MediaIoBaseDownload(buf, req)
        done = False
        while not done:
            _, done = dl.next_chunk()
        raw = buf.getvalue()
        if not raw:
            return None, picked.get("name", ""), "empty_bytes"
        try:
            os.makedirs(GDRIVE_SYNC_DIR, exist_ok=True)
            tp = os.path.join(GDRIVE_SYNC_DIR, exact_name)
            with open(tp + ".part", "wb") as wf:
                wf.write(raw)
            os.replace(tp + ".part", tp)
        except Exception:
            pass
        return raw, picked.get("name", ""), ""
    except Exception as _ex:
        return None, "", f"{type(_ex).__name__}:{_ex}"


def _strip_xlsx_filters_bytes(raw_bytes):
    if not raw_bytes:
        return None
    try:
        import zipfile
        out = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                    txt = data.decode("utf-8", errors="ignore")
                    txt = re.sub(r"<autoFilter\b[^>]*>.*?</autoFilter>", "", txt, flags=re.S)
                    txt = re.sub(r"<autoFilter\b[^>]*/>", "", txt)
                    data = txt.encode("utf-8")
                zout.writestr(item, data)
        return out.getvalue()
    except Exception:
        return raw_bytes


def _safe_clean_xlsx_bytes(path):
    try:
        import zipfile, io, re
        with open(path, "rb") as _fp:
            raw = _fp.read()
        out = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(raw), "r") as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                    txt = data.decode("utf-8", errors="ignore")
                    txt = re.sub(r"<autoFilter\b[^>]*>.*?</autoFilter>", "", txt, flags=re.S)
                    txt = re.sub(r"<autoFilter\b[^>]*/>", "", txt)
                    data = txt.encode("utf-8")
                zout.writestr(item, data)
        return out.getvalue()
    except Exception:
        try:
            with open(path, "rb") as _fp2:
                return _fp2.read()
        except Exception:
            return None


def _safe_open_xlsx_no_filters(path):
    b = _safe_clean_xlsx_bytes(path)
    return io.BytesIO(b) if b else path


@st.cache_data(ttl=900, show_spinner=False)
def _direct_fetch_core_file_from_gdrive(keyword, exact_name):
    if os.path.exists(BASE_SHARE):
        return None, 0
    try:
        service, folder_id = get_gdrive_service_and_folder(timeout_sec=25)
        if not service or not folder_id:
            return None, 0
        esc_kw = keyword.replace("'", "\\'")
        q = f"'{folder_id}' in parents and name contains '{esc_kw}' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, mimeType, modifiedTime, shortcutDetails)",
            orderBy="modifiedTime desc",
            pageSize=20,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute()
        files = [f for f in res.get("files", []) if f.get("mimeType") != "application/vnd.google-apps.folder"]
        if not files:
            return None, 0
        picked = next((f for f in files if f.get("name") == exact_name), files[0])
        fid = picked["id"]
        mtype = picked.get("mimeType", "")
        mtime = picked.get("modifiedTime", "")
        if mtype == "application/vnd.google-apps.shortcut":
            sc = picked.get("shortcutDetails") or {}
            if sc.get("targetId"):
                fid = sc["targetId"]
                mtype = sc.get("targetMimeType", mtype)
        is_gsheet = (mtype == "application/vnd.google-apps.spreadsheet")
        os.makedirs(GDRIVE_SYNC_DIR, exist_ok=True)
        target_path = os.path.join(GDRIVE_SYNC_DIR, exact_name)
        _download_gdrive_file_atomic(service, fid, target_path, copy_to_base=True, is_gsheet=is_gsheet, drive_mtime=mtime)
        if os.path.exists(target_path):
            return target_path, os.path.getmtime(target_path)
    except Exception:
        pass
    return None, 0


def _get_b2b_cache_file_info():
    cands = [
        os.path.join(BASE_SHARE, "b2b_orders_cache.json"),
        os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json"),
        os.path.join(BASE_DIR, "b2b_orders_cache.json"),
    ]
    best_p, best_mt, best_sz = None, 0.0, 0
    for cp in cands:
        if cp and os.path.exists(cp):
            try:
                mt = os.path.getmtime(cp)
                if mt > best_mt:
                    best_mt, best_p, best_sz = mt, cp, os.path.getsize(cp)
            except Exception:
                pass
    return best_p, round(best_mt, 1), best_sz


@st.cache_data(show_spinner=False, max_entries=2)
def _extract_smaregi_kakuho_rows_fast(b2b_path, b2b_mtime, b2b_size, c2s_items=()):
    """b2b_orders_cache.json からスマレジ「在庫確保(ID=17)」明細を共通純粋関数で正確に抽出する"""
    if not b2b_path or not os.path.exists(b2b_path):
        return []
    try:
        with open(b2b_path, "r", encoding="utf-8") as fp:
            data = json.load(fp)
    except Exception:
        return []
    orders_map = data.get("orders_map") if isinstance(data, dict) else {}
    c2s_map = dict(c2s_items) if c2s_items else None
    return extract_smaregi_kakuho_rows(orders_map, style="standard", cust_to_staff_map=c2s_map)


def _overlay_smaregi_kakuho_on_masters(base_map, base_df, hacchu_map, b2b_info, cust_to_staff_map=None):
    if not b2b_info or not b2b_info[0]:
        return base_map, base_df
    c2s_items = tuple(sorted((str(k), str(v)) for k, v in (cust_to_staff_map or {}).items() if k and v))
    sm_rows = _extract_smaregi_kakuho_rows_fast(b2b_info[0], b2b_info[1], b2b_info[2], c2s_items=c2s_items)
    if not sm_rows:
        return base_map, base_df
    out_map = dict(base_map or {})
    hm = hacchu_map or {}
    for row in sm_rows:
        sku = row["商品コード"]
        qty = int(row["確保残数"])
        if sku not in out_map:
            seed = int(hm.get(sku, {}).get("sheet_yayoi_res", 0) or 0)
            out_map[sku] = seed + qty
        else:
            out_map[sku] = int(out_map[sku]) + qty
    sm_df = pd.DataFrame(sm_rows)
    if base_df is not None and not base_df.empty:
        out_df = pd.concat([base_df, sm_df], ignore_index=True)
    else:
        out_df = sm_df
    return out_map, out_df


@st.cache_resource(show_spinner=False, max_entries=1)
def load_inventory_and_order_data(ao_info, ng_info, kk_info, hc_info, b2b_info=None):
    global _LAST_INV_LOAD_DIAG
    diag_parts = []
    logi_map = {}
    for p, _ in [ao_info, ng_info]:
        if p and os.path.exists(p):
            for enc in ["cp932", "shift_jis", "utf-8-sig", "utf-8"]:
                try:
                    ldf = pd.read_csv(p, encoding=enc, low_memory=False)
                    if "商品ID" not in ldf.columns:
                        continue
                    parse_logizard_dataframe_into_map(ldf, logi_map)
                    break
                except Exception:
                    continue

    kakuho_sum_map = {}
    kakuho_details_list = []

    def _parse_kakuho_from_bytes(raw_b, tag):
        if not raw_b:
            return False, f"{tag}:no_bytes"
        try:
            cb = _strip_xlsx_filters_bytes(raw_b)
            raw_k = pd.read_excel(io.BytesIO(cb), header=None, engine="openpyxl")
            h_idx = 3
            for i in range(min(20, len(raw_k))):
                row_vals = [str(x).strip() for x in raw_k.iloc[i].values if pd.notna(x)]
                if ("商品コード" in row_vals or "品番" in row_vals) and (
                    "受注残数" in row_vals or "得意先名" in row_vals or "数量" in row_vals
                ):
                    h_idx = i
                    break
            kdf = pd.read_excel(io.BytesIO(cb), header=h_idx, engine="openpyxl")
            cols_s = [str(c).strip() for c in kdf.columns]
            c_sku = next((orig for orig, cs in zip(kdf.columns, cols_s) if cs in ("商品コード", "品番", "型番")), None)
            c_rem = next((orig for orig, cs in zip(kdf.columns, cols_s) if cs in ("受注残数", "確保数", "残数")), None)
            c_qty = next((orig for orig, cs in zip(kdf.columns, cols_s) if cs == "数量"), None)
            if c_sku is None:
                return False, f"{tag}:no_sku_col(h={h_idx},cols={cols_s[:6]})"
            added = 0
            for _, r in kdf.iterrows():
                sku = clean_code_str(r.get(c_sku, ""))
                if not sku or sku in ("nan", "None", ""):
                    continue
                rem_qty = int(clean_num(r.get(c_rem, r.get(c_qty, 0)) if c_rem else r.get(c_qty, 0)))
                q_alt = int(clean_num(r.get(c_qty, 0))) if c_qty else 0
                if rem_qty == 0 and q_alt == 0:
                    continue
                kakuho_sum_map[sku] = kakuho_sum_map.get(sku, 0) + rem_qty
                dt_v = r.get("受注日")
                dt_ts = pd.to_datetime(dt_v, errors="coerce") if pd.notna(dt_v) else pd.NaT
                dt_str = dt_ts.strftime("%Y/%m/%d") if pd.notna(dt_ts) else (str(dt_v).strip() if pd.notna(dt_v) else "")
                due_v = r.get("納入期日")
                due_ts = pd.to_datetime(due_v, errors="coerce") if pd.notna(due_v) else pd.NaT
                due_str = due_ts.strftime("%Y/%m/%d") if pd.notna(due_ts) else (str(due_v).strip() if pd.notna(due_v) else "")
                kakuho_details_list.append({
                    "商品コード": sku,
                    "商品名": str(r.get("商品名/摘要", "")).strip() if pd.notna(r.get("商品名/摘要")) else "",
                    "受注日": dt_str,
                    "受注番号": clean_code_str(r.get("受注番号", "")),
                    "得意先名": str(r.get("得意先名", "")).strip() if pd.notna(r.get("得意先名")) else "",
                    "担当者": str(r.get("担当者名", "")).strip() if pd.notna(r.get("担当者名")) else "",
                    "倉庫": str(r.get("倉庫名", "")).strip() if pd.notna(r.get("倉庫名")) else "",
                    "確保残数": rem_qty,
                    "納入期日": due_str,
                    "備考": str(r.get("備考", "")).strip() if pd.notna(r.get("備考")) else "",
                })
                added += 1
            return added > 0, f"{tag}:ok({added})"
        except Exception as _ek:
            return False, f"{tag}:err({type(_ek).__name__}:{_ek})"

    p_kk, _ = kk_info
    kk_ok = False
    if p_kk and os.path.exists(p_kk):
        try:
            with open(p_kk, "rb") as _fk:
                _b_kk = _fk.read()
            kk_ok, _m_kk = _parse_kakuho_from_bytes(_b_kk, f"local_kk({os.path.basename(p_kk)},{len(_b_kk)}B)")
            diag_parts.append(_m_kk)
        except Exception as _ek0:
            diag_parts.append(f"local_kk_open_err:{_ek0}")
    else:
        diag_parts.append(f"local_kk:missing({p_kk})")

    if not kk_ok and not os.path.exists(BASE_SHARE):
        _d_kk_b, _d_kk_nm, _d_kk_err = _fetch_drive_file_bytes_direct("在庫確保", "在庫確保.xlsx")
        if _d_kk_b:
            kk_ok, _m_kk2 = _parse_kakuho_from_bytes(_d_kk_b, f"drive_kk({_d_kk_nm},{len(_d_kk_b)}B)")
            diag_parts.append(_m_kk2)
        else:
            diag_parts.append(f"drive_kk_fail:{_d_kk_err}")

    hacchu_map = {}

    def _parse_hacchu_from_bytes(raw_b, tag):
        if not raw_b:
            return False, f"{tag}:no_bytes"
        try:
            cb = _strip_xlsx_filters_bytes(raw_b)
            hdf = pd.read_excel(io.BytesIO(cb), engine="openpyxl")
            if "品番" not in [str(c).strip() for c in hdf.columns]:
                raw_h = pd.read_excel(io.BytesIO(cb), header=None, engine="openpyxl")
                hi_h = 0
                for ii in range(min(15, len(raw_h))):
                    rv = [str(x).strip() for x in raw_h.iloc[ii].values if pd.notna(x)]
                    if "品番" in rv or "商品センター" in rv:
                        hi_h = ii
                        break
                hdf = pd.read_excel(io.BytesIO(cb), header=hi_h, engine="openpyxl")
            if not kakuho_details_list:
                try:
                    _xls_hc = pd.ExcelFile(io.BytesIO(cb), engine="openpyxl")
                    _kk_sh = next((s for s in _xls_hc.sheet_names if "確保" in str(s)), None)
                    if _kk_sh:
                        _rk2 = pd.read_excel(_xls_hc, sheet_name=_kk_sh, header=None)
                        _hi2 = 0
                        for _ii in range(min(20, len(_rk2))):
                            _rv2 = [str(x).strip() for x in _rk2.iloc[_ii].values if pd.notna(x)]
                            if "商品コード" in _rv2 or "受注残数" in _rv2:
                                _hi2 = _ii
                                break
                        _kdf2 = pd.read_excel(_xls_hc, sheet_name=_kk_sh, header=_hi2)
                        for _, _r2 in _kdf2.iterrows():
                            _sk2 = clean_code_str(_r2.get("商品コード", ""))
                            if not _sk2 or _sk2 in ("nan", "None", ""):
                                continue
                            _rq2 = int(clean_num(_r2.get("受注残数", _r2.get("数量", 0))))
                            if _rq2 == 0:
                                continue
                            kakuho_sum_map[_sk2] = kakuho_sum_map.get(_sk2, 0) + _rq2
                            kakuho_details_list.append({
                                "商品コード": _sk2,
                                "商品名": str(_r2.get("商品名/摘要", "")).strip() if pd.notna(_r2.get("商品名/摘要")) else "",
                                "受注日": str(_r2.get("受注日", "")).strip()[:10] if pd.notna(_r2.get("受注日")) else "",
                                "受注番号": clean_code_str(_r2.get("受注番号", "")),
                                "得意先名": str(_r2.get("得意先名", "")).strip() if pd.notna(_r2.get("得意先名")) else "",
                                "担当者": str(_r2.get("担当者名", "")).strip() if pd.notna(_r2.get("担当者名")) else "",
                                "倉庫": str(_r2.get("倉庫名", "")).strip() if pd.notna(_r2.get("倉庫名")) else "",
                                "確保残数": _rq2,
                                "納入期日": str(_r2.get("納入期日", "")).strip()[:10] if pd.notna(_r2.get("納入期日")) else "",
                                "備考": str(_r2.get("備考", "")).strip() if pd.notna(_r2.get("備考")) else "",
                            })
                except Exception:
                    pass
            c_o = next((c for c in hdf.columns if "発注点" in str(c) and "5ヶ月" in str(c)), None)
            c_o1 = next((c for c in hdf.columns if "1課" in str(c) and "発注点" in str(c)), None)
            c_o2 = next((c for c in hdf.columns if "2課" in str(c) and "発注点" in str(c)), None)
            if c_o is None and c_o1 is None:
                c_o = next((c for c in hdf.columns if "発注点" in str(c)), None)
            c_safe = next((c for c in hdf.columns if "安全在庫" in str(c)), None)
            c_r = next((c for c in hdf.columns if "在庫数" in str(c) and "ロジザード" in str(c)), None)
            c_s = next((c for c in hdf.columns if "入荷予定" in str(c) and "日" not in str(c)), None)
            c_u = next((c for c in hdf.columns if "入荷予定日" in str(c)), None)
            c_v = next((c for c in hdf.columns if "在庫確保" in str(c) and "ロジザード" in str(c)), None)
            c_w = next((c for c in hdf.columns if "在庫確保" in str(c) and "弥生" in str(c)), None)
            c_y = next((c for c in hdf.columns if "丸藤" in str(c)), None)
            c_ac = next((c for c in hdf.columns if "ﾘﾝﾍﾞﾙ" in str(c) or "リンベル" in str(c)), None)
            c_ad = next((c for c in hdf.columns if "前回決定事項" in str(c)), None)
            c_ae = next((c for c in hdf.columns if str(c).strip() == "決定事項"), None)
            c_l = next((c for c in hdf.columns if "77期" in str(c)), None)
            c_sku_h = next((c for c in hdf.columns if str(c).strip() == "品番"), None)
            if c_sku_h is None:
                return False, f"{tag}:no_hinban_col({[str(c) for c in hdf.columns][:6]})"
            added_h = 0
            for _, r in hdf.iterrows():
                sku = clean_code_str(r.get(c_sku_h, ""))
                if not sku or sku in ("nan", "None", ""):
                    continue
                if c_o is not None:
                    op_val = round(clean_num(r.get(c_o, 0)), 1)
                else:
                    op_val = round(clean_num(r.get(c_o1, 0)) + (clean_num(r.get(c_o2, 0)) if c_o2 else 0), 1)
                hacchu_map[sku] = {
                    "center": str(r.get("商品センター", "")).strip() if pd.notna(r.get("商品センター")) else "",
                    "category": str(r.get("商品区分", "")).strip() if pd.notna(r.get("商品区分")) else "",
                    "color": str(r.get("カラー", "")).strip() if pd.notna(r.get("カラー")) else "",
                    "discontinued": str(r.get("処分品", "")).strip() if pd.notna(r.get("処分品")) else "",
                    "order_point": op_val,
                    "safety_stock": int(clean_num(r.get(c_safe, 0))) if c_safe else 0,
                    "sheet_logi_stock": int(clean_num(r.get(c_r, 0))) if c_r else 0,
                    "sheet_incoming": int(clean_num(r.get(c_s, 0))) if c_s else 0,
                    "incoming_date": str(r.get(c_u, "")).strip() if (c_u and pd.notna(r.get(c_u))) else "",
                    "sheet_logi_res": int(clean_num(r.get(c_v, 0))) if c_v else 0,
                    "sheet_yayoi_res": int(clean_num(r.get(c_w, 0))) if c_w else 0,
                    "marufuji_res": int(clean_num(r.get(c_y, 0))) if c_y else 0,
                    "ringbell_res": int(clean_num(r.get(c_ac, 0))) if c_ac else 0,
                    "prev_note": str(r.get(c_ad, "")).strip() if (c_ad and pd.notna(r.get(c_ad))) else "",
                    "decision": str(r.get(c_ae, "")).strip() if (c_ae and pd.notna(r.get(c_ae))) else "",
                    "term77_qty": int(clean_num(r.get(c_l, 0))) if c_l else 0,
                }
                added_h += 1
            return added_h > 0, f"{tag}:ok({added_h})"
        except Exception as _eh:
            return False, f"{tag}:err({type(_eh).__name__}:{_eh})"

    p_hc, _ = hc_info
    hc_ok = False
    if p_hc and os.path.exists(p_hc):
        try:
            with open(p_hc, "rb") as _fh:
                _b_hc = _fh.read()
            hc_ok, _m_hc = _parse_hacchu_from_bytes(_b_hc, f"local_hc({os.path.basename(p_hc)},{len(_b_hc)}B)")
            diag_parts.append(_m_hc)
        except Exception as _eh0:
            diag_parts.append(f"local_hc_open_err:{_eh0}")
    else:
        diag_parts.append(f"local_hc:missing({p_hc})")

    if not hc_ok and not os.path.exists(BASE_SHARE):
        _d_hc_b, _d_hc_nm, _d_hc_err = _fetch_drive_file_bytes_direct("発注検討", "発注検討表.xlsx")
        if _d_hc_b:
            hc_ok, _m_hc2 = _parse_hacchu_from_bytes(_d_hc_b, f"drive_hc({_d_hc_nm},{len(_d_hc_b)}B)")
            diag_parts.append(_m_hc2)
        else:
            diag_parts.append(f"drive_hc_fail:{_d_hc_err}")

    _LAST_INV_LOAD_DIAG = " | ".join(diag_parts)
    _kdf = pd.DataFrame(kakuho_details_list)
    if not _kdf.empty and "商品コード" in _kdf.columns:
        _kdf = _kdf[_kdf["商品コード"].astype(str).str.strip() != ""]
    return logi_map, kakuho_sum_map, _kdf, hacchu_map


def get_target_file_info():
    return find_file_multidir("*今期目標*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_staff_target_master(file_path, file_mtime):
    targets = {k: dict(v) for k, v in DEFAULT_STAFF_TARGETS.items()}
    if file_path and os.path.exists(file_path):
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            ws = wb.active
            col_to_month = {3: 7, 4: 8, 5: 9, 6: 10, 7: 11, 8: 12, 10: 1, 11: 2, 12: 3, 13: 4, 14: 5, 15: 6}
            curr_person = None
            for r in range(1, ws.max_row + 1):
                p = ws.cell(row=r, column=1).value
                if p is not None and str(p).strip() != "":
                    curr_person = normalize_target_staff_name(str(p).strip())
                metric = str(ws.cell(row=r, column=2).value or "").strip()
                if curr_person and metric == "今期目標":
                    m_dict = {}
                    for c_idx, m_num in col_to_month.items():
                        v = ws.cell(row=r, column=c_idx).value
                        try: m_dict[m_num] = int(float(v) * 1000) if v is not None else 0
                        except Exception: m_dict[m_num] = 0
                    v_h1 = ws.cell(row=r, column=9).value
                    v_h2 = ws.cell(row=r, column=16).value
                    v_fy = ws.cell(row=r, column=17).value
                    try: h1_val = int(float(v_h1) * 1000) if v_h1 is not None else sum(m_dict[m] for m in [7,8,9,10,11,12])
                    except Exception: h1_val = sum(m_dict[m] for m in [7,8,9,10,11,12])
                    try: h2_val = int(float(v_h2) * 1000) if v_h2 is not None else sum(m_dict[m] for m in [1,2,3,4,5,6])
                    except Exception: h2_val = sum(m_dict[m] for m in [1,2,3,4,5,6])
                    try: fy_val = int(float(v_fy) * 1000) if v_fy is not None else (h1_val + h2_val)
                    except Exception: fy_val = h1_val + h2_val
                    targets[curr_person] = {"monthly": m_dict, "h1": h1_val, "h2": h2_val, "annual": fy_val}
        except Exception:
            pass
    return targets

# ========================================================
# ★ 👑 order_r（マスター）.xlsx 一括高速読込エンジン（重複完全排除・決定版）
# ========================================================
_LAST_ORDER_R_ERR = ""
_ORDER_R_DIRECT_FETCH_COOLDOWN_SEC = 60.0

@st.cache_resource(show_spinner=False)
def _get_order_r_diag_state():
    """リランをまたいで order_r（マスター）.xlsx の検出・読込診断情報を保持する共有辞書"""
    return {"err": "", "path": "", "size": 0, "sheets": [], "engine": "", "fetch_ts": 0.0}

def _direct_fetch_order_r_from_gdrive(force=False):
    """クラウド環境で order_r（マスター）.xlsx がローカルキャッシュに見つからない場合、Googleドライブから直接取得して保存する"""
    global _LAST_ORDER_R_ERR
    if LOCAL_MEETING_MODE or os.path.exists(BASE_SHARE):
        return None, 0
    diag = _get_order_r_diag_state()
    now_t = time.time()
    if (not force) and diag.get("fetch_ts") and (now_t - float(diag["fetch_ts"])) < _ORDER_R_DIRECT_FETCH_COOLDOWN_SEC:
        return None, 0
    diag["fetch_ts"] = now_t
    last_err = ""
    for kw in ("order_r", "マスター"):
        raw_b, picked_nm, err_s = _fetch_drive_file_bytes_direct(kw, "order_r（マスター）.xlsx")
        if raw_b:
            tp = os.path.join(GDRIVE_SYNC_DIR, "order_r（マスター）.xlsx")
            if os.path.exists(tp):
                _LAST_ORDER_R_ERR = ""
                diag["err"] = ""
                diag["path"] = tp
                try:
                    diag["size"] = os.path.getsize(tp)
                except Exception:
                    diag["size"] = len(raw_b)
                try:
                    find_file_multidir.clear()
                except Exception:
                    pass
                try:
                    _load_order_r_all_sheets.clear()
                except Exception:
                    pass
                try:
                    return tp, os.path.getmtime(tp)
                except Exception:
                    return tp, time.time()
        elif err_s:
            last_err = f"{kw}:{err_s}"
    if last_err:
        _LAST_ORDER_R_ERR = f"Drive直接取得失敗({last_err})"
        diag["err"] = _LAST_ORDER_R_ERR
    return None, 0

def get_order_r_master_info():
    # まず order_r を含むファイルを最優先で探す（無関係な別 *マスター*.xlsx を先に掴まない）
    for pat in ["*order_r*マスター*.xls*", "*order_r*.xls*"]:
        p, m = find_file_multidir(pat)
        if p:
            return p, m
    p_dl, m_dl = _direct_fetch_order_r_from_gdrive()
    if p_dl:
        return p_dl, m_dl
    p_fb, m_fb = find_file_multidir("*マスター*.xls*")
    if p_fb:
        return p_fb, m_fb
    return None, 0

def _extract_jan_13digits(*texts):
    for val in texts:
        if pd.isna(val):
            continue
        s = str(val).strip()
        if not s or s.lower() == "nan":
            continue
        try:
            f_val = float(s)
            if f_val >= 1e11:
                i_str = str(int(round(f_val)))
                if len(i_str) in (12, 13):
                    return i_str
        except Exception:
            pass
        m = re.search(r'(?<!\d)(\d{13}|\d{12})(?!\d)', s)
        if m:
            return m.group(1)
    return ""

EST_RANK_MULTIPLIERS = {
    "0.9倍": 0.90, "1.05倍": 1.05, "1.07倍": 1.07,
    "1.1倍": 1.10, "1.15倍": 1.15, "1.2倍": 1.20, "1.25倍": 1.25,
    "1.3倍": 1.30, "1.35倍": 1.35, "1.4倍": 1.40, "1.45倍": 1.45, "1.5倍": 1.50,
}

def _norm_comp_key_strict(val):
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    s = unicodedata.normalize("NFKC", str(val)).strip()
    if not s or s.lower() in ("nan", "none", "#n/a"):
        return ""
    return re.sub(r'[\s\u3000\xa0]+', '', s)

def _normalize_cust_rank_label(raw_val, extra_valid_ranks=None):
    """注文者会社名の『加盟店ランク』文字列（例: '1.1', '1.10', '1:1.1倍', '1.1倍'）を標準ランク名へ正規化する。未登録・無効値は空文字を返す。"""
    if raw_val is None or (isinstance(raw_val, float) and math.isnan(raw_val)):
        return ""
    s = unicodedata.normalize("NFKC", str(raw_val)).strip()
    if not s or s.lower() in ("nan", "none", "-", "—", "なし", "無し", "未設定", "登録なし", "登録無し", "通常", "一般", "標準", "ロット単価", "0"):
        return ""
    if ":" in s:
        s = s.rsplit(":", 1)[-1].strip()
    if not s:
        return ""
    if s in EST_RANK_MULTIPLIERS:
        return s
    if extra_valid_ranks and s in extra_valid_ranks:
        return s
    m = re.search(r'(\d+\.\d+|\d+\s*倍)', s)
    if m:
        num_s = re.sub(r'[^\d.]', '', m.group(1))
        try:
            f_val = float(num_s)
            cand = f"{f_val:g}倍"
            if cand in EST_RANK_MULTIPLIERS:
                return cand
            if extra_valid_ranks and cand in extra_valid_ranks:
                return cand
        except Exception:
            pass
    return ""

class _CalamineBookAdapter:
    """python-calamine を openpyxl read_only 互換インターフェースで扱う軽量アダプタ"""
    def __init__(self, path):
        from python_calamine import CalamineWorkbook
        self._wb = CalamineWorkbook.from_path(path)
        self.sheetnames = list(self._wb.sheet_names)

    def _read_calamine_rows(self, sheet_name):
        all_rows = self._wb.get_sheet_by_name(sheet_name).to_python()
        if not all_rows:
            return [], []
        header = all_rows[0]
        cols = [("" if c is None else str(c).strip()) for c in header]
        return cols, all_rows[1:]

    def close(self):
        try:
            self._wb.close()
        except Exception:
            pass

def _fast_read_xlsx_sheet_rows(wb, sheet_name):
    """openpyxl read_only / calamine モードで1シートの全行をリストで高速取得（ヘッダ＋データ行）"""
    if hasattr(wb, "_read_calamine_rows"):
        return wb._read_calamine_rows(sheet_name)
    ws = wb[sheet_name]
    it = ws.iter_rows(values_only=True)
    header = next(it, None)
    if header is None:
        return [], []
    cols = [("" if c is None else str(c).strip()) for c in header]
    rows = list(it)
    return cols, rows

def _build_order_r_parsed_dict(master_path, prefer_calamine=False):
    res = {
        "cost_dict": {}, "cust_sku_map": {}, "cust_sku_counts": {}, "default_min_map": {},
        "sku_meta": {}, "grp_map": {}, "rank_df": pd.DataFrame(), "rank_price_map": {},
        "jan_dict": {}, "full_title_dict": {}, "raw_title_dict": {}, "std_price_dict": {},
        "select_spec_dict": {},
        "customer_df": pd.DataFrame(), "cust_options": ["（手動入力）"],
        "cust_lookup": {}, "cust_lookup_norm": {}, "cust_rank_map": {},
    }

    def _cell(row, idx):
        return row[idx] if idx < len(row) else None

    def _clean_s(val):
        if val is None or (isinstance(val, float) and math.isnan(val)):
            return ""
        s = str(val).strip()
        return "" if s.lower() in ("nan", "none") else s

    def _raw_spec_s(val):
        """selectシートの横軸・縦軸選択肢文字列をスマレジマスタ完全一致のまま保持（内部スペース等を改変しない）"""
        if val is None or (isinstance(val, float) and math.isnan(val)):
            return ""
        s = str(val).replace("_x000D_", "").replace("\r", "").replace("\n", "")
        return "" if s.strip().lower() in ("", "nan", "none") else s

    def _col_idx(cols, candidates, fallback=None):
        for cand in candidates:
            for i, c in enumerate(cols):
                if c == cand:
                    return i
        for cand in candidates:
            for i, c in enumerate(cols):
                if cand in c:
                    return i
        return fallback

    use_openpyxl_ro = prefer_calamine or str(master_path).lower().endswith((".xlsx", ".xlsm"))
    if use_openpyxl_ro:
        wb = _CalamineBookAdapter(master_path) if prefer_calamine else openpyxl.load_workbook(master_path, read_only=True, data_only=True)
        try:
            s_names = wb.sheetnames
            res["_sheet_names"] = list(s_names)

            if "新原価" in s_names:
                _, rows = _fast_read_xlsx_sheet_rows(wb, "新原価")
                for r in rows:
                    sk = clean_code_str(_cell(r, 0))
                    if not sk:
                        continue
                    co = clean_num(_cell(r, 1))
                    if co > 0:
                        res["cost_dict"][sk] = co
                    min_p = int(clean_num(_cell(r, 3)))
                    if 50 <= min_p < 90000:
                        res["default_min_map"][sk] = min_p

            if "加盟店価格" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "加盟店価格")
                if len(cols) >= 14:
                    seen_comp_skus = {}
                    for r in rows:
                        sku_mgmt = clean_code_str(_cell(r, 3))
                        sku_num = clean_code_str(_cell(r, 4))
                        if not sku_mgmt and not sku_num:
                            continue
                        skus = (sku_mgmt,) if (sku_mgmt and sku_mgmt == sku_num) else tuple(s for s in (sku_mgmt, sku_num) if s)
                        v_spec_p = _cell(r, 1)
                        v_pid_p = _cell(r, 2)
                        if sku_num and sku_num not in res["sku_meta"] and (
                            (v_spec_p is not None and str(v_spec_p).strip() != "")
                            or (v_pid_p is not None and str(v_pid_p).strip() != "")
                        ):
                            res["sku_meta"][sku_num] = {
                                "商品規格ID": int(clean_num(v_spec_p)) if (v_spec_p is not None and str(v_spec_p).strip() != "") else "",
                                "商品ID": int(clean_num(v_pid_p)) if (v_pid_p is not None and str(v_pid_p).strip() != "") else "",
                                "商品管理番号": sku_mgmt or sku_num,
                                "商品番号": sku_num,
                            }
                        j_price = int(clean_num(_cell(r, 9)))
                        n_min_price = int(clean_num(_cell(r, 13)))
                        m_comp = _clean_s(_cell(r, 12))
                        if m_comp == "#N/A":
                            m_comp = ""
                        norm_comp = re.sub(r'[\s\u3000\xa0]+', '', m_comp) if m_comp else ""
                        norm_nfkc = _norm_comp_key_strict(m_comp) if m_comp else ""
                        for s in skus:
                            if 50 <= n_min_price < 90000:
                                res["default_min_map"][s] = n_min_price
                            if m_comp and 50 <= j_price < 90000:
                                res["cust_sku_map"][(m_comp, s)] = j_price
                                if norm_comp:
                                    res["cust_sku_map"][(norm_comp, s)] = j_price
                                if norm_nfkc:
                                    res["cust_sku_map"][(norm_nfkc, s)] = j_price
                                    seen_comp_skus.setdefault(norm_nfkc, set()).add(s)
                    res["cust_sku_counts"] = {k: len(v) for k, v in seen_comp_skus.items()}

            if "加盟店価格データ" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "加盟店価格データ")
                i_sk = _col_idx(cols, ["商品番号"], 4)
                i_spec = _col_idx(cols, ["商品規格ID"], 1)
                i_pid = _col_idx(cols, ["商品ID"], 2)
                i_mgmt = _col_idx(cols, ["商品管理番号"], 3)
                for r in rows:
                    sk = clean_code_str(_cell(r, i_sk))
                    if not sk:
                        continue
                    v_spec = _cell(r, i_spec)
                    v_pid = _cell(r, i_pid)
                    spec_val = int(clean_num(v_spec)) if (v_spec is not None and str(v_spec).strip() != "") else ""
                    pid_val = int(clean_num(v_pid)) if (v_pid is not None and str(v_pid).strip() != "") else ""
                    # 加盟店価格データ側を優先しつつ、空IDで既存有効IDを上書きしない
                    if sk in res["sku_meta"] and (spec_val == "" and pid_val == ""):
                        continue
                    res["sku_meta"][sk] = {
                        "商品規格ID": spec_val,
                        "商品ID": pid_val,
                        "商品管理番号": clean_code_str(_cell(r, i_mgmt)) or sk,
                        "商品番号": sk,
                    }

            if "加盟店グループ管理" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "加盟店グループ管理")
                i_cn = _col_idx(cols, ["加盟店名", "会社名"], 0)
                i_gn = _col_idx(cols, ["グループ番号", "グループ連番"], 1)
                i_mc = _col_idx(cols, ["加盟店コード"], 2)
                for r in rows:
                    c_name = _clean_s(_cell(r, i_cn))
                    if not c_name:
                        continue
                    g_no = clean_code_str(_cell(r, i_gn))
                    m_cd = clean_code_str(_cell(r, i_mc))
                    info_g = {"group_no": g_no, "member_code": m_cd}
                    res["grp_map"][c_name] = info_g
                    norm_c = re.sub(r'[\s\u3000\xa0]+', '', c_name)
                    if norm_c and norm_c not in res["grp_map"]:
                        res["grp_map"][norm_c] = info_g

            if "ランク価格" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "ランク価格")
                if cols:
                    res["rank_df"] = pd.DataFrame(rows, columns=cols)
                    i_rk = _col_idx(cols, ["ランク名", "ランク"], None)
                    i_sk = _col_idx(cols, ["商品番号", "商品コード", "商品管理番号", "SKU", "品番"], 0)
                    i_pr = _col_idx(cols, ["ロット単価", "単価", "下代", "価格"], None)
                    if i_rk is not None and i_sk is not None and i_pr is not None:
                        for r in rows:
                            sk = clean_code_str(_cell(r, i_sk))
                            rk = _normalize_cust_rank_label(_cell(r, i_rk))
                            pr = int(clean_num(_cell(r, i_pr)))
                            if sk and rk and 50 <= pr < 90000:
                                res["rank_price_map"][(sk, rk)] = pr

            if "item" in s_names:
                _, rows = _fast_read_xlsx_sheet_rows(wb, "item")
                for r in rows:
                    sk_a = clean_code_str(_cell(r, 1))
                    sk_b = clean_code_str(_cell(r, 4))
                    sk_list = (sk_a,) if (sk_a and sk_a == sk_b) else tuple(s for s in (sk_a, sk_b) if s)
                    if not sk_list:
                        continue
                    raw_nm = _clean_s(_cell(r, 5))
                    cat_id = _cell(r, 14)
                    jan_str = _extract_jan_13digits(cat_id, raw_nm)
                    nm_clean = ""
                    if raw_nm:
                        nm_clean = raw_nm.split("】", 1)[-1] if "】" in raw_nm else raw_nm
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                    std_p = int(clean_num(_cell(r, 9)))
                    sell_p = int(clean_num(_cell(r, 8)))
                    c_val = clean_num(_cell(r, 16))
                    for sk in sk_list:
                        if jan_str:
                            res["jan_dict"][sk] = jan_str
                        if raw_nm:
                            res["raw_title_dict"][sk] = raw_nm
                            res["full_title_dict"][sk] = nm_clean
                        if std_p > 0:
                            res["std_price_dict"][sk] = std_p
                        if sk not in res["default_min_map"] and 50 <= sell_p < 90000:
                            res["default_min_map"][sk] = sell_p
                        if c_val > 0:
                            res["cost_dict"][sk] = c_val

            if "select" in s_names:
                _, rows = _fast_read_xlsx_sheet_rows(wb, "select")
                for r in rows:
                    sk_a = clean_code_str(_cell(r, 0))
                    sk_b = clean_code_str(_cell(r, 7))
                    sk_list = (sk_a,) if (sk_a and sk_a == sk_b) else tuple(s for s in (sk_a, sk_b) if s)
                    if not sk_list:
                        continue
                    raw_nm = _clean_s(_cell(r, 8))
                    cat_id = _cell(r, 16)
                    opt_d = _clean_s(_cell(r, 3))
                    spec_h = _raw_spec_s(_cell(r, 3))
                    spec_v = _raw_spec_s(_cell(r, 5))
                    jan_str = _extract_jan_13digits(cat_id, opt_d, raw_nm)
                    nm_clean = ""
                    if raw_nm:
                        nm_clean = raw_nm.split("】", 1)[-1].strip() if "】" in raw_nm else raw_nm.strip()
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                    std_p = int(clean_num(_cell(r, 10)))
                    sell_p = int(clean_num(_cell(r, 11)))
                    c_val = clean_num(_cell(r, 9))
                    for sk in sk_list:
                        if jan_str:
                            res["jan_dict"][sk] = jan_str
                        if raw_nm:
                            res["raw_title_dict"][sk] = raw_nm
                            res["full_title_dict"][sk] = nm_clean
                        if spec_h or spec_v:
                            res["select_spec_dict"][sk] = (spec_h, spec_v)
                        if std_p > 0:
                            res["std_price_dict"][sk] = std_p
                        if sk not in res["default_min_map"] and 50 <= sell_p < 90000:
                            res["default_min_map"][sk] = sell_p
                        if c_val > 0:
                            res["cost_dict"][sk] = c_val

            if "注文者会社名" in s_names:
                cols, rows = _fast_read_xlsx_sheet_rows(wb, "注文者会社名")
                if cols:
                    _seen_cc = {}
                    _dedup_cc = []
                    for _c_nm in cols:
                        _cs_nm = str(_c_nm or "").strip()
                        _cnt_c = _seen_cc.get(_cs_nm, 0)
                        _seen_cc[_cs_nm] = _cnt_c + 1
                        _dedup_cc.append(_cs_nm if _cnt_c == 0 else f"{_cs_nm}__dup{_cnt_c}")
                    res["customer_df"] = pd.DataFrame(rows, columns=_dedup_cc)
        finally:
            try:
                wb.close()
            except Exception:
                pass
    else:
        with pd.ExcelFile(master_path) as xls:
            s_names = xls.sheet_names
            if "新原価" in s_names:
                cdf = pd.read_excel(xls, sheet_name="新原価")
                for r in cdf.itertuples(index=False, name=None):
                    sk = clean_code_str(_cell(r, 0))
                    if not sk: continue
                    co = clean_num(_cell(r, 1))
                    if co > 0: res["cost_dict"][sk] = co
                    min_p = int(clean_num(_cell(r, 3)))
                    if 50 <= min_p < 90000: res["default_min_map"][sk] = min_p
            if "加盟店価格" in s_names:
                mdf = pd.read_excel(xls, sheet_name="加盟店価格")
                if len(mdf.columns) >= 14:
                    seen_comp_skus = {}
                    for r in mdf.itertuples(index=False, name=None):
                        sku_mgmt = clean_code_str(_cell(r, 3))
                        sku_num = clean_code_str(_cell(r, 4))
                        skus = [s for s in (sku_mgmt, sku_num) if s]
                        if not skus: continue
                        j_price = int(clean_num(_cell(r, 9)))
                        n_min_price = int(clean_num(_cell(r, 13)))
                        m_comp = _clean_s(_cell(r, 12))
                        if m_comp == "#N/A": m_comp = ""
                        norm_comp = re.sub(r'[\s\u3000\xa0]+', '', m_comp) if m_comp else ""
                        norm_nfkc = _norm_comp_key_strict(m_comp) if m_comp else ""
                        for s in skus:
                            if 50 <= n_min_price < 90000: res["default_min_map"][s] = n_min_price
                            if m_comp and 50 <= j_price < 90000:
                                res["cust_sku_map"][(m_comp, s)] = j_price
                                if norm_comp: res["cust_sku_map"][(norm_comp, s)] = j_price
                                if norm_nfkc:
                                    res["cust_sku_map"][(norm_nfkc, s)] = j_price
                                    seen_comp_skus.setdefault(norm_nfkc, set()).add(s)
                    res["cust_sku_counts"] = {k: len(v) for k, v in seen_comp_skus.items()}
            if "加盟店価格データ" in s_names:
                ldf = pd.read_excel(xls, sheet_name="加盟店価格データ").drop_duplicates(subset=["商品番号"])
                for r in ldf.to_dict("records"):
                    sk = clean_code_str(r.get("商品番号", ""))
                    if not sk: continue
                    res["sku_meta"][sk] = {
                        "商品規格ID": int(clean_num(r.get("商品規格ID", 0))) if pd.notna(r.get("商品規格ID")) else "",
                        "商品ID": int(clean_num(r.get("商品ID", 0))) if pd.notna(r.get("商品ID")) else "",
                        "商品管理番号": clean_code_str(r.get("商品管理番号", sk)) or sk,
                        "商品番号": sk,
                    }
            if "加盟店グループ管理" in s_names:
                gdf = pd.read_excel(xls, sheet_name="加盟店グループ管理")
                for r in gdf.to_dict("records"):
                    c_name = _clean_s(r.get("加盟店名", ""))
                    if not c_name: continue
                    info_g = {"group_no": clean_code_str(r.get("グループ番号", "")), "member_code": clean_code_str(r.get("加盟店コード", ""))}
                    res["grp_map"][c_name] = info_g
                    norm_c = re.sub(r'[\s\u3000\xa0]+', '', c_name)
                    if norm_c and norm_c not in res["grp_map"]: res["grp_map"][norm_c] = info_g
            if "ランク価格" in s_names:
                rdf = pd.read_excel(xls, sheet_name="ランク価格")
                res["rank_df"] = rdf
                rk_c = next((c for c in rdf.columns if "ランク名" in str(c) or "ランク" in str(c)), None)
                sk_c = next((c for c in rdf.columns if any(k in str(c) for k in ("商品番号", "商品コード", "SKU", "品番"))), rdf.columns[0] if len(rdf.columns) else None)
                pr_c = next((c for c in rdf.columns if any(k in str(c) for k in ("ロット単価", "単価", "下代", "価格"))), None)
                if rk_c and sk_c and pr_c:
                    for sk_v, rk_v, pr_v in zip(rdf[sk_c], rdf[rk_c], rdf[pr_c]):
                        sk = clean_code_str(sk_v)
                        rk = _normalize_cust_rank_label(rk_v)
                        pr = int(clean_num(pr_v))
                        if sk and rk and 50 <= pr < 90000:
                            res["rank_price_map"][(sk, rk)] = pr
            if "item" in s_names:
                idf = pd.read_excel(xls, sheet_name="item")
                for r in idf.itertuples(index=False, name=None):
                    sk_a = clean_code_str(_cell(r, 1))
                    sk_b = clean_code_str(_cell(r, 4))
                    sk_list = (sk_a,) if (sk_a and sk_a == sk_b) else tuple(s for s in (sk_a, sk_b) if s)
                    if not sk_list: continue
                    raw_nm = _clean_s(_cell(r, 5))
                    jan_str = _extract_jan_13digits(_cell(r, 14), raw_nm)
                    nm_clean = ""
                    if raw_nm:
                        nm_clean = raw_nm.split("】", 1)[-1] if "】" in raw_nm else raw_nm
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                    std_p = int(clean_num(_cell(r, 9)))
                    sell_p = int(clean_num(_cell(r, 8)))
                    c_val = clean_num(_cell(r, 16))
                    for sk in sk_list:
                        if jan_str: res["jan_dict"][sk] = jan_str
                        if raw_nm:
                            res["raw_title_dict"][sk] = raw_nm
                            res["full_title_dict"][sk] = nm_clean
                        if std_p > 0: res["std_price_dict"][sk] = std_p
                        if sk not in res["default_min_map"] and 50 <= sell_p < 90000: res["default_min_map"][sk] = sell_p
                        if c_val > 0: res["cost_dict"][sk] = c_val
            if "select" in s_names:
                sdf = pd.read_excel(xls, sheet_name="select")
                for r in sdf.itertuples(index=False, name=None):
                    sk_a = clean_code_str(_cell(r, 0))
                    sk_b = clean_code_str(_cell(r, 7))
                    sk_list = (sk_a,) if (sk_a and sk_a == sk_b) else tuple(s for s in (sk_a, sk_b) if s)
                    if not sk_list: continue
                    raw_nm = _clean_s(_cell(r, 8))
                    spec_h = _raw_spec_s(_cell(r, 3))
                    spec_v = _raw_spec_s(_cell(r, 5))
                    jan_str = _extract_jan_13digits(_cell(r, 16), _clean_s(_cell(r, 3)), raw_nm)
                    nm_clean = ""
                    if raw_nm:
                        nm_clean = raw_nm.split("】", 1)[-1].strip() if "】" in raw_nm else raw_nm.strip()
                        nm_clean = re.sub(r'[\(（]\s*[\d０-９]{7,16}\s*[\)）]\s*$', '', nm_clean).strip()
                    std_p = int(clean_num(_cell(r, 10)))
                    sell_p = int(clean_num(_cell(r, 11)))
                    c_val = clean_num(_cell(r, 9))
                    for sk in sk_list:
                        if jan_str: res["jan_dict"][sk] = jan_str
                        if raw_nm:
                            res["raw_title_dict"][sk] = raw_nm
                            res["full_title_dict"][sk] = nm_clean
                        if spec_h or spec_v:
                            res["select_spec_dict"][sk] = (spec_h, spec_v)
                        if std_p > 0: res["std_price_dict"][sk] = std_p
                        if sk not in res["default_min_map"] and 50 <= sell_p < 90000: res["default_min_map"][sk] = sell_p
                        if c_val > 0: res["cost_dict"][sk] = c_val
            if "注文者会社名" in s_names:
                res["customer_df"] = pd.read_excel(xls, sheet_name="注文者会社名")

    # 注文者会社名シートから高速O(1)検索用の会社辞書・加盟店ランク辞書を事前構築（同一会社名の複数拠点・別コードも全件保持）
    cdf_cust = res.get("customer_df")
    if isinstance(cdf_cust, pd.DataFrame) and not cdf_cust.empty:
        extra_rks = {rk for (_, rk) in res["rank_price_map"].keys()}
        cust_built = build_customer_master_entries(
            cdf_cust,
            norm_comp_fn=_norm_comp_key_strict,
            normalize_rank_fn=_normalize_cust_rank_label,
            extra_valid_ranks=extra_rks,
        )
        res["cust_options"] = cust_built["cust_options"]
        res["cust_lookup"] = cust_built["cust_lookup"]
        res["cust_lookup_norm"] = cust_built["cust_lookup_norm"]
        res["cust_rank_map"] = cust_built["cust_rank_map"]
    return res

_MASTER_EMPTY_RETRY_COOLDOWN_SEC = 15.0
_master_empty_retry_ts = {}

@st.cache_resource(show_spinner=False, max_entries=1)
def _load_order_r_all_sheets_cached(master_path, master_mtime):
    diag = _get_order_r_diag_state()
    if not master_path or not os.path.exists(master_path):
        return None
    diag["path"] = str(master_path)
    try:
        diag["size"] = os.path.getsize(master_path)
    except Exception:
        diag["size"] = 0
    import pickle
    try:
        sig = (os.path.basename(master_path), int(master_mtime or 0), os.path.getsize(master_path), "v6")
    except Exception:
        sig = None
    pkl_path = os.path.join(GDRIVE_SYNC_DIR, "_order_r_master_cache_v2.pkl")
    if sig is not None and os.path.exists(pkl_path):
        try:
            with open(pkl_path, "rb") as fp_r:
                cached = pickle.load(fp_r)
            if isinstance(cached, dict) and cached.get("_sig") == sig and isinstance(cached.get("data"), dict):
                c_data = cached["data"]
                if c_data.get("cost_dict") or c_data.get("jan_dict"):
                    globals()["_LAST_ORDER_R_ERR"] = ""
                    diag["err"] = ""
                    diag["engine"] = "pkl"
                    return c_data
        except Exception:
            pass
    try:
        import importlib.util as _ilu
        _calamine_avail = bool(_ilu.find_spec("python_calamine"))
        used_engine = "calamine" if _calamine_avail else "openpyxl"
        try:
            res = _build_order_r_parsed_dict(master_path, prefer_calamine=_calamine_avail)
        except PermissionError:
            # Excel等で開かれて排他ロック中の場合は一時コピー経由で安全に読み取る
            tmp_copy_p = os.path.join(GDRIVE_SYNC_DIR, f"_tmp_order_r_ro_{os.getpid()}.xlsx")
            try:
                shutil.copy2(master_path, tmp_copy_p)
                res = _build_order_r_parsed_dict(tmp_copy_p, prefer_calamine=_calamine_avail)
                used_engine = f"{used_engine}-copy"
            finally:
                if os.path.exists(tmp_copy_p):
                    try:
                        os.remove(tmp_copy_p)
                    except Exception:
                        pass
        except Exception as _first_ex:
            # 第1エンジン失敗時はもう一方のエンジン → フィルター除去バイト列の順で安全フォールバック
            try:
                _alt_cal = not _calamine_avail
                if _alt_cal and not _calamine_avail:
                    raise _first_ex
                res = _build_order_r_parsed_dict(master_path, prefer_calamine=_alt_cal)
                used_engine = "calamine" if _alt_cal else "openpyxl-fb"
            except Exception:
                tmp_clean_p = os.path.join(GDRIVE_SYNC_DIR, f"_tmp_order_r_clean_{os.getpid()}.xlsx")
                try:
                    clean_b = _safe_clean_xlsx_bytes(master_path)
                    if not clean_b:
                        raise _first_ex
                    with open(tmp_clean_p, "wb") as _cf:
                        _cf.write(clean_b)
                    res = _build_order_r_parsed_dict(tmp_clean_p, prefer_calamine=False)
                    used_engine = "openpyxl-clean"
                finally:
                    if os.path.exists(tmp_clean_p):
                        try:
                            os.remove(tmp_clean_p)
                        except Exception:
                            pass
        diag["sheets"] = list(res.get("_sheet_names") or []) if isinstance(res, dict) else []
        diag["engine"] = used_engine
        if res and (res.get("cost_dict") or res.get("jan_dict")):
            globals()["_LAST_ORDER_R_ERR"] = ""
            diag["err"] = ""
            if sig is not None:
                try:
                    tmp_pkl = f"{pkl_path}.{os.getpid()}.tmp"
                    with open(tmp_pkl, "wb") as fp_w:
                        pickle.dump({"_sig": sig, "data": res}, fp_w, protocol=pickle.HIGHEST_PROTOCOL)
                    os.replace(tmp_pkl, pkl_path)
                except Exception:
                    pass
        else:
            _empty_msg = f"必須シート未検出({os.path.basename(str(master_path))} / シート:{diag['sheets'][:8]})"
            globals()["_LAST_ORDER_R_ERR"] = _empty_msg
            diag["err"] = _empty_msg
        gc.collect()
        return res
    except Exception as _ord_ex:
        _err_txt = f"マスター読込失敗({os.path.basename(str(master_path))}): {type(_ord_ex).__name__}: {_ord_ex}"
        globals()["_LAST_ORDER_R_ERR"] = _err_txt
        diag["err"] = _err_txt
        # 破損したキャッシュ側xlsxが残っている場合は削除して次回Drive再取得を可能にする
        try:
            _abs_m = os.path.abspath(str(master_path))
            _abs_g = os.path.abspath(GDRIVE_SYNC_DIR)
            if _abs_m.startswith(_abs_g) and os.path.exists(_abs_m) and (
                os.path.getsize(_abs_m) == 0 or "BadZipFile" in type(_ord_ex).__name__ or "InvalidFile" in type(_ord_ex).__name__
            ):
                os.remove(_abs_m)
        except Exception:
            pass
        # Excelロック中や一時破損で読めなかった場合でも、既存の正常pklキャッシュがあれば複数拠点構造を補完して復旧利用する
        if os.path.exists(pkl_path):
            try:
                with open(pkl_path, "rb") as fp_fb:
                    cached_fb = pickle.load(fp_fb)
                if isinstance(cached_fb, dict) and isinstance(cached_fb.get("data"), dict):
                    fb_data = cached_fb["data"]
                    fb_cdf = fb_data.get("customer_df")
                    if isinstance(fb_cdf, pd.DataFrame) and not fb_cdf.empty:
                        extra_rks_fb = {rk for (_, rk) in (fb_data.get("rank_price_map") or {}).keys()}
                        cb_fb = build_customer_master_entries(
                            fb_cdf,
                            norm_comp_fn=_norm_comp_key_strict,
                            normalize_rank_fn=_normalize_cust_rank_label,
                            extra_valid_ranks=extra_rks_fb,
                        )
                        fb_data["cust_options"] = cb_fb["cust_options"]
                        fb_data["cust_lookup"] = cb_fb["cust_lookup"]
                        fb_data["cust_lookup_norm"] = cb_fb["cust_lookup_norm"]
                        fb_data["cust_rank_map"] = cb_fb["cust_rank_map"]
                    return fb_data
            except Exception:
                pass
        return None


def _load_order_r_all_sheets(master_path, master_mtime):
    now_t = time.time()
    last_fail = _master_empty_retry_ts.get("order_r", 0.0)
    if last_fail and (now_t - last_fail) < _MASTER_EMPTY_RETRY_COOLDOWN_SEC:
        return None
    res = _load_order_r_all_sheets_cached(master_path, master_mtime)
    if not res or (not res.get("cost_dict") and not res.get("jan_dict")):
        try:
            _load_order_r_all_sheets_cached.clear()
        except Exception:
            pass
        _master_empty_retry_ts["order_r"] = now_t
        return None
    _master_empty_retry_ts.pop("order_r", None)
    return res

_load_order_r_all_sheets.clear = lambda: (_load_order_r_all_sheets_cached.clear(), _master_empty_retry_ts.clear())

def get_cost_master_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    return find_file_multidir("*原価*.xls*", exclude_substr=("order_r", "マスター"))

@st.cache_data(show_spinner=False, max_entries=1)
def _load_cost_master_cached(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and m_data["cost_dict"]:
            return m_data["cost_dict"]
    cost_dict = {}
    fb_cost_p, _ = find_file_multidir("*原価*.xls*", exclude_substr=("order_r", "マスター"))
    cand_paths = [cp for cp in (fb_cost_p, file_path) if cp and os.path.exists(cp)]
    seen_cp = set()
    for cp in cand_paths:
        if cp in seen_cp:
            continue
        seen_cp.add(cp)
        try:
            with pd.ExcelFile(cp) as xls_c:
                sn_c = "新原価" if "新原価" in xls_c.sheet_names else xls_c.sheet_names[0]
                cdf = pd.read_excel(xls_c, sheet_name=sn_c)
            c_sku = [c for c in cdf.columns if any(k in str(c) for k in ['商品管理', 'SKU', 'コード', '品番', '商品番号'])]
            c_cost = [c for c in cdf.columns if '原価' in str(c)]
            if not c_cost:
                continue
            sku_col = c_sku[0] if c_sku else cdf.columns[0]
            cost_col = c_cost[0]
            for _, r in cdf.iterrows():
                sk = clean_code_str(r[sku_col])
                co = clean_num(r[cost_col])
                if sk and co > 0:
                    cost_dict[sk] = co
            if cost_dict:
                break
        except Exception:
            continue
    return cost_dict

def load_cost_master(file_path, file_mtime):
    now_t = time.time()
    last_fail = _master_empty_retry_ts.get("cost", 0.0)
    if last_fail and (now_t - last_fail) < _MASTER_EMPTY_RETRY_COOLDOWN_SEC:
        return {}
    res = _load_cost_master_cached(file_path, file_mtime)
    if not res:
        try:
            _load_cost_master_cached.clear()
        except Exception:
            pass
        _master_empty_retry_ts["cost"] = now_t
        return {}
    _master_empty_retry_ts.pop("cost", None)
    return res

def get_member_price_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    p, m = find_file_multidir("*加盟店価格*.xls*", exclude_substr=("加盟店価格データ", "order_r", "マスター"))
    if p: return p, m
    return find_file_multidir("*加盟店価格*.xls*", exclude_substr=("order_r", "マスター"))

@st.cache_data(show_spinner=False, max_entries=1)
def load_member_price_master_v2(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and (m_data["cust_sku_map"] or m_data["default_min_map"]):
            return m_data["cust_sku_map"], m_data["default_min_map"]
    cust_sku_map, default_min_map = {}, {}
    fb_mp, _ = find_file_multidir("*加盟店価格*.xls*", exclude_substr=("加盟店価格データ", "order_r", "マスター"))
    for cp in [p for p in (fb_mp, file_path) if p and os.path.exists(p)]:
        try:
            with pd.ExcelFile(cp) as xls_m:
                sn_m = "加盟店価格" if "加盟店価格" in xls_m.sheet_names else xls_m.sheet_names[0]
                if sn_m in ("orderデータ作成用", "order_r1（受注アップ用データ）"):
                    continue
                mdf = pd.read_excel(xls_m, sheet_name=sn_m)
            if len(mdf.columns) >= 14:
                for _, r in mdf.iterrows():
                    sku_mgmt = clean_code_str(r.iloc[3]) if len(r) > 3 else ""
                    sku_num = clean_code_str(r.iloc[4]) if len(r) > 4 else ""
                    skus = [s for s in [sku_mgmt, sku_num] if s]
                    if not skus: continue
                    j_price = int(clean_num(r.iloc[9])) if len(r) > 9 else 0
                    n_min_price = int(clean_num(r.iloc[13])) if len(r) > 13 else 0
                    m_comp = str(r.iloc[12]).strip() if len(r) > 12 and pd.notna(r.iloc[12]) else ""
                    for s in skus:
                        if 50 <= n_min_price < 90000:
                            default_min_map[s] = n_min_price
                        if m_comp and m_comp not in ["nan", "None", "#N/A", ""]:
                            norm_comp = re.sub(r'[\s\u3000\xa0]+', '', m_comp)
                            if 50 <= j_price < 90000:
                                cust_sku_map[(m_comp, s)] = j_price
                                cust_sku_map[(norm_comp, s)] = j_price
            if cust_sku_map or default_min_map:
                break
        except Exception:
            continue
    return cust_sku_map, default_min_map

def get_lotmember_template_file_info():
    p, m = find_file_multidir("*加盟店価格データ*.xls*")
    if p: return p, m
    return get_order_r_master_info()

@st.cache_data(show_spinner=False, max_entries=1)
def load_lotmember_sku_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and m_data.get("sku_meta"):
            return m_data["sku_meta"]
    sku_meta = {}
    cand_paths = []
    if file_path and os.path.exists(file_path):
        cand_paths.append(file_path)
    fb_p, _ = find_file_multidir("*加盟店価格データ*.xls*")
    if fb_p and os.path.exists(fb_p) and fb_p not in cand_paths:
        cand_paths.append(fb_p)
    for cp in cand_paths:
        try:
            with pd.ExcelFile(cp) as xls:
                target_sheets = [s for s in ("加盟店価格データ", "加盟店価格") if s in xls.sheet_names]
                if not target_sheets:
                    target_sheets = [xls.sheet_names[0]]
                for sn in target_sheets:
                    ldf = pd.read_excel(xls, sheet_name=sn)
                    if "商品番号" not in ldf.columns:
                        continue
                    for _, r in ldf.drop_duplicates(subset=["商品番号"]).iterrows():
                        sk = clean_code_str(r.get("商品番号", ""))
                        if not sk or sk in sku_meta:
                            continue
                        sku_meta[sk] = {
                            "商品規格ID": int(clean_num(r.get("商品規格ID", 0))) if pd.notna(r.get("商品規格ID")) else "",
                            "商品ID": int(clean_num(r.get("商品ID", 0))) if pd.notna(r.get("商品ID")) else "",
                            "商品管理番号": clean_code_str(r.get("商品管理番号", sk)) or sk,
                            "商品番号": sk,
                        }
            if sku_meta:
                break
        except Exception:
            continue
    return sku_meta

def get_member_group_file_info():
    p, m = find_file_multidir("*加盟店グループ管理*.xls*")
    if p: return p, m
    return get_order_r_master_info()

@st.cache_data(show_spinner=False, max_entries=1)
def load_member_group_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and m_data.get("grp_map"):
            return m_data["grp_map"]
    grp_map = {}
    cand_paths = []
    if file_path and os.path.exists(file_path):
        cand_paths.append(file_path)
    fb_g, _ = find_file_multidir("*加盟店グループ管理*.xls*")
    if fb_g and os.path.exists(fb_g) and fb_g not in cand_paths:
        cand_paths.append(fb_g)
    for cp in cand_paths:
        try:
            with pd.ExcelFile(cp) as xls:
                sn = "加盟店グループ管理" if "加盟店グループ管理" in xls.sheet_names else xls.sheet_names[0]
                gdf = pd.read_excel(xls, sheet_name=sn)
            c_col = "加盟店名" if "加盟店名" in gdf.columns else ("会社名" if "会社名" in gdf.columns else None)
            g_col = "グループ番号" if "グループ番号" in gdf.columns else ("グループ連番" if "グループ連番" in gdf.columns else None)
            if not c_col or not g_col:
                continue
            for _, r in gdf.iterrows():
                c_name = str(r.get(c_col, "")).strip()
                if not c_name or c_name == "nan":
                    continue
                g_no = clean_code_str(r.get(g_col, ""))
                m_cd = clean_code_str(r.get("加盟店コード", ""))
                grp_map[c_name] = {"group_no": g_no, "member_code": m_cd}
                norm_c = re.sub(r'[\s\u3000\xa0]+', '', c_name)
                if norm_c not in grp_map:
                    grp_map[norm_c] = {"group_no": g_no, "member_code": m_cd}
            if grp_map:
                break
        except Exception:
            continue
    return grp_map

def lookup_group_info_by_comp(comp_name, grp_master_dict):
    if not comp_name or not grp_master_dict:
        return {"group_no": "", "member_code": ""}
    c_trim = str(comp_name).strip()
    if c_trim in grp_master_dict:
        return grp_master_dict[c_trim]
    norm_c = re.sub(r'[\s\u3000\xa0]+', '', c_trim)
    if norm_c in grp_master_dict:
        return grp_master_dict[norm_c]
    for k, v in grp_master_dict.items():
        norm_k = re.sub(r'[\s\u3000\xa0]+', '', str(k))
        if norm_c and norm_k and (norm_c in norm_k or norm_k in norm_c):
            return v
    return {"group_no": "", "member_code": ""}

def create_lotmember_csv_bytes(items_list, group_no, member_code, sku_meta_dict, default_ctrl=None):
    out_rows = []
    g_str = clean_code_str(group_no)
    m_str = clean_code_str(member_code)
    meta_src = sku_meta_dict or {}
    meta_upper = {clean_code_str(k).upper(): v for k, v in meta_src.items() if clean_code_str(k)}
    for item in items_list:
        sk = clean_code_str(item.get("商品コード", ""))
        if not sk: continue
        if default_ctrl in ["n", "u"]:
            ctrl = default_ctrl
        else:
            reg_str = str(item.get("登録区分", "更新 (u)"))
            ctrl = "n" if ("n" in reg_str.lower() or "新規" in reg_str) else "u"
        raw_p = item.get("登録単価", item.get("見積単価", 0))
        u_price = int(clean_num(raw_p))
        meta = meta_src.get(sk) or meta_upper.get(sk.upper()) or {'商品規格ID': '', '商品ID': '', '商品管理番号': sk, '商品番号': sk}
        out_rows.append({
            'コントロールカラム': ctrl,
            '商品規格ID': meta['商品規格ID'],
            '商品ID': meta['商品ID'],
            '商品管理番号': meta['商品管理番号'],
            '商品番号': meta['商品番号'],
            'グループ連番': g_str,
            '加盟店コード': "",
            '連番': 1,
            'ロット数': 1,
            'ロット単価': u_price
        })
        out_rows.append({
            'コントロールカラム': ctrl,
            '商品規格ID': meta['商品規格ID'],
            '商品ID': meta['商品ID'],
            '商品管理番号': meta['商品管理番号'],
            '商品番号': meta['商品番号'],
            'グループ連番': g_str,
            '加盟店コード': m_str,
            '連番': "",
            'ロット数': "",
            'ロット単価': ""
        })
    out_df = pd.DataFrame(out_rows, columns=LOTMEMBER_CSV_COLUMNS)
    return out_df.to_csv(index=False, encoding="cp932", lineterminator="\r\n", errors="replace").encode("cp932")

def get_rank_price_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    for pat in ["*ランク価格*.xls*", "*ランク価格*.csv", "*ランク*.xls*", "*ランク*.csv"]:
        p, mt = find_file_multidir(pat)
        if p: return p, mt
    return None, 0

@st.cache_data(show_spinner=False, max_entries=1)
def load_rank_price_master(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and not m_data["rank_df"].empty:
            return m_data["rank_df"]
    if not file_path or not os.path.exists(file_path): return pd.DataFrame()
    try:
        if file_path.lower().endswith(".csv"):
            for enc in ["utf-8-sig", "cp932", "shift_jis", "utf-8"]:
                try: return pd.read_csv(file_path, encoding=enc, low_memory=False)
                except Exception: continue
        else: return pd.read_excel(file_path)
    except Exception: pass
    return pd.DataFrame()

def get_jan_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    return find_file_multidir("*JAN*.xls*")

@st.cache_data(show_spinner=False, max_entries=1)
def load_jan_master_v2(file_path, file_mtime):
    jan_dict, full_title_dict, std_price_dict = {}, {}, {}
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data:
            jan_dict.update(m_data["jan_dict"])
            full_title_dict.update(m_data["full_title_dict"])
            std_price_dict.update(m_data["std_price_dict"])
    if not jan_dict:
        j_p, _ = find_file_multidir("*JAN*.xls*")
        if j_p and os.path.exists(j_p):
            try:
                jdf = pd.read_excel(j_p)
                c_sku = [c for c in jdf.columns if any(k in str(c) for k in ['商品番号', '商品コード', 'SKU', '品番'])]
                c_jan = [c for c in jdf.columns if any(k in str(c) for k in ['カタログID', 'JAN', 'JANコード'])]
                c_name = [c for c in jdf.columns if any(k in str(c) for k in ['商品名', '品名'])]
                c_std = [c for c in jdf.columns if any(k in str(c) for k in ['上代', '標準', '定価', '税抜上代'])]
                s_col = c_sku[0] if c_sku else jdf.columns[0]
                j_col = c_jan[0] if c_jan else (jdf.columns[1] if len(jdf.columns) > 1 else None)
                n_col = c_name[0] if c_name else None
                p_col = c_std[0] if c_std else None
                for _, r in jdf.iterrows():
                    sk = clean_code_str(r[s_col])
                    if not sk: continue
                    if j_col and pd.notna(r[j_col]):
                        jan_s = _extract_jan_13digits(r[j_col])
                        if jan_s: jan_dict[sk] = jan_s
                    if n_col and pd.notna(r[n_col]):
                        full_title_dict[sk] = clean_product_name(str(r[n_col]).strip())
                    if p_col and pd.notna(r[p_col]):
                        std_price_dict[sk] = int(clean_num(r[p_col]))
            except Exception: pass
    return jan_dict, full_title_dict, std_price_dict

def get_customer_file_info():
    p, m = get_order_r_master_info()
    if p: return p, m
    return find_file_multidir("*注文者会社名*.xls*", exclude_substr=("order_r", "マスター"))

@st.cache_data(show_spinner=False, max_entries=1)
def _load_customer_master_cached(file_path, file_mtime):
    m_p, m_t = get_order_r_master_info()
    if m_p:
        m_data = _load_order_r_all_sheets(m_p, m_t)
        if m_data and not m_data["customer_df"].empty:
            return m_data["customer_df"]
    fb_cust_p, _ = find_file_multidir("*注文者会社名*.xls*", exclude_substr=("order_r", "マスター"))
    for cp in [p for p in (fb_cust_p, file_path) if p and os.path.exists(p)]:
        try:
            with pd.ExcelFile(cp) as xls_cu:
                if "注文者会社名" in xls_cu.sheet_names:
                    sn_cu = "注文者会社名"
                elif xls_cu.sheet_names[0] not in ("orderデータ作成用", "order_r1（受注アップ用データ）"):
                    sn_cu = xls_cu.sheet_names[0]
                else:
                    continue
                cdf_cu = pd.read_excel(xls_cu, sheet_name=sn_cu)
            if not cdf_cu.empty:
                return cdf_cu
        except Exception:
            continue
    return pd.DataFrame()

def load_customer_master(file_path, file_mtime):
    now_t = time.time()
    last_fail = _master_empty_retry_ts.get("customer", 0.0)
    if last_fail and (now_t - last_fail) < _MASTER_EMPTY_RETRY_COOLDOWN_SEC:
        return pd.DataFrame()
    res = _load_customer_master_cached(file_path, file_mtime)
    if res is None or res.empty:
        try:
            _load_customer_master_cached.clear()
        except Exception:
            pass
        _master_empty_retry_ts["customer"] = now_t
        return pd.DataFrame()
    _master_empty_retry_ts.pop("customer", None)
    return res

@st.cache_data(show_spinner=False, max_entries=1)
def get_hanko_bytes():
    for d in [GDRIVE_SYNC_DIR, BASE_DIR, OTHER_DATA_DIR, BASE_SHARE]:
        if os.path.exists(d):
            for p in ["hanko.png", "*hanko*.png", "*hanko*.jpg", "*05171642*.png", "*印鑑*.png", "input_file_5.png"]:
                fl = glob.glob(os.path.join(d, p))
                if not fl:
                    fl = glob.glob(os.path.join(d, "**", p), recursive=True)
                if fl:
                    try:
                        with open(fl[0], "rb") as f: return f.read(), fl[0]
                    except Exception: pass
    return None, None

def _estimate_uid(est):
    if not isinstance(est, dict):
        return ""
    u = str(est.get("uid", "") or "").strip()
    if u:
        return u
    return f"{est.get('id', '')}|{est.get('q_no', '')}|{est.get('created_at', '')}|{est.get('cust_comp', '')}"

_LAST_QUOTE_SAVE_OK = True
_LAST_QUOTE_SAVE_ERR = ""

def get_last_quote_save_status():
    return bool(globals().get("_LAST_QUOTE_SAVE_OK", True)), str(globals().get("_LAST_QUOTE_SAVE_ERR", "") or "")

def load_saved_quotes(prefer_drive=False):
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive("saved_estimates.json", list)
        if remote is not None:
            _mirror_json_to_sync_cache(remote, "saved_estimates.json")
            return remote
    data = _load_newest_json_from_paths(
        [SAVED_QUOTES_FILE, LOCAL_QUOTES_FILE, os.path.join(GDRIVE_SYNC_DIR, "saved_estimates.json")],
        expected_type=list
    )
    return data if data is not None else []

def save_quotes_list(q_list, prev_snapshot=None):
    global _LAST_QUOTE_SAVE_OK, _LAST_QUOTE_SAVE_ERR
    is_local_share = os.path.exists(os.path.dirname(SAVED_QUOTES_FILE))
    target_f = SAVED_QUOTES_FILE if is_local_share else LOCAL_QUOTES_FILE
    wrote_path = None
    try:
        _atomic_write_json(target_f, q_list, keep_backups=5)
        _mirror_json_to_sync_cache(q_list, "saved_estimates.json")
        wrote_path = target_f
    except Exception as e1:
        try:
            _atomic_write_json(LOCAL_QUOTES_FILE, q_list, keep_backups=5)
            _mirror_json_to_sync_cache(q_list, "saved_estimates.json")
            wrote_path = LOCAL_QUOTES_FILE
        except Exception as e2:
            _LAST_QUOTE_SAVE_OK = False
            _LAST_QUOTE_SAVE_ERR = f"ローカル保存失敗: {e1} / {e2}"
            return False

    # クラウド環境で件数が減る場合（削除等）は、上書き前に直前スナップショットをDrive側バックアップへ退避
    if (not is_local_share) and isinstance(prev_snapshot, list) and len(prev_snapshot) > len(q_list or []):
        try:
            _bk_tmp = os.path.join(GDRIVE_SYNC_DIR, "saved_estimates_backup.json")
            _atomic_write_json(_bk_tmp, prev_snapshot, keep_backups=0)
            upload_file_to_gdrive(_bk_tmp, "saved_estimates_backup.json")
        except Exception:
            pass

    if is_local_share:
        try:
            upload_file_to_gdrive(wrote_path, "saved_estimates.json")
        except Exception:
            pass
        _LAST_QUOTE_SAVE_OK = True
        _LAST_QUOTE_SAVE_ERR = ""
        return True

    up_ok = bool(upload_file_to_gdrive(wrote_path, "saved_estimates.json"))
    _LAST_QUOTE_SAVE_OK = up_ok
    _LAST_QUOTE_SAVE_ERR = "" if up_ok else (get_last_gdrive_upload_error() or "Googleドライブへのアップロードに失敗しました")
    return up_ok

def upsert_saved_quote(est_obj):
    """保存直前に最新JSONを読み直し、対象見積1件だけをマージ追加・更新する"""
    global _LAST_QUOTE_SAVE_OK, _LAST_QUOTE_SAVE_ERR
    is_local_share = os.path.exists(os.path.dirname(SAVED_QUOTES_FILE))
    latest = load_saved_quotes(prefer_drive=True)
    if (not is_local_share) and (not latest) and str(globals().get("_LAST_GDRIVE_FETCH_STATUS", "")) == "error":
        _LAST_QUOTE_SAVE_OK = False
        _LAST_QUOTE_SAVE_ERR = "Googleドライブから最新見積一覧を取得できなかったため、既存データ保護のため上書きを中止しました。"
        return latest
    prev_snap = list(latest)
    new_item = dict(est_obj)
    if not new_item.get("uid"):
        new_item["uid"] = f"est_{_now_jst_safe().strftime('%Y%m%d%H%M%S%f')}"
    t_uid = _estimate_uid(new_item)
    merged = [x for x in latest if _estimate_uid(x) != t_uid]
    merged.insert(0, new_item)
    save_quotes_list(merged, prev_snapshot=prev_snap)
    return merged

def delete_saved_quote(est_obj):
    """保存直前に最新JSONを読み直し、対象見積1件だけを安全に削除する"""
    global _LAST_QUOTE_SAVE_OK, _LAST_QUOTE_SAVE_ERR
    is_local_share = os.path.exists(os.path.dirname(SAVED_QUOTES_FILE))
    latest = load_saved_quotes(prefer_drive=True)
    if (not is_local_share) and (not latest) and str(globals().get("_LAST_GDRIVE_FETCH_STATUS", "")) == "error":
        _LAST_QUOTE_SAVE_OK = False
        _LAST_QUOTE_SAVE_ERR = "Googleドライブから最新見積一覧を取得できなかったため、削除を中止しました。"
        return latest
    prev_snap = list(latest)
    t_uid = _estimate_uid(est_obj)
    merged = [x for x in latest if _estimate_uid(x) != t_uid]
    save_quotes_list(merged, prev_snapshot=prev_snap)
    return merged

def load_saved_meeting_sheet_data(prefer_drive=False):
    if prefer_drive:
        for fn in ["meeting_sheet_saved.json", "saved_meeting_sheet.json"]:
            remote = _fetch_latest_json_from_gdrive(fn, dict)
            if remote is not None:
                return remote
    candidates = [
        SAVED_MEETING_FILE,
        LOCAL_MEETING_FILE,
        os.path.join(BASE_DIR, "meeting_sheet_saved.json"),
        os.path.join(GDRIVE_SYNC_DIR, "meeting_sheet_saved.json"),
        os.path.join(GDRIVE_SYNC_DIR, "saved_meeting_sheet.json"),
        os.path.join(BASE_DIR, "meeting_data_cache.json")
    ]
    data = _load_newest_json_from_paths(candidates, expected_type=dict)
    return data if data is not None else {}

def save_meeting_sheet_data(data_dict):
    target_f = SAVED_MEETING_FILE if os.path.exists(os.path.dirname(SAVED_MEETING_FILE)) else LOCAL_MEETING_FILE
    try:
        _atomic_write_json(target_f, data_dict, keep_backups=3)
        _mirror_json_to_sync_cache(data_dict, "meeting_sheet_saved.json")
        _mirror_json_to_sync_cache(data_dict, "saved_meeting_sheet.json")
        upload_file_to_gdrive(target_f, "meeting_sheet_saved.json")
    except Exception:
        try:
            _atomic_write_json(LOCAL_MEETING_FILE, data_dict, keep_backups=3)
            _mirror_json_to_sync_cache(data_dict, "meeting_sheet_saved.json")
            _mirror_json_to_sync_cache(data_dict, "saved_meeting_sheet.json")
            upload_file_to_gdrive(LOCAL_MEETING_FILE, "meeting_sheet_saved.json")
        except Exception:
            pass

def merge_and_save_meeting_sheet(target_ym, cust_updates=None, reset_cust=None):
    """保存直前に最新JSONを読み直し、編集した月度・得意先分だけをマージ保存する"""
    is_local_share = os.path.exists(os.path.dirname(SAVED_MEETING_FILE))
    latest = load_saved_meeting_sheet_data(prefer_drive=True)
    if (not is_local_share) and (not latest) and str(globals().get("_LAST_GDRIVE_FETCH_STATUS", "")) == "error":
        return latest
    if target_ym not in latest or not isinstance(latest.get(target_ym), dict):
        latest[target_ym] = {}
    if reset_cust and reset_cust in latest[target_ym] and isinstance(latest[target_ym][reset_cust], dict):
        latest[target_ym][reset_cust].pop("custom_next_rows", None)
        latest[target_ym][reset_cust].pop("custom_next_other", None)
    if cust_updates:
        for cn, val in cust_updates.items():
            latest[target_ym][cn] = val
    save_meeting_sheet_data(latest)
    return latest

QUOTE_EXCEL_PRESETS_FILENAME = "quote_excel_presets.json"

def load_quote_excel_presets(prefer_drive=False):
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive(QUOTE_EXCEL_PRESETS_FILENAME, dict)
        if remote is not None:
            _mirror_json_to_sync_cache(remote, QUOTE_EXCEL_PRESETS_FILENAME)
            return remote
    candidates = [
        os.path.join(BASE_SHARE, QUOTE_EXCEL_PRESETS_FILENAME),
        os.path.join(GDRIVE_SYNC_DIR, QUOTE_EXCEL_PRESETS_FILENAME),
        os.path.join(BASE_DIR, QUOTE_EXCEL_PRESETS_FILENAME),
    ]
    data = _load_newest_json_from_paths(candidates, expected_type=dict)
    return data if isinstance(data, dict) else {}

def _save_quote_excel_presets_dict(presets_dict):
    is_local_share = os.path.exists(BASE_SHARE)
    target_f = os.path.join(BASE_SHARE, QUOTE_EXCEL_PRESETS_FILENAME) if is_local_share else os.path.join(GDRIVE_SYNC_DIR, QUOTE_EXCEL_PRESETS_FILENAME)
    wrote_path = None
    try:
        _atomic_write_json(target_f, presets_dict, keep_backups=3)
        _mirror_json_to_sync_cache(presets_dict, QUOTE_EXCEL_PRESETS_FILENAME)
        wrote_path = target_f
    except Exception:
        try:
            fb_p = os.path.join(GDRIVE_SYNC_DIR, QUOTE_EXCEL_PRESETS_FILENAME)
            _atomic_write_json(fb_p, presets_dict, keep_backups=3)
            wrote_path = fb_p
        except Exception:
            return False
    if is_local_share:
        try:
            upload_file_to_gdrive(wrote_path, QUOTE_EXCEL_PRESETS_FILENAME)
        except Exception:
            pass
        return True
    return bool(upload_file_to_gdrive(wrote_path, QUOTE_EXCEL_PRESETS_FILENAME))

def save_quote_excel_preset(preset_name, preset_cfg):
    """会社別Excel取込プリセットをDrive最新へマージ保存する"""
    nm = str(preset_name or "").strip()
    if not nm or not isinstance(preset_cfg, dict):
        return load_quote_excel_presets(prefer_drive=False), False
    is_local_share = os.path.exists(BASE_SHARE)
    latest = load_quote_excel_presets(prefer_drive=True)
    if (not is_local_share) and (not latest) and str(globals().get("_LAST_GDRIVE_FETCH_STATUS", "")) == "error":
        return latest, False
    merged = dict(latest)
    merged[nm] = dict(preset_cfg)
    ok = _save_quote_excel_presets_dict(merged)
    return merged, ok

def delete_quote_excel_preset(preset_name):
    """会社別Excel取込プリセットを1件削除する"""
    nm = str(preset_name or "").strip()
    is_local_share = os.path.exists(BASE_SHARE)
    latest = load_quote_excel_presets(prefer_drive=True)
    if (not is_local_share) and (not latest) and str(globals().get("_LAST_GDRIVE_FETCH_STATUS", "")) == "error":
        return latest, False
    merged = {k: v for k, v in latest.items() if k != nm}
    ok = _save_quote_excel_presets_dict(merged)
    return merged, ok

PROCUREMENT_EDITS_FILENAME = "procurement_shared_edits.json"

def load_saved_procurement_edits(prefer_drive=False):
    if prefer_drive:
        remote = _fetch_latest_json_from_gdrive(PROCUREMENT_EDITS_FILENAME, dict)
        if remote is not None:
            _mirror_json_to_sync_cache(remote, PROCUREMENT_EDITS_FILENAME)
            return remote
    candidates = [
        os.path.join(BASE_SHARE, PROCUREMENT_EDITS_FILENAME),
        os.path.join(GDRIVE_SYNC_DIR, PROCUREMENT_EDITS_FILENAME),
        os.path.join(BASE_DIR, PROCUREMENT_EDITS_FILENAME),
    ]
    data = _load_newest_json_from_paths(candidates, expected_type=dict)
    return data if isinstance(data, dict) else {}

def save_procurement_edits_data(data_dict):
    global _LAST_GDRIVE_UPLOAD_ERR
    share_f = os.path.join(BASE_SHARE, PROCUREMENT_EDITS_FILENAME)
    sync_f = os.path.join(GDRIVE_SYNC_DIR, PROCUREMENT_EDITS_FILENAME)
    base_copy_f = os.path.join(BASE_DIR, PROCUREMENT_EDITS_FILENAME)
    has_share = os.path.exists(BASE_SHARE)
    target_f = share_f if has_share else sync_f
    ok_drive = False
    ok_local_share = False
    try:
        _atomic_write_json(target_f, data_dict, keep_backups=3)
        if has_share and os.path.exists(share_f):
            ok_local_share = True
        if os.path.abspath(target_f) != os.path.abspath(sync_f):
            _mirror_json_to_sync_cache(data_dict, PROCUREMENT_EDITS_FILENAME)
        if os.path.exists(base_copy_f):
            try:
                _atomic_write_json(base_copy_f, data_dict, keep_backups=0)
            except Exception:
                pass
        ok_drive = bool(upload_file_to_gdrive(target_f, PROCUREMENT_EDITS_FILENAME))
    except Exception as _ex:
        _LAST_GDRIVE_UPLOAD_ERR = f"{type(_ex).__name__}: {_ex}"
        try:
            _atomic_write_json(sync_f, data_dict, keep_backups=3)
            ok_drive = bool(upload_file_to_gdrive(sync_f, PROCUREMENT_EDITS_FILENAME))
        except Exception as _ex2:
            _LAST_GDRIVE_UPLOAD_ERR = f"{type(_ex2).__name__}: {_ex2}"
    return ok_drive or ok_local_share

def merge_and_save_procurement_edits(sku_updates=None, delete_skus=None, clear_all=False):
    global _LAST_GDRIVE_UPLOAD_ERR
    if clear_all:
        latest = {}
    else:
        latest = load_saved_procurement_edits(prefer_drive=True)
        if not isinstance(latest, dict):
            latest = {}
        # クラウド環境でDrive読込に失敗しローカルにも既存データが無い場合、空から上書きして既存データを消去する事故を防止
        if (
            not os.path.exists(BASE_SHARE)
            and str(_LAST_GDRIVE_FETCH_STATUS or "").startswith("error:")
            and not latest
        ):
            _LAST_GDRIVE_UPLOAD_ERR = (
                f"既存データのGoogleドライブ読込に失敗したため上書き保護しました ({_LAST_GDRIVE_FETCH_STATUS})"
            )
            return latest, False
        if delete_skus:
            for k in delete_skus:
                latest.pop(str(k), None)
        if sku_updates:
            for k, val in sku_updates.items():
                if isinstance(val, dict):
                    cur = latest.get(str(k), {})
                    if not isinstance(cur, dict):
                        cur = {}
                    cur.update(val)
                    latest[str(k)] = cur
    ok = save_procurement_edits_data(latest)
    try:
        if "_load_shared_proc_edits_cached" in globals():
            _load_shared_proc_edits_cached.clear()
    except Exception:
        pass
    return latest, ok

def _split_pref_and_addr(full_addr_str, fallback_pref=""):
    s = str(full_addr_str or "").strip()
    if not s or s.lower() == "nan":
        return fallback_pref, ""
    # 先頭に都道府県（大阪府・東京都・北海道・京都府・〇〇県）があれば自動分離
    m = re.match(r'^(東京都|北海道|(?:京都|大阪)府|.{2,3}県)[\s\u3000]*(.*)$', s)
    if m:
        return m.group(1), m.group(2).strip()
    if fallback_pref and s.startswith(fallback_pref):
        return fallback_pref, s[len(fallback_pref):].strip()
    return fallback_pref, s

def _fmt_zip_hyphen(z_val):
    s = str(z_val or "").replace(".0", "").strip()
    if not s or s.lower() == "nan":
        return ""
    digits = re.sub(r'\D', '', s)
    if len(digits) == 7:
        return f"{digits[:3]}-{digits[3:]}"
    return s

def _get_b2b_token_anywhere():
    """どの表示モード（見積シミュレーター等）からでも設定済みのB2Bトークンを確実に取得する"""
    if "get_valid_b2b_access_token" in globals():
        try:
            t = get_valid_b2b_access_token()
            if t:
                return t
        except Exception:
            pass
    cand_paths = [
        os.path.join(GDRIVE_SYNC_DIR, "b2b_oauth_token.json"),
        os.path.join(BASE_DIR, "b2b_oauth_token.json"),
        os.path.join(BASE_SHARE, "b2b_oauth_token.json")
    ]
    for p in cand_paths:
        if os.path.exists(p):
            try:
                with open(p, "r", encoding="utf-8") as f:
                    d = json.load(f)
                if d and d.get("access_token"):
                    return str(d["access_token"]).strip()
            except Exception:
                pass
    # ローカルに無ければGoogleドライブから直接取得
    service, folder_id = get_gdrive_service_and_folder()
    if service and folder_id:
        try:
            from googleapiclient.http import MediaIoBaseDownload
            q = f"'{folder_id}' in parents and name = 'b2b_oauth_token.json' and trashed = false"
            res = service.files().list(
                q=q, fields="files(id, name)",
                supportsAllDrives=True, includeItemsFromAllDrives=True
            ).execute().get("files", [])
            if res:
                req = service.files().get_media(fileId=res[0]["id"], supportsAllDrives=True)
                fh = io.BytesIO()
                dl = MediaIoBaseDownload(fh, req)
                done = False
                while not done:
                    _, done = dl.next_chunk()
                d = json.loads(fh.getvalue().decode("utf-8", errors="replace"))
                if d and d.get("access_token"):
                    with open(os.path.join(GDRIVE_SYNC_DIR, "b2b_oauth_token.json"), "w", encoding="utf-8") as f_out:
                        json.dump(d, f_out, ensure_ascii=False, indent=2)
                    return str(d["access_token"]).strip()
        except Exception:
            pass
    return ""

SMAREGI_ORDER_SEQ_FILENAME = "smaregi_order_seq.json"
SAVED_SMAREGI_SEQ_FILE = os.path.join(BASE_SHARE, SMAREGI_ORDER_SEQ_FILENAME)
LOCAL_SMAREGI_SEQ_FILE = os.path.join(BASE_DIR, SMAREGI_ORDER_SEQ_FILENAME)


def _smaregi_order_date_prefix(ref_dt=None):
    """スマレジCSV注文番号の日付プレフィックス（西暦下1桁＋MMDD：例 2026/12/02 -> '61202', 2027/01/01 -> '70101'）"""
    dt = ref_dt or _now_jst_safe()
    return f"{dt.year % 10}{dt.strftime('%m%d')}"


def _load_smaregi_seq_map(prefer_drive=False):
    """日別800番台採番カウンタJSON（{prefix: last_used_seq}）を読み込む"""
    merged = {}
    local_data = _load_newest_json_from_paths(
        [
            SAVED_SMAREGI_SEQ_FILE,
            LOCAL_SMAREGI_SEQ_FILE,
            os.path.join(GDRIVE_SYNC_DIR, SMAREGI_ORDER_SEQ_FILENAME),
        ],
        expected_type=dict,
    )
    if isinstance(local_data, dict):
        for k, v in local_data.items():
            if str(k).isdigit() and len(str(k)) == 5:
                try:
                    merged[str(k)] = max(merged.get(str(k), 0), int(v))
                except Exception:
                    pass

    if prefer_drive:
        remote_data = _fetch_latest_json_from_gdrive(SMAREGI_ORDER_SEQ_FILENAME, dict)
        if isinstance(remote_data, dict):
            for k, v in remote_data.items():
                if str(k).isdigit() and len(str(k)) == 5:
                    try:
                        merged[str(k)] = max(merged.get(str(k), 0), int(v))
                    except Exception:
                        pass
            _mirror_json_to_sync_cache(merged, SMAREGI_ORDER_SEQ_FILENAME)
    return merged


def _save_smaregi_seq_map(seq_map):
    """日別800番台採番カウンタを直近30日分に整理して保存・Googleドライブ同期する"""
    clean_map = {}
    for k, v in (seq_map or {}).items():
        ks = str(k).strip()
        if ks.isdigit() and len(ks) == 5:
            try:
                clean_map[ks] = int(v)
            except Exception:
                pass
    # 肥大化防止（直近30キーのみ保持）
    if len(clean_map) > 30:
        for old_k in list(clean_map.keys())[:-30]:
            clean_map.pop(old_k, None)

    target_f = SAVED_SMAREGI_SEQ_FILE if os.path.exists(os.path.dirname(SAVED_SMAREGI_SEQ_FILE)) else LOCAL_SMAREGI_SEQ_FILE
    try:
        _atomic_write_json(target_f, clean_map, keep_backups=0)
        _mirror_json_to_sync_cache(clean_map, SMAREGI_ORDER_SEQ_FILENAME)
        upload_file_to_gdrive(target_f, SMAREGI_ORDER_SEQ_FILENAME)
    except Exception:
        try:
            _atomic_write_json(LOCAL_SMAREGI_SEQ_FILE, clean_map, keep_backups=0)
            _mirror_json_to_sync_cache(clean_map, SMAREGI_ORDER_SEQ_FILENAME)
            upload_file_to_gdrive(LOCAL_SMAREGI_SEQ_FILE, SMAREGI_ORDER_SEQ_FILENAME)
        except Exception:
            pass
    return clean_map


def _consume_smaregi_order_id(order_id_str):
    """スマレジCSV出力ボタンを押した際に、その注文番号を使用済みとして記録し次回を+1する"""
    s = str(order_id_str or "").strip()
    if len(s) < 8 or not s.isdigit():
        return
    prefix = s[:5]
    seq_num = int(s[5:])
    if seq_num < 800:
        return

    sess_used = dict(st.session_state.get("_local_used_smaregi_seq", {}) or {})
    sess_used[prefix] = max(int(sess_used.get(prefix, 0)), seq_num)
    st.session_state["_local_used_smaregi_seq"] = sess_used

    cur_map = _load_smaregi_seq_map(prefer_drive=True)
    cur_map[prefix] = max(int(cur_map.get(prefix, 0)), seq_num)
    _save_smaregi_seq_map(cur_map)


@st.cache_data(show_spinner=False, max_entries=4)
def _scan_b2b_cache_max_smaregi_seq(b2b_path, b2b_mtime, b2b_size, prefix):
    best = 799
    try:
        with open(b2b_path, "r", encoding="utf-8") as f:
            c_map = json.load(f).get("orders_map", {})
        for od in c_map.values():
            if not isinstance(od, dict):
                continue
            ec_id = str(od.get("ec_order_id", "") or "").strip()
            if ec_id.startswith(prefix) and len(ec_id) >= 8 and ec_id[5:].isdigit():
                seq_v = int(ec_id[5:])
                if seq_v >= 800 and seq_v > best:
                    best = seq_v
    except Exception:
        pass
    return best


def get_next_smaregi_order_id(ref_dt=None, check_drive=True):
    """スマレジCSV用注文番号を生成する（形式: 西暦下1桁 + MMDD + 800から連番 例: 61202800 -> 61202801 / 翌日 61203800 / 2027年 70101800）"""
    prefix = _smaregi_order_date_prefix(ref_dt=ref_dt)
    max_used = 799  # 800から開始

    # 1) 同一セッション内で直前に出力した番号
    sess_used = st.session_state.get("_local_used_smaregi_seq", {}) or {}
    try:
        max_used = max(max_used, int(sess_used.get(prefix, 799)))
    except Exception:
        pass

    # 2) 永続カウンタJSON（クラウド環境は20秒間隔でDrive最新も自動照合し他PCとの重複を防止）
    need_drive = False
    if check_drive and (not os.path.exists(BASE_SHARE)):
        now_t = time.time()
        last_chk = float(st.session_state.get("_smaregi_seq_drive_chk_ts", 0.0))
        if (now_t - last_chk) >= 20.0:
            st.session_state["_smaregi_seq_drive_chk_ts"] = now_t
            need_drive = True
    seq_map = _load_smaregi_seq_map(prefer_drive=need_drive)
    try:
        max_used = max(max_used, int(seq_map.get(prefix, 799)))
    except Exception:
        pass

    # 3) B2B受注キャッシュ内に同日800番台のEC注文番号が既に取り込まれていれば自動で追い越す（ファイル更新時のみ再走査）
    b2b_cache_p = os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json")
    if os.path.exists(b2b_cache_p):
        try:
            _b2b_max_s = _scan_b2b_cache_max_smaregi_seq(
                b2b_cache_p, os.path.getmtime(b2b_cache_p), os.path.getsize(b2b_cache_p), prefix
            )
            max_used = max(max_used, int(_b2b_max_s))
        except Exception:
            pass

    next_seq = max(800, max_used + 1)
    return f"{prefix}{next_seq}"

def register_order_directly_to_smaregi_api(csv_bytes_cp932):
    """生成した正規フォーマットの受注データをスマレジEC・B2B APIへ直接POST登録する"""
    tok = _get_b2b_token_anywhere()
    if not tok:
        return False, "スマレジEC・B2Bのアクセストークンが未設定です。"
    import urllib.request, urllib.parse
    df_ord = pd.read_csv(io.BytesIO(csv_bytes_cp932), encoding="cp932", dtype=str, keep_default_na=False)
    if df_ord.empty:
        return False, "登録する商品明細がありません。"
    r0 = df_ord.iloc[0]
    ec_oid = str(r0.get("EC注文番号", "")).strip()
    details_payload = []
    for idx, r in df_ord.iterrows():
        details_payload.append({
            "order_product_code": r.get("ご購入明細商品コード", ""),
            "product_code": r.get("ご購入明細商品コード", ""),
            "product_name": r.get("ご購入明細商品名", ""),
            "product_price_notax": int(clean_num(r.get("ご購入明細税抜単価", 0))),
            "product_price": int(clean_num(r.get("ご購入明細税込単価", 0))),
            "product_tax": int(clean_num(r.get("ご購入明細消費税", 0))),
            "product_tax_rate": 10,
            "product_quantity": int(clean_num(r.get("ご購入明細数量", 1))),
            "product_total": int(clean_num(r.get("ご購入明細金額", 0))),
            "product_tax_kbn": "0",
            "product_postage_kbn": "0",
            "product_daibiki_kbn": "0",
            "product_reg_flag": "商品"
        })
    order_payload = {
        "orders": [{
            "order_customer_id": r0.get("顧客ID", "-1"),
            "order_message": r0.get("要望等", ""),
            "order_name01": r0.get("注文者お名前(姓)", "ご担当者"),
            "order_name02": r0.get("注文者お名前(名)", "様"),
            "order_kana01": r0.get("注文者お名前(フリガナ・姓)", "ゴタントウシャ"),
            "order_kana02": r0.get("注文者お名前(フリガナ名)", "サマ"),
            "order_company_name": r0.get("注文者会社名", ""),
            "order_email": r0.get("注文者メールアドレス", ""),
            "order_email_type": "1",
            "order_tel": r0.get("注文者電話番号", ""),
            "order_fax": r0.get("注文者FAX", ""),
            "order_zip": r0.get("注文者郵便番号", ""),
            "order_pref": r0.get("注文者都道府県", ""),
            "order_addr01": r0.get("注文者住所1", ""),
            "order_addr02": r0.get("注文者住所2", ""),
            "order_sex": "1",
            "order_job": r0.get("注文者職種", ""),
            "subtotal": int(sum(clean_num(r.get("ご購入明細金額", 0)) for _, r in df_ord.iterrows())),
            "discount": 0,
            "deliv_fee": int(clean_num(r0.get("送料（税別）", 0))),
            "charge": int(clean_num(r0.get("手数料（税別）", 0))),
            "coupon_name": r0.get("クーポン名", ""),
            "ec_type": "16",
            "ec_order_id": ec_oid,
            "ec_shop_id": "1000",
            "ec_shop_name": "旭電機化成",
            "order_root": "1",
            "order_status": "1",
            "payment_id": r0.get("支払方法ID", "3"),
            "payment_status": "0",
            "deliv_id": "1",
            "reserve_type": "0",
            "plg_raku2_order_date": r0.get("注文日時", ""),
            "hasso_date": r0.get("出荷予定日", ""),
            "note": r0.get("ひとことメモ", ""),
            "note_attention": r0.get("伝達事項", ""),
            "shippings": [{
                "shipping_name01": r0.get("送付先お名前(姓)", "ご"),
                "shipping_name02": r0.get("送付先お名前(名)", "担当者"),
                "shipping_company_name": r0.get("送付先会社名", ""),
                "shipping_tel": r0.get("送付先電話番号", ""),
                "shipping_zip": r0.get("送付先郵便番号", ""),
                "shipping_pref": r0.get("送付先都道府県", ""),
                "shipping_addr01": r0.get("送付先住所1", ""),
                "shipping_addr02": r0.get("送付先住所2", ""),
                "shipping_date": r0.get("お届け日", "")
            }],
            "details": details_payload
        }]
    }
    headers = {
        "Authorization": f"Bearer {tok}",
        "Content-Type": "application/json; charset=utf-8"
    }
    body_bytes = json.dumps(order_payload, ensure_ascii=True).encode("utf-8")
    last_err = ""
    for ep in ["/api/v1/orders.php", "/api/v2/orders"]:
        try:
            req = urllib.request.Request(f"https://smilekidsb2b.com{ep}", data=body_bytes, headers=headers, method="POST")
            with urllib.request.urlopen(req, timeout=20) as resp:
                res_txt = resp.read().decode("utf-8", errors="replace")
                res_j = json.loads(res_txt)
            err_cd = str(res_j.get("error_cd", ""))
            if str(res_j.get("success", "")).lower() == "ok" and err_cd in ["", "N-0001"]:
                return True, f"注文番号（EC注文番号）: {ec_oid} でスマレジに直接登録しました！"
            last_err = f"{err_cd} {res_j.get('error_message', res_txt[:120])}".strip()
        except Exception as e:
            last_err = str(e)
    return False, f"スマレジAPIの仕様上、受注APIは検索（GET）のみ許可されているかエラーが返されました（応答: {last_err}）。隣の『🛒 CSV出力 (注文番号:{ec_oid})』ボタンから取り込んでください（AR列の注文番号は {ec_oid} で自動採番済みです）。"

def create_smaregi_order_csv_bytes(est_data, raw_title_map, std_price_map, override_ec_order_id=None):
    rows = []
    pay_map = {"銀行振込": 3, "代金引換": 2, "現行通り": 3, "掛け払い（月末締め翌月末払い）": 3}
    pay_id = pay_map.get(est_data.get("payment", ""), 3)
    now_dt_str = (datetime.utcnow() + timedelta(hours=9)).strftime("%Y/%m/%d %H:%M")
    ship_dt_str = (datetime.utcnow() + timedelta(hours=9)).strftime("%Y/%m/%d")
    deliv_dt_str = (datetime.utcnow() + timedelta(hours=9, days=1)).strftime("%Y/%m/%d")
    # ★スマレジCSV注文番号（西暦下1桁＋MMDD＋800番台連番：例 61202800）をAR列（EC注文番号）にセット
    auto_next_ec_oid = str(override_ec_order_id or "").strip() or get_next_smaregi_order_id()

    # 会社名から customer_master_df（注文者会社名シート）を検索（㈱や（株）やスペースの違いも吸収して照合）
    comp_raw = str(est_data.get("cust_comp", "") or "").strip()
    def _norm_c(txt):
        t = re.sub(r'[\s\u3000\xa0]+', '', str(txt or ""))
        return t.replace("株式会社", "㈱").replace("（株）", "㈱").replace("(株)", "㈱").replace("有限会社", "㈲").replace("（有）", "㈲")

    norm_comp = _norm_c(comp_raw)
    matched_m_row = None
    if norm_comp:
        _cm_fast = globals().get("est_cust_lookup_norm") or {}
        _cm_exact = globals().get("est_cust_lookup") or {}
        if comp_raw in _cm_exact:
            matched_m_row = _cm_exact[comp_raw]
        elif _norm_comp_key_strict(comp_raw) in _cm_fast:
            matched_m_row = _cm_fast[_norm_comp_key_strict(comp_raw)]
        elif "customer_master_df" in globals() and not customer_master_df.empty:
            c_col = "加盟店名" if "加盟店名" in customer_master_df.columns else customer_master_df.columns[0]
            for mr in customer_master_df.to_dict("records"):
                mc_name = str(mr.get(c_col, "")).strip()
                norm_mc = _norm_c(mc_name)
                if norm_mc and (norm_mc == norm_comp or norm_comp in norm_mc or norm_mc in norm_comp):
                    matched_m_row = mr
                    break

    def _m_val(col_candidates, fallback=""):
        if matched_m_row is not None:
            for cc in col_candidates:
                if cc in matched_m_row and pd.notna(matched_m_row[cc]):
                    v = str(matched_m_row[cc]).replace("_x000D_", "").strip()
                    if v and v.lower() != "nan":
                        return v
        return fallback

    # 1. 注文者お名前・フリガナ・メールアドレス・電話・FAX・職種
    cust_sei = str(est_data.get("cust_sei", "") or "").strip()
    if not cust_sei or cust_sei in ["ご担当者", "nan"]:
        cust_sei = _m_val(["責任者姓", "注文者お名前(姓)"], "ご担当者")
    cust_mei = str(est_data.get("cust_mei", "") or "").strip()
    if not cust_mei or cust_mei in ["様", "nan"]:
        cust_mei = _m_val(["責任者名", "注文者お名前(名)"], "様")

    cust_k_sei = str(est_data.get("cust_kana_sei", "") or "").strip() or _m_val(["責任者姓カナ", "注文者お名前(フリガナ・姓)", "マチダ"], "ゴタントウシャ")
    cust_k_mei = str(est_data.get("cust_kana_mei", "") or "").strip() or _m_val(["責任者名カナ", "注文者お名前(フリガナ名)"], "サマ")

    # ★必須エラー対策①：注文者メールアドレス（マスタにあればマスタ値、無ければ社内アドレスをセット）
    cust_email = str(est_data.get("cust_email", "") or "").strip()
    if not cust_email or cust_email.lower() == "nan":
        cust_email = _m_val(["メールアドレス", "注文者メールアドレス"], "smilekids-company@smile-asahi.co.jp")

    cust_tel = str(est_data.get("cust_tel", "") or "").strip() or _m_val(["電話番号", "注文者電話番号"], "")
    cust_fax = str(est_data.get("cust_fax", "") or "").strip() or _m_val(["FAX番号", "注文者FAX"], "")
    cust_post = _fmt_zip_hyphen(est_data.get("cust_post", "") or _m_val(["郵便番号", "注文者郵便番号"], ""))

    # ★必須エラー対策②：注文者都道府県 と 注文者住所1・住所2 の分離（6〜7行目と同じ形式）
    m_pref = _m_val(["都道府県", "注文者都道府県"], "")
    m_addr1 = _m_val(["住所１", "注文者住所1"], "")
    m_addr2 = _m_val(["住所２", "注文者住所2"], "")
    raw_c_addr = str(est_data.get("cust_addr", "") or est_data.get("cust_addr1", "") or "").strip()
    c_pref_in = str(est_data.get("cust_pref", "") or "").strip() or m_pref
    cust_pref, split_c_addr1 = _split_pref_and_addr(raw_c_addr, fallback_pref=c_pref_in)
    if not cust_pref:
        cust_pref = "大阪府"
    if m_addr1 and (not raw_c_addr or m_addr1 in raw_c_addr):
        cust_addr1 = m_addr1
        cust_addr2 = str(est_data.get("cust_addr2", "") or "").strip() or m_addr2
    else:
        cust_addr1 = split_c_addr1
        cust_addr2 = str(est_data.get("cust_addr2", "") or "").strip()

    # ★必須エラー対策③：送付先都道府県 と 送付先住所1・住所2 の分離（直送先変更時も住所から都道府県を自動抽出！）
    ship_comp = str(est_data.get("ship_comp", "") or comp_raw).strip()
    ship_post = _fmt_zip_hyphen(est_data.get("ship_post", "") or cust_post)
    ship_tel = str(est_data.get("ship_tel", "") or cust_tel).strip()
    raw_s_addr = str(est_data.get("ship_addr", "") or est_data.get("ship_addr1", "") or "").strip()
    ship_pref, split_s_addr1 = _split_pref_and_addr(raw_s_addr, fallback_pref="")
    if not ship_pref:
        ship_pref = cust_pref
    if raw_s_addr and raw_s_addr != raw_c_addr:
        ship_addr1 = split_s_addr1
        ship_addr2 = str(est_data.get("ship_addr2", "") or "").strip()
    else:
        ship_addr1 = cust_addr1
        ship_addr2 = cust_addr2

    # 職種コード（22列目）・クーポン名（ランク名）をExcel原本(order_r1)と同じルールで取得
    # ※order_r1 は『注文者会社名』17列目の「グループ番号」を参照（18列目の「加盟店コード」は使わない）
    job_code = clean_code_str(
        est_data.get("cust_job_id", "")
        or _m_val(["グループ番号", "職種", "職種ID", "注文者職種"], "")
    )
    if not job_code and "member_group_master_dict" in globals():
        g_info = lookup_group_info_by_comp(comp_raw, member_group_master_dict)
        job_code = clean_code_str(g_info.get("group_no", ""))

    # 規格あり商品（selectシート）の横軸・縦軸選択肢マップを取得（order_r1の109・110列目と完全一致）
    _spec_map_active = globals().get("select_spec_map") or {}
    if not _spec_map_active and "_get_order_r_master_zero_copy" in globals():
        try:
            _om_tmp, _, _ = _get_order_r_master_zero_copy()
            if isinstance(_om_tmp, dict) and _om_tmp.get("select_spec_dict"):
                _spec_map_active = _om_tmp["select_spec_dict"]
        except Exception:
            pass

    raw_rank = _m_val(["加盟店ランク", "クーポン名"], "") or str(est_data.get("rank_name", "") or "").strip()
    coupon_nm = str(raw_rank).split(":")[-1].strip() if ":" in str(raw_rank) else str(raw_rank).strip()

    ship_fee = int(clean_num(est_data.get("shipping_fee", 0)))
    cod_fee = int(clean_num(est_data.get("cod_fee", 0)))

    # ★5行目エラー（BEOC01C000044）対策：商品コードが空欄の行は絶対に出力しない
    valid_items = [
        it for it in est_data.get("items", [])
        if clean_code_str(it.get("商品コード", "")) and int(clean_num(it.get("数量", 0))) > 0
    ]

    for item in valid_items:
        sku = clean_code_str(item.get("商品コード", ""))
        qty = int(clean_num(item.get("数量", 1)))
        unit_p = int(clean_num(item.get("見積単価", 0)))
        line_amt = unit_p * qty
        unit_tax = int(round(unit_p * 0.10))
        unit_tax_in = unit_p + unit_tax
        row_total = line_amt + ship_fee + cod_fee

        jan = str(item.get("JANコード", "") or "").strip() or str(jan_master_dict.get(sku, "")).strip()
        clean_name = str(item.get("商品名", "") or "").strip()
        full_prod_name = (raw_title_map or {}).get(sku, "")
        if not full_prod_name:
            full_prod_name = f"【{sku}】{clean_name}（{jan}）" if jan else f"【{sku}】{clean_name}"
        elif jan and jan not in full_prod_name:
            full_prod_name = f"{full_prod_name}（{jan}）"

        # 6〜7行目と同じく標準販売価格が空欄なら 0 をセット
        std_p_raw = (std_price_map or {}).get(sku, 0)
        std_p = int(clean_num(std_p_raw)) if std_p_raw not in ["", None] else 0

        _spec_pair = _spec_map_active.get(sku) if isinstance(_spec_map_active, dict) else None
        spec_h = str(_spec_pair[0]) if (_spec_pair and len(_spec_pair) >= 1 and _spec_pair[0]) else ""
        spec_v = str(_spec_pair[1]) if (_spec_pair and len(_spec_pair) >= 2 and _spec_pair[1]) else ""

        r_dict = {col: "" for col in ORDER_CSV_COLUMNS}
        r_dict.update({
            '顧客ID': -1,
            '要望等': est_data.get("memo", ""),
            '注文者お名前(姓)': cust_sei,
            '注文者お名前(名)': cust_mei,
            '注文者お名前(フリガナ・姓)': cust_k_sei,
            '注文者お名前(フリガナ名)': cust_k_mei,
            '注文者会社名': comp_raw,
            '注文者メールアドレス': cust_email,
            '注文者メールアドレスタイプ': 1,
            '注文者電話番号': cust_tel,
            '注文者FAX': cust_fax,
            '注文者郵便番号': cust_post,
            '注文者都道府県': cust_pref,
            '注文者住所1': cust_addr1,
            '注文者住所2': cust_addr2,
            '注文者性別ID': 1,
            '注文者性別': "男性",
            '注文者職種': job_code,
            '商品合計': line_amt,
            '調整額': 0, 'うち割引額１': 0, 'うち割引額２': 0, 'うち割引額３': 0, 'うちその他調整額': 0,
            '合計額': row_total,
            '送料（税別）': ship_fee,
            '手数料（税別）': cod_fee,
            'クーポン名': coupon_nm,
            'クーポン利用': 0, 'ポイント利用': 0,
            '請求額': row_total,
            '消費税額': unit_tax,
            '入金額': 0,
            'EC種類': 16,
            'EC注文番号': auto_next_ec_oid,
            'EC店舗ID': 1000, 'EC店舗名': "旭電機化成",
            '販売ルートID': 1, '受注ステータス': 1, '支払方法ID': pay_id, '決済ステータス': 0, '配送方法ID': 1,
            '配送区分': 0, '申込番号種類': 0,
            '注文日時': est_data.get("created_at", now_dt_str),
            '出荷予定日': ship_dt_str,
            'ひとことメモ': est_data.get("hitokoto", ""),
            '伝達事項': est_data.get("memo", ""),
            '再計算フラグ': 1,
            '送付先お名前(姓)': "ご",
            '送付先お名前(名)': "担当者",
            '送付先会社名': ship_comp,
            '送付先電話番号': ship_tel,
            '送付先郵便番号': ship_post,
            '送付先都道府県': ship_pref,
            '送付先住所1': ship_addr1,
            '送付先住所2': ship_addr2,
            'お届け日': deliv_dt_str,
            '出力フラグ(受注伝票)': 0, '出力フラグ(お手紙)': 0, '出力フラグ(納品書)': 1,
            '出力フラグ(領収書)': 0, '出力フラグ(請求書)': 0, '出力フラグ(EMS)': 0, '出力フラグ(送り状)': 0,
            'ご購入明細商品コード': sku,
            'ご購入明細商品名': full_prod_name,
            'ご購入明細消費税区分': "別",
            'ご購入明細規格名(横軸選択肢)': spec_h,
            'ご購入明細規格名(縦軸選択肢)': spec_v,
            'ご購入明細消費税課税規則': 3,
            'ご購入明細送料区分': "別",
            'ご購入明細手数料区分': "別",
            'ご購入明細税抜単価': unit_p,
            'ご購入明細税込単価': unit_tax_in,
            'ご購入明細消費税': unit_tax,
            'ご購入明細消費税率': 10,
            'ご購入明細数量': qty,
            'ご購入明細金額': line_amt,
            'ご購入明細定期区分': "商品",
            'ご購入明細標準販売価格': std_p,
            '消費税計算区分': "伝票単位(B)"
        })
        for flag_col in [
            '出力済(受注伝票)', '出力済(お手紙)', '出力済(納品書)', '出力済(領収書)', '出力済(請求書)',
            '出力済(EMS)', '出力済(送り状)', '出力済(後払い取引登録)', '出力済(後払い出荷登録)',
            '出力済(配送指示伝票)', '出力済(モール連携出荷)', '出力済(モール連携処理済)',
            'メール送信済(サンクス)', 'メール送信済(入金確認)', 'メール送信済(発送完了)',
            'メール送信済(フォロー)', 'メール送信済(その他１)', 'メール送信済(その他２)'
        ]:
            r_dict[flag_col] = 0
        rows.append(r_dict)

    out_df = pd.DataFrame(rows, columns=ORDER_CSV_COLUMNS)
    return out_df.to_csv(index=False, encoding="cp932", lineterminator="\r\n", errors="replace").encode("cp932")
def _read_single_csv(f, explicit_name=None):
    fname = explicit_name if explicit_name else str(f)
    bname = os.path.basename(fname)
    path_date = None
    ym_match = re.search(r'(\d{4})年?[/\\_]?(\d{1,2})月?[/\\_]?yayoi_(\d{2})(\d{2})', fname, re.IGNORECASE)
    if ym_match:
        y, m, md_m, md_d = ym_match.groups()
        path_date = f"{y}{md_m}{md_d}"
    else:
        y_m = re.search(r'(\d{4})年', fname)
        d_m = re.search(r'yayoi_(\d{2})(\d{2})', fname, re.IGNORECASE)
        if y_m and d_m:
            path_date = f"{y_m.group(1)}{d_m.group(1)}{d_m.group(2)}"
        elif d_m:
            mm_str, dd_str = d_m.group(1), d_m.group(2)
            mm_int = int(mm_str) if mm_str.isdigit() else _now_jst_safe().month
            inferred_y = _infer_fiscal_year_for_month(mm_int)
            path_date = f"{inferred_y}{mm_str}{dd_str}"

    for enc in ["cp932", "shift_jis", "utf-8", "utf-8-sig"]:
        try:
            if hasattr(f, "seek"): f.seek(0)
            d = pd.read_csv(f, encoding=enc, encoding_errors="replace", low_memory=False)
            if d.empty:
                continue
            cols = [str(c).strip() for c in d.columns]
            has_header = any(any(k in c for k in ["商品", "得意先", "数量", "単価", "金額", "日付", "売上", "伝票"]) for c in cols)

            if not has_header and len(cols) >= 20:
                if hasattr(f, "seek"): f.seek(0)
                d = pd.read_csv(f, encoding=enc, encoding_errors="replace", header=None, low_memory=False)
                # ★修正：M列（0始まりで12番目）を確実に「担当者コード」として取得する
                col_map = {3: "売上日", 5: "得意先名", 12: "担当者コード", 14: "商品コード", 15: "商品名", 19: "数量", 21: "単価", 22: "金額"}
                d = d.rename(columns={idx: name for idx, name in col_map.items() if idx < len(d.columns)})
                cols = [str(c).strip() for c in d.columns]

            # ★M列（iloc[:, 12]）に担当コード（1〜12）が入っている場合はそれを最優先で保持する
            if len(d.columns) > 12:
                m_col_series = d.iloc[:, 12].apply(convert_staff_name)
                if m_col_series.isin(list(STAFF_MAP.values())).any():
                    d["_m_col_staff"] = m_col_series

            qty_cols = [c for c in cols if "数量" in c]
            d["_auto_qty"] = d[qty_cols[0]].apply(clean_num) if qty_cols else (d.iloc[:, 19].apply(clean_num) if len(cols) >= 20 else 0.0)
            price_cols = [c for c in cols if "単価" in c]
            d["_auto_price"] = d[price_cols[0]].apply(clean_num) if price_cols else (d.iloc[:, 21].apply(clean_num) if len(cols) >= 22 else 0.0)
            amt_cols = [c for c in cols if c in ["金額", "売上金額", "販売金額"]]
            if amt_cols:
                d["_auto_amt"] = d[amt_cols[0]].apply(clean_num)
                d["_auto_amt"] = d.apply(lambda r: (r["_auto_qty"] * r["_auto_price"]) if r["_auto_amt"] == 0 and r["_auto_price"] > 0 else r["_auto_amt"], axis=1)
            else:
                d["_auto_amt"] = d["_auto_qty"] * d["_auto_price"]
            d["_fallback_date"] = path_date
            d["_source_file"] = bname
            return d
        except Exception:
            continue
    return None

# _parse_ym_from_filename_or_override は core.sales_calc からインポート済み

def _read_amazon_seller_csv(f, explicit_name=None, override_ym=None):
    fname = explicit_name if explicit_name else str(f)
    if _is_amazon_ad_csv_name(fname):
        return None
    for enc_err in ("strict", "replace"):
        for enc in ["utf-8-sig", "utf-8", "cp932", "shift_jis"]:
            try:
                if hasattr(f, "seek"):
                    f.seek(0)
                d = pd.read_csv(f, encoding=enc, encoding_errors=enc_err, low_memory=False)
                if d.empty:
                    continue
                parsed = _parse_amazon_seller_dataframe(d, fname, override_ym=override_ym)
                if parsed is not None:
                    return parsed
                if enc_err == "strict":
                    # 厳密デコード成功かつAmazonセラー形式でないCSV（弥生CSV等）は誤読防止のため即拒否
                    return None
            except UnicodeDecodeError:
                continue
            except Exception:
                continue
    return None

# _parse_raw_df_to_standard / finalize_sales_df は core.sales_calc からインポート済み

@st.cache_data(ttl=(86400 if LOCAL_MEETING_MODE else 120), show_spinner=False, max_entries=1)
def _get_data_files_signature():
    sig = []
    scan_dirs = [GDRIVE_SYNC_DIR, BASE_DIR]
    if os.path.exists(BASE_SHARE) and os.path.abspath(BASE_SHARE) != os.path.abspath(BASE_DIR):
        scan_dirs.append(BASE_SHARE)
    amz_local_root = os.path.join(BASE_SHARE, "アマゾン売上")
    if os.path.exists(amz_local_root):
        for r_dir, dirnames, _ in os.walk(amz_local_root):
            dirnames[:] = [dn for dn in dirnames if "日別" not in dn]
            scan_dirs.append(r_dir)
    for d in scan_dirs:
        if os.path.exists(d):
            for fn in sorted(os.listdir(d)):
                if fn.lower().endswith((".csv", ".parquet", ".xlsx")):
                    full_p = os.path.join(d, fn)
                    try:
                        sig.append(f"{fn}_{int(os.path.getmtime(full_p))}_{os.path.getsize(full_p)}")
                    except Exception:
                        pass
    return "|".join(sig)

# _dedupe_amazon_seller_monthly は core.sales_calc からインポート済み


@st.cache_resource(show_spinner=False, max_entries=1)
def load_and_prep_data(file_sig=""):
    import gc
    gc.collect()
    cost_path, cost_mtime = get_cost_master_file_info()
    cost_master = {}
    cached_df = pd.DataFrame()
    existing_sources = set()
    existing_date_sources = set()
    gdrive_pq = os.path.join(GDRIVE_SYNC_DIR, "sales_cache.parquet")
    share_pq = os.path.join(BASE_SHARE, "sales_cache.parquet")
    cache_candidates = []
    _seen_pq_p = set()
    for _cand_pq in [share_pq, gdrive_pq, CACHE_FILE]:
        _npq = os.path.normpath(os.path.abspath(_cand_pq))
        if _npq not in _seen_pq_p:
            _seen_pq_p.add(_npq)
            cache_candidates.append(_cand_pq)

    existing_pqs = []
    for cf in cache_candidates:
        if os.path.exists(cf):
            try:
                existing_pqs.append((cf, os.path.getmtime(cf), os.path.getsize(cf)))
            except Exception:
                pass

    # 最優先（Drive同期済または共有フォルダ）の最新Parquetが他候補以上のサイズ＆新しさなら1本のみ読込（30万行×2の重複読込＆メモリ倍増を回避）
    if len(existing_pqs) >= 2:
        p0, mt0, sz0 = existing_pqs[0]
        max_other_sz = max(x[2] for x in existing_pqs[1:])
        max_other_mt = max(x[1] for x in existing_pqs[1:])
        if sz0 >= int(max_other_sz * 0.95) and mt0 >= (max_other_mt - 60):
            read_targets = [p0]
        else:
            read_targets = [x[0] for x in existing_pqs]
    else:
        read_targets = [x[0] for x in existing_pqs]

    loaded_pqs = []
    for cf in read_targets:
        try:
            tmp_df = pd.read_parquet(cf)
            if not tmp_df.empty:
                loaded_pqs.append(tmp_df)
        except Exception:
            if cf == gdrive_pq:
                try:
                    os.remove(cf)
                except Exception:
                    pass
    # 単一読込が万一失敗した場合は残り候補へ安全フォールバック
    if not loaded_pqs and len(read_targets) < len(existing_pqs):
        for cf, _, _ in existing_pqs:
            if cf in read_targets:
                continue
            try:
                tmp_df = pd.read_parquet(cf)
                if not tmp_df.empty:
                    loaded_pqs.append(tmp_df)
            except Exception:
                pass

    _purged_ad_rows = False
    _purged_bad_amz_cached = False
    if loaded_pqs:
        cleaned_pqs = []
        for _pq_d in loaded_pqs:
            if "_source_file" in _pq_d.columns:
                _ad_m = _pq_d["_source_file"].fillna("").astype(str).map(_is_amazon_ad_csv_name)
                if _ad_m.any():
                    _pq_d = _pq_d[~_ad_m].copy()
                    _purged_ad_rows = True
            _pq_d, _pm = _purge_mismatched_year_amazon_seller_rows(_pq_d)
            _pq_d, _pf = _purge_future_amazon_seller_rows(_pq_d)
            if _pm or _pf:
                _purged_bad_amz_cached = True
            if not _pq_d.empty:
                cleaned_pqs.append(_pq_d)
        loaded_pqs = cleaned_pqs

    if len(loaded_pqs) == 1:
        cached_df = loaded_pqs[0]
    elif len(loaded_pqs) >= 2:
        loaded_pqs.sort(key=lambda x: len(x), reverse=True)
        cached_df = loaded_pqs[0]
        for other_pq in loaded_pqs[1:]:
            if "_source_file" in cached_df.columns and "_source_file" in other_pq.columns and "日付" in cached_df.columns and "日付" in other_pq.columns:
                base_amz_yms = set(cached_df.loc[cached_df["得意先名"].astype(str) == "アマゾンセラー", "年月"].dropna().astype(str)) if ("得意先名" in cached_df.columns and "年月" in cached_df.columns) else set()
                base_keys = set(zip(cached_df["日付"].astype(str), cached_df["_source_file"].astype(str).map(lambda s: re.sub(r'^amz_', '', s))))
                other_keys = list(zip(other_pq["日付"].astype(str), other_pq["_source_file"].astype(str).map(lambda s: re.sub(r'^amz_', '', s))))
                other_is_dup_amz = (
                    (other_pq["得意先名"].astype(str) == "アマゾンセラー") & (other_pq["年月"].astype(str).isin(base_amz_yms))
                    if ("得意先名" in other_pq.columns and "年月" in other_pq.columns) else pd.Series([False] * len(other_pq), index=other_pq.index)
                )
                mask_missing = [(k not in base_keys) and (not is_da) for k, is_da in zip(other_keys, other_is_dup_amz.tolist())]
                missing_part = other_pq[mask_missing]
                if not missing_part.empty:
                    cached_df = pd.concat([cached_df, missing_part], ignore_index=True)

    existing_amz_yms = set()
    if not cached_df.empty and "_source_file" in cached_df.columns:
        existing_sources = set(cached_df["_source_file"].dropna().astype(str).unique())
        if "得意先名" in cached_df.columns and "年月" in cached_df.columns:
            existing_amz_yms = set(cached_df.loc[cached_df["得意先名"].astype(str) == "アマゾンセラー", "年月"].dropna().astype(str))
        if "日付" in cached_df.columns:
            # ★重要：「2025/11/11 の yayoi_1111.csv」と「2026/11/11 の yayoi_1111.csv」を明確に区別する！
            existing_date_sources = set(zip(cached_df["日付"].fillna("").astype(str), cached_df["_source_file"].fillna("").astype(str)))

    pq_mtime = max([os.path.getmtime(cf) for cf in cache_candidates if os.path.exists(cf)] + [0])

    raw_candidates = []
    for search_root in [GDRIVE_SYNC_DIR, BASE_SHARE, BASE_DIR]:
        if os.path.exists(search_root):
            raw_candidates.extend(glob.glob(os.path.join(search_root, "*.csv")))

    amz_folder_root = os.path.join(BASE_SHARE, "アマゾン売上")
    if os.path.exists(amz_folder_root):
        for _ap in glob.glob(os.path.join(amz_folder_root, "**", "*.csv"), recursive=True):
            _norm_ap = os.path.abspath(_ap).replace("\\", "/")
            if "/日別/" in _norm_ap:
                continue
            raw_candidates.append(_ap)

    unique_by_name = {}
    for f in raw_candidates:
        bname = os.path.basename(f)
        norm_key = re.sub(r'^amz_', '', bname)
        if "アマゾン売上" in os.path.abspath(f) and not re.search(r'20\d{2}', norm_key):
            parent_dir_name = os.path.basename(os.path.dirname(os.path.abspath(f)))
            if re.match(r'^20\d{2}年?$', parent_dir_name):
                norm_key = f"{parent_dir_name}_{norm_key}"
        if norm_key not in unique_by_name:
            unique_by_name[norm_key] = f
        else:
            try:
                if os.path.getmtime(f) > os.path.getmtime(unique_by_name[norm_key]):
                    unique_by_name[norm_key] = f
            except Exception:
                if GDRIVE_SYNC_DIR in os.path.abspath(f):
                    unique_by_name[norm_key] = f

    csv_candidates = []
    for norm_key in sorted(unique_by_name.keys()):
        f = unique_by_name[norm_key]
        bname = os.path.basename(f)
        if bname.startswith("order_") or bname.startswith("item_class_lotmember") or "ランク" in bname or "ロジザード" in bname or "在庫" in bname or _is_amazon_ad_csv_name(f) or _is_rakuten_item_csv_name(f):
            continue
        _abs_f_norm = os.path.abspath(f).replace("\\", "/")
        if (
            AMZ_DAILY_STORE_DIR in os.path.abspath(f)
            or AMZ_DAILY_SYNC_DIR in os.path.abspath(f)
            or "/日別/" in _abs_f_norm
            or re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', bname)
            or re.match(r'^\d{1,2}[-_]\d{1,2}\.csv$', norm_key)
        ):
            continue

        is_amz_monthly = bname.startswith("amz_") or ("アマゾン売上" in os.path.abspath(f))

        # yayoi_MMDD.csv の場合、今年の推定日付（例: 2026/11/11）がすでにキャッシュにあるか確認する
        m_yayoi = re.search(r'yayoi_(\d{2})(\d{2})', bname, re.IGNORECASE)
        if m_yayoi:
            mm_s, dd_s = m_yayoi.group(1), m_yayoi.group(2)
            inf_y = _infer_fiscal_year_for_month(int(mm_s))
            expected_dt_str = f"{inf_y}/{mm_s}/{dd_s}"
            if (expected_dt_str, bname) not in existing_date_sources:
                csv_candidates.append(f)
        elif is_amz_monthly:
            # アマゾン月次CSVは軽量のため、未取込・更新済・直近2ヶ月分は毎回最新を読み直して差分反映する
            _now_j = _now_jst_safe()
            _cur_ym_s = _now_j.strftime("%Y年%m月")
            _prev_ym_s = (_now_j.replace(day=1) - timedelta(days=1)).strftime("%Y年%m月")
            _fy_i, _fm_i = _parse_ym_from_filename_or_override(f)
            _cand_ym_s = f"{_fy_i}年{_fm_i:02d}月"
            if (
                (bname not in existing_sources and norm_key not in existing_sources)
                or (_cand_ym_s not in existing_amz_yms)
                or (os.path.getmtime(f) > pq_mtime)
                or (_cand_ym_s in (_cur_ym_s, _prev_ym_s))
            ):
                csv_candidates.append(f)
        else:
            if bname not in existing_sources:
                csv_candidates.append(f)

    new_yayoi_df = pd.DataFrame()
    new_amz_df = pd.DataFrame()
    if csv_candidates:
        yayoi_files = [f for f in csv_candidates if "yayoi" in os.path.basename(f).lower()]
        amz_files = [
            f for f in csv_candidates
            if f not in yayoi_files and _is_amazon_monthly_csv_candidate(f)
        ]
        if not yayoi_files and not amz_files:
            yayoi_files = csv_candidates

        if yayoi_files:
            with ThreadPoolExecutor(max_workers=8) as executor:
                res_list = list(executor.map(_read_single_csv, yayoi_files))
            valid_res = [d for d in res_list if d is not None and not d.empty]
            if valid_res:
                new_yayoi_df = _parse_raw_df_to_standard(pd.concat(valid_res, ignore_index=True))

        if amz_files:
            amz_best_by_ym = {}
            for af in amz_files:
                ad = _read_amazon_seller_csv(af)
                if ad is None or ad.empty:
                    continue
                ym_k = str(ad["年月"].iloc[0])
                norm_bn = re.sub(r'^amz_', '', os.path.basename(af))
                is_sp = 1 if ("アマゾンセラー売上" in norm_bn) else 0
                try:
                    af_mt = os.path.getmtime(af)
                except Exception:
                    af_mt = 0.0
                cand_score = (int(ad["数量"].sum()), int(ad["金額"].sum()), af_mt, is_sp)
                if ym_k not in amz_best_by_ym or cand_score > amz_best_by_ym[ym_k][0]:
                    amz_best_by_ym[ym_k] = (cand_score, ad)
            if amz_best_by_ym:
                new_amz_df = pd.concat([v[1] for v in amz_best_by_ym.values()], ignore_index=True)

    # もし同じ（日付, _source_file）のデータが既にあれば重複しないように入れ替える（昨年の同名ファイルは絶対に消さない！）
    if not cached_df.empty and not new_yayoi_df.empty:
        new_keys = set(zip(new_yayoi_df["日付"].astype(str), new_yayoi_df["_source_file"].astype(str)))
        old_keys = list(zip(cached_df["日付"].astype(str), cached_df["_source_file"].astype(str)))
        cached_df = cached_df[[k not in new_keys for k in old_keys]].copy()

    _amz_actually_changed = False
    if not new_amz_df.empty:
        if cached_df.empty:
            _amz_actually_changed = True
        else:
            accepted_parts = []
            replace_yms = set()
            for ym_v, new_m in new_amz_df.groupby("年月", sort=False):
                old_m = cached_df[(cached_df["得意先名"] == "アマゾンセラー") & (cached_df["年月"] == ym_v)]
                if _should_replace_amazon_monthly_cache(old_m, new_m):
                    accepted_parts.append(new_m)
                    replace_yms.add(ym_v)
            if accepted_parts:
                _amz_actually_changed = True
                cached_df = cached_df[~((cached_df["得意先名"] == "アマゾンセラー") & (cached_df["年月"].isin(replace_yms)))].copy()
                new_amz_df = pd.concat(accepted_parts, ignore_index=True)
            else:
                # 変更なしまたは安全ガードで保護時は既存の確定済キャッシュ行（単価原価・粗利計算済）を維持する
                new_amz_df = pd.DataFrame()

    all_parts = [d for d in [cached_df, new_yayoi_df, new_amz_df] if d is not None and not d.empty]
    df = pd.concat(all_parts, ignore_index=True) if all_parts else pd.DataFrame()

    _purged_dup_amz_rows = False
    _purged_future_amz_rows = False
    if not df.empty:
        df, _purged_dup_amz_rows = _dedupe_amazon_seller_monthly(df)
        df, _purged_mis_post = _purge_mismatched_year_amazon_seller_rows(df)
        df, _purged_fut_post = _purge_future_amazon_seller_rows(df)
        _purged_future_amz_rows = bool(_purged_bad_amz_cached or _purged_mis_post or _purged_fut_post)
        _has_nan_cost_cols = any(
            df[c].isna().any() for c in ("単価原価", "原価合計", "粗利額") if c in df.columns
        )
        has_new_csvs = (not new_yayoi_df.empty) or _amz_actually_changed or _purged_ad_rows or _purged_dup_amz_rows or _purged_future_amz_rows or _has_nan_cost_cols
        required_cols_ok = all(c in df.columns for c in ("日付_dt", "単価原価", "原価合計", "粗利額")) and (not _has_nan_cost_cols)
        cost_updated_after_pq = bool(cost_mtime and pq_mtime and (cost_mtime > pq_mtime + 1))

        if has_new_csvs or (not required_cols_ok) or cost_updated_after_pq:
            # 新規CSV追加・初回・原価マスタ更新時のみ order_r を開いて再計算
            cost_master = load_cost_master(cost_path, cost_mtime)
            jan_path, jan_mtime = get_jan_file_info()
            _, jan_title_dict_local, _ = load_jan_master_v2(jan_path, jan_mtime)
            name_lookup = dict(jan_title_dict_local or {})
            valid_names = df[(df["商品名"].notna()) & (df["商品名"].astype(str) != df["商品コード"].astype(str)) & (df["商品名"].astype(str).str.strip() != "")]
            if not valid_names.empty:
                name_lookup.update(valid_names.drop_duplicates("商品コード").set_index("商品コード")["商品名"].to_dict())
            df = finalize_sales_df(df, cost_master, name_lookup)
            _can_sync_back_pq = os.path.exists(BASE_SHARE) or os.path.exists(os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json"))
            if (has_new_csvs or cost_updated_after_pq) and _can_sync_back_pq:
                try:
                    save_parquet_and_sync(df, CACHE_FILE, "sales_cache.parquet")
                except Exception:
                    pass
        else:
            # 高速起動パス：すでに確定済みのParquetを最小メモリ変換だけで即返す
            if not pd.api.types.is_datetime64_any_dtype(df["日付_dt"]):
                df["日付_dt"] = pd.to_datetime(df["日付_dt"], errors="coerce")
        # 省メモリ最適化（int64→int32 / float64→float32 へ安全ダウンキャスト）
        for _ic in ("数量", "単価", "金額", "原価合計", "粗利額"):
            if _ic in df.columns and pd.api.types.is_integer_dtype(df[_ic]):
                try:
                    _mn, _mx = int(df[_ic].min()), int(df[_ic].max())
                    if -2_100_000_000 <= _mn and _mx <= 2_100_000_000:
                        df[_ic] = df[_ic].astype("int32")
                except Exception:
                    pass
        if "単価原価" in df.columns and pd.api.types.is_float_dtype(df["単価原価"]):
            try:
                df["単価原価"] = df["単価原価"].astype("float32")
            except Exception:
                pass
        gc.collect()
    return df, len(csv_candidates), cost_master

def render_universal_table(df_data, max_h=600):
    if df_data is None or df_data.empty:
        st.info("該当するデータがありません。")
        return
    center_cols = {"番号", "順位", "優先", "日付", "販売期間", "最終売上日", "初回売上日", "未販売期間", "目標達成率", "通期進捗率", "前年比", "粗利率", "構成比", "倉庫", "センター", "判定", "受注日", "納入期日", "チャネル", "状態", "ROAS", "損益分岐ROAS", "ACOS", "CVR", "実効粗利率", "検索上部IS", "V_ROAS", "S_ROAS", "費用構成比", "売上構成比", "前回ROAS", "今回ROAS", "ROAS変動", "前回比ROAS", "変化率", "年月", "月度", "区分", "平均CPC", "平均CVR", "ベンダーROAS", "セラーROAS", "受注ID", "EC注文番号", "受注日時", "出荷予定日", "ステータス", "見込達成率(残含)", "出荷日", "出荷日時(JST)", "Amazon注文番号", "出荷ID", "出荷明細ID", "お届け予定日", "通貨", "配送チャネル", "注文日", "注文日時(JST)", "注文ステータス", "明細ステータス", "ASIN", "（子）ASIN", "おすすめ率", "利益率", "金額種別", "B2B注文", "配送経路", "配送レベル", "販売チャネル", "手数料根拠", "データ元", "更新日時", "転換率", "直帰率", "離脱率", "お気に入り率", "商品リピート率", "評価", "在庫0日", "診断区分", "自社区分", "年"}
    left_cols = {
        "得意先名", "商品コード", "商品名", "商品番号", "ランク名", "担当者", "客先名", "販売価格帯",
        "提案商品名", "提案者", "進捗ステータス", "資料", "目標時期", "進捗メモ", "更新日時",
        "キャンペーン名", "原価根拠", "整理方針", "ROAS帯", "ターゲティング", "NEWS区分", "商品概要", "備考", "受注番号", "SKU", "タイトル", "社内商品名", "フルフィルメントセンター", "配送業者", "追跡番号", "都道府県", "商品管理番号", "親ジャンル", "ジャンル", "売れない原因・診断詳細", "推奨改善アクション",
        "主な伸長要因（得意先）", "主な減少要因（得意先）", "主な伸長要因（品番）", "主な減少要因（品番）",
        "提案チャンス（未導入品番）", "未導入のおすすめ商品（上位）", "同時購入（定番セット）", "改善ヒント",
        "アクション提案", "前年主力商品", "定番リピート商品", "欠品リスク", "提案状況",
        "おすすめ理由", "提案理由", "提案ID", "元資料", "シート名", "最新コメント",
        "概要・メモ", "導入ギャップ", "未導入品番", "未導入の会社", "関連資料", "診断・アクション", "比較項目",
        "安全チェック", "自動判定", "現行根拠", "採用根拠", "原価判定", "過去購入先（提案候補）", "即納可否", "対象区分", "同社過去見積", "同社過去売上",
    }
    narrow_cols = {"番号", "順位", "優先"}
    col_max_map = compute_column_max_positive(df_data)

    header_cells = []
    for c in df_data.columns:
        align = 'center' if c in center_cols else ('left' if c in left_cols else 'right')
        w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
        header_cells.append(f"<th style='border:1px solid #cbd5e1; padding:8px 10px; background:#f1f5f9; text-align:{align}; {w_style} white-space:nowrap;'>{c}</th>")
    header_html = "".join(header_cells)

    has_copy_btn = False
    body_rows = []
    for r_i, row in df_data.iterrows():
        _is_tot_row = any(
            str(row.get(tc, "")).strip() in ("合計", "【合計】")
            for tc in ("タイトル", "商品名", "SKU", "客先名", "得意先名", "担当者", "日付", "年月")
            if tc in df_data.columns
        )
        bg = "#eff6ff" if _is_tot_row else ("#ffffff" if r_i % 2 == 0 else "#f8fafc")
        _tot_fw = "font-weight:800; border-top:2px solid #94a3b8; border-bottom:2px solid #94a3b8;" if _is_tot_row else ""
        cells = []
        for c in df_data.columns:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
            _is_fin_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            if _is_fin_num and c not in center_cols:
                val_str = f"{int(round(val)):+,}" if c in ["増減", "増減額", "数量増減", "目標差額", "見込目標差額", "粗利増減", "発注検討差", "確保ズレ", "広告純利益", "V純利益", "S純利益", "純利益増減", "費用増減", "売上増減", "アクセス増減", "個数増減"] else f"{int(round(val)):,}"
            is_neg = (_is_fin_num and val < 0) or (isinstance(val_str, str) and (val_str.startswith("-") or val_str.startswith("▲-") or "🚨" in val_str or "🔻" in val_str or "🔥" in val_str or "📉" in val_str))
            style_extra = "color: #dc2626; font-weight: bold;" if is_neg else ("color: #16a34a; font-weight: bold;" if any(k in val_str for k in ("✅", "🌟", "🔺", "🚀", "✨")) else "color: #0f172a;")
            vis = evaluate_table_cell_visuals(
                c, val, val_str,
                max_val_in_col=col_max_map.get(c, 0.0),
                is_total_row=_is_tot_row,
            )
            cell_content = val_str
            if vis.get("copy_value"):
                has_copy_btn = True
                safe_cp = str(vis["copy_value"]).replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;")
                cell_content = f"{val_str}<button type='button' class='asahi-cp-btn' data-copy=\"{safe_cp}\" title='クリックでコピー'>📋</button>"
            cells.append(f"<td style='border:1px solid #e2e8f0; padding:6px 10px; text-align:{align}; {w_style} font-variant-numeric:tabular-nums; {style_extra} {vis.get('bg_css', '')} {_tot_fw} white-space:nowrap;'>{cell_content}</td>")
        body_rows.append(f"<tr style='background:{bg};'>{''.join(cells)}</tr>")

    copy_script = """
    <style>
      .asahi-cp-btn { margin-left: 5px; padding: 0 4px; font-size: 11px; line-height: 1.4; border: 1px solid #cbd5e1; border-radius: 4px; background: #f8fafc; color: #334155; cursor: pointer; vertical-align: middle; }
      .asahi-cp-btn:hover { background: #dbeafe; border-color: #2563eb; color: #1d4ed8; }
      .asahi-cp-btn.copied { background: #dcfce7; border-color: #16a34a; color: #15803d; }
    </style>
    <script>
      document.addEventListener('click', function(e) {
        var btn = e.target && e.target.closest ? e.target.closest('.asahi-cp-btn') : null;
        if (!btn) return;
        e.stopPropagation();
        var txt = btn.getAttribute('data-copy') || '';
        if (!txt) return;
        var done = function() {
          btn.textContent = '✓';
          btn.classList.add('copied');
          setTimeout(function() { btn.textContent = '📋'; btn.classList.remove('copied'); }, 1100);
        };
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(txt).then(done).catch(function() {
            var ta = document.createElement('textarea'); ta.value = txt; document.body.appendChild(ta); ta.select();
            try { document.execCommand('copy'); done(); } catch(err) {}
            document.body.removeChild(ta);
          });
        } else {
          var ta = document.createElement('textarea'); ta.value = txt; document.body.appendChild(ta); ta.select();
          try { document.execCommand('copy'); done(); } catch(err) {}
          document.body.removeChild(ta);
        }
      });
    </script>
    """ if has_copy_btn else ""

    table_html = f"""
    {copy_script}
    <div style="overflow-x: auto; max-height: {max_h}px; border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff;">
    <table style="width: 100%; border-collapse: collapse; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; font-size: 13px;">
    <thead><tr style="position: sticky; top: 0; z-index: 1;">{header_html}</tr></thead>
    <tbody>{''.join(body_rows)}</tbody>
    </table>
    </div>
    """
    components.html(table_html, height=min(max_h + 20, 80 + len(df_data) * 36), scrolling=True)

_CLICKABLE_TABLE_DIR = os.path.join(BASE_DIR, "_cust_table_comp_v3")
os.makedirs(_CLICKABLE_TABLE_DIR, exist_ok=True)
_CLICKABLE_INDEX_HTML = os.path.join(_CLICKABLE_TABLE_DIR, "index.html")
_COMP_HTML_CONTENT = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body { margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; font-size: 13px; background: transparent; }
  .tbl-wrap { overflow-x: auto; max-height: 580px; border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff; display: inline-block; max-width: 100%; }
  table { border-collapse: collapse; table-layout: fixed; width: auto; }
  th { border: 1px solid #cbd5e1; padding: 8px 10px; background: #f1f5f9; white-space: nowrap; position: sticky; top: 0; z-index: 1; color: #0f172a; }
  td { border: 1px solid #e2e8f0; padding: 6px 10px; font-variant-numeric: tabular-nums; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; color: #0f172a; }
  tr:nth-child(even) { background: #f8fafc; }
  tr:nth-child(odd) { background: #ffffff; }
  tr:hover { background: #eff6ff !important; }
  tr.selected-row { background: #dbeafe !important; }
  .cust-link { color: #1d4ed8; font-weight: bold; text-decoration: underline; cursor: pointer; }
  .cust-link:hover { color: #1e40af; }
</style>
</head>
<body>
<div id="root"></div>
<script>
function sendMessageToStreamlitClient(type, data) {
  var outData = Object.assign({ isStreamlitMessage: true, type: type }, data);
  window.parent.postMessage(outData, "*");
}
function init() { sendMessageToStreamlitClient("streamlit:componentReady", {apiVersion: 1}); }
function setFrameHeight(height) { sendMessageToStreamlitClient("streamlit:setFrameHeight", {height: height}); }
function sendValue(value) { sendMessageToStreamlitClient("streamlit:setComponentValue", {value: value}); }

window.addEventListener("message", function(event) {
  if (event.data.type !== "streamlit:render") return;
  var args = event.data.args;
  var root = document.getElementById("root");
  root.innerHTML = args.table_html || "";
  var links = root.querySelectorAll(".cust-link");
  links.forEach(function(el) {
    el.addEventListener("click", function() {
      var cname = this.getAttribute("data-cust");
      var screenW = window.parent ? window.parent.innerWidth : window.innerWidth;
      sendValue({cust: cname, ts: Date.now(), is_mobile: (screenW <= 768)});
    });
  });
  setFrameHeight(args.height || 595);
});
init();
</script>
</body>
</html>"""
def _ensure_component_html_once(html_path, html_content):
    try:
        if os.path.exists(html_path):
            with open(html_path, "r", encoding="utf-8") as _fr:
                if _fr.read() == html_content:
                    return
        with open(html_path, "w", encoding="utf-8") as _fw:
            _fw.write(html_content)
    except Exception:
        pass

_ensure_component_html_once(_CLICKABLE_INDEX_HTML, _COMP_HTML_CONTENT)
_clickable_cust_table_func = components.declare_component("clickable_cust_table_v3", path=_CLICKABLE_TABLE_DIR)

_MONTH_CAL_DIR = os.path.join(BASE_DIR, "_month_cal_picker_v2")
os.makedirs(_MONTH_CAL_DIR, exist_ok=True)
_MONTH_CAL_HTML = os.path.join(_MONTH_CAL_DIR, "index.html")
_MONTH_CAL_CONTENT = r"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Yu Gothic", "Meiryo", sans-serif;
    background: transparent;
    color: #1e293b;
    overflow: hidden;
    user-select: none;
    -webkit-user-select: none;
  }
  .mcp-label {
    font-size: 13px;
    font-weight: 500;
    color: #31333f;
    margin-bottom: 5px;
    line-height: 1.3;
  }
  .mcp-trigger {
    display: inline-flex;
    align-items: center;
    justify-content: space-between;
    gap: 8px;
    min-width: 220px;
    width: 100%;
    max-width: 340px;
    height: 38px;
    padding: 0 11px;
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    cursor: pointer;
    font-size: 13.5px;
    color: #0f172a;
    transition: border-color 0.12s, box-shadow 0.12s;
  }
  .mcp-trigger:hover { border-color: #94a3b8; }
  .mcp-trigger.open {
    border-color: #0284c7;
    box-shadow: 0 0 0 2px rgba(2, 132, 199, 0.22);
  }
  .mcp-trigger-left {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    overflow: hidden;
    white-space: nowrap;
    text-overflow: ellipsis;
  }
  .mcp-cal-ico { color: #64748b; font-size: 14px; flex-shrink: 0; }
  .mcp-val-txt { font-variant-numeric: tabular-nums; font-weight: 500; letter-spacing: 0.2px; }
  .mcp-chev { font-size: 11px; color: #64748b; flex-shrink: 0; }
  .mcp-panel {
    margin-top: 6px;
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 6px;
    box-shadow: 0 6px 18px rgba(15, 23, 42, 0.11);
    width: 100%;
    max-width: 590px;
    overflow: hidden;
  }
  .mcp-body { display: flex; flex-direction: row; align-items: stretch; }
  .mcp-years { display: flex; flex: 1 1 auto; min-width: 0; }
  .mcp-year-col { flex: 1 1 50%; padding: 12px 14px 10px 14px; min-width: 0; }
  .mcp-year-col + .mcp-year-col { border-left: 1px solid #e2e8f0; }
  .mcp-y-hdr { display: flex; align-items: center; justify-content: space-between; margin-bottom: 10px; height: 26px; }
  .mcp-y-title { font-size: 14px; font-weight: 700; color: #0f172a; text-align: center; flex: 1; font-variant-numeric: tabular-nums; }
  .mcp-nav-btn {
    width: 28px; height: 28px; border: none; background: transparent;
    color: #334155; font-size: 16px; font-weight: 700; cursor: pointer;
    border-radius: 4px; display: inline-flex; align-items: center; justify-content: center; padding: 0;
  }
  .mcp-nav-btn:hover:not(:disabled) { background: #f1f5f9; color: #0f172a; }
  .mcp-nav-btn:disabled { color: #cbd5e1; cursor: default; }
  .mcp-nav-spacer { width: 28px; height: 28px; flex-shrink: 0; }
  .mcp-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 5px 6px; }
  .mcp-m-btn {
    height: 36px; border: none; background: transparent; border-radius: 4px;
    font-size: 12.5px; font-weight: 600; color: #1e293b; cursor: pointer;
    padding: 0; font-variant-numeric: tabular-nums; touch-action: manipulation;
  }
  .mcp-m-btn:hover:not(:disabled) { background: #f1f5f9; }
  .mcp-m-btn:active:not(:disabled) { transform: scale(0.97); }
  .mcp-m-btn.disabled { color: #cbd5e1; font-weight: 400; cursor: not-allowed; }
  .mcp-m-btn.is-cur { color: #0284c7; }
  .mcp-m-btn.in-range { background: #e0f2fe; color: #0369a1; }
  .mcp-m-btn.preview-range { background: #f0f9ff; color: #0284c7; }
  .mcp-m-btn.selected { background: #2b2b2b !important; color: #ffffff !important; font-weight: 700; }
  .mcp-presets {
    width: 118px; flex-shrink: 0; border-left: 1px solid #e2e8f0;
    padding: 12px 10px; display: flex; flex-direction: column; gap: 6px; background: #fcfcfd;
  }
  .mcp-preset-btn {
    border: none; background: transparent; text-align: left; font-size: 12px; font-weight: 500;
    color: #0284c7; cursor: pointer; padding: 5px 6px; border-radius: 4px; white-space: nowrap;
    touch-action: manipulation;
  }
  .mcp-preset-btn:hover { background: #eff6ff; color: #1d4ed8; }
  .mcp-preset-btn.active-p { background: #dbeafe; color: #1e3a8a; font-weight: 700; }
  .mcp-footer {
    border-top: 1px solid #e2e8f0; padding: 8px 14px;
    display: flex; align-items: center; justify-content: flex-end; gap: 10px; background: #ffffff;
  }
  .mcp-preview-wrap { margin-right: auto; display: flex; flex-direction: column; gap: 1px; min-width: 0; }
  .mcp-preview-txt { font-size: 12.5px; font-weight: 600; color: #0f172a; font-variant-numeric: tabular-nums; }
  .mcp-hint-txt { font-size: 10.5px; color: #64748b; }
  .mcp-cancel-btn {
    border: none; background: transparent; color: #0284c7; font-size: 12.5px; font-weight: 600;
    cursor: pointer; padding: 5px 8px; border-radius: 4px;
  }
  .mcp-cancel-btn:hover { background: #f1f5f9; }
  .mcp-ok-btn {
    border: 1.5px solid #0284c7; background: #ffffff; color: #0284c7; font-size: 12.5px; font-weight: 700;
    cursor: pointer; padding: 4px 18px; border-radius: 999px; transition: background 0.1s, color 0.1s;
  }
  .mcp-ok-btn:hover { background: #0284c7; color: #ffffff; }

  .mcp-panel.compact .mcp-body { flex-direction: column-reverse; }
  .mcp-panel.compact .mcp-presets {
    width: 100%; border-left: none; border-bottom: 1px solid #e2e8f0;
    flex-direction: row; flex-wrap: wrap; padding: 7px 10px; gap: 4px 8px;
  }
  .mcp-panel.compact .mcp-year-col { padding: 10px 10px 8px 10px; }
  .mcp-panel.narrow .mcp-year-col.second-year { display: none; }
</style>
</head>
<body>
<div id="root"></div>
<script>
function sendMsg(type, data) {
  window.parent.postMessage(Object.assign({ isStreamlitMessage: true, type: type }, data), "*");
}
function init() { sendMsg("streamlit:componentReady", { apiVersion: 1 }); }
function setFrameHeight(h) { sendMsg("streamlit:setFrameHeight", { height: h }); }
function sendValue(v) { sendMsg("streamlit:setComponentValue", { value: v }); }

var state = {
  open: false,
  mode: "range",
  label: "",
  available: [],
  availSet: {},
  curYm: "",
  start: "",
  end: "",
  allSelected: false,
  allowAll: false,
  presets: [],
  tempStart: "",
  tempEnd: "",
  tempAll: false,
  clickStage: 0,
  hoverYm: "",
  rightYear: 2026,
  minYear: 2020,
  maxYear: 2026,
  lastClickYm: "",
  lastClickAt: 0,
  lastPresetIdx: -1,
  lastPresetAt: 0,
  pendingTs: 0,
  pendingStart: "",
  pendingEnd: "",
  pendingAll: false,
  lastHeight: 0
};

function fmtSlash(ym) { return ym ? ym.replace("-", "/") : ""; }
function ymToInt(ym) {
  if (!ym || ym.indexOf("-") < 0) return 0;
  var p = ym.split("-");
  return parseInt(p[0], 10) * 12 + parseInt(p[1], 10);
}
function makeYm(y, m) { return String(y) + "-" + (m < 10 ? "0" + m : String(m)); }
function displayText(s, e, isAll) {
  if (isAll) return "全月合算";
  if (!s) return "未選択";
  if (state.mode === "single") return fmtSlash(s);
  return fmtSlash(s) + " - " + fmtSlash(e || s);
}
function getLayoutMode() {
  var w = window.innerWidth || 560;
  if (w < 330) return "narrow";
  if (w < 465) return "compact";
  return "wide";
}
function syncHeight() {
  requestAnimationFrame(function() {
    var root = document.getElementById("root");
    var h = root ? Math.ceil(root.getBoundingClientRect().height) : 44;
    var targetH = Math.max(42, h + 6);
    if (targetH !== state.lastHeight) {
      state.lastHeight = targetH;
      setFrameHeight(targetH);
    }
  });
}

function openPicker() {
  state.open = true;
  state.tempStart = state.start;
  state.tempEnd = state.end || state.start;
  state.tempAll = state.allSelected;
  state.clickStage = 0;
  state.hoverYm = "";
  state.lastClickYm = "";
  state.lastClickAt = 0;
  state.lastPresetIdx = -1;
  state.lastPresetAt = 0;
  var focusYm = state.tempEnd || state.tempStart || state.curYm;
  var fy = focusYm ? parseInt(focusYm.split("-")[0], 10) : state.maxYear;
  if (isNaN(fy)) fy = state.maxYear;
  state.rightYear = Math.max(state.minYear + 1, Math.min(state.maxYear, fy));
  if (state.rightYear < fy) state.rightYear = fy;
  buildDom();
}

function closePicker() {
  state.open = false;
  state.hoverYm = "";
  state.lastClickYm = "";
  state.lastClickAt = 0;
  buildDom();
}

function confirmSelection() {
  var s = state.tempStart;
  var e = state.tempEnd || s;
  if (s && e && ymToInt(s) > ymToInt(e)) {
    var tmp = s; s = e; e = tmp;
  }
  state.start = s;
  state.end = (state.mode === "single") ? s : e;
  state.allSelected = state.tempAll;
  state.open = false;
  state.hoverYm = "";
  state.lastClickYm = "";
  state.lastClickAt = 0;

  var nowTs = Date.now();
  state.pendingTs = nowTs;
  state.pendingStart = state.start;
  state.pendingEnd = state.end;
  state.pendingAll = !!state.allSelected;

  buildDom();
  sendValue({
    start: state.start,
    end: state.end,
    all_selected: !!state.allSelected,
    ts: nowTs
  });
}

function handleMonthClick(ym) {
  if (!state.availSet[ym]) return;
  var now = Date.now();
  var isDouble = (ym === state.lastClickYm) && ((now - state.lastClickAt) <= 450);

  if (isDouble) {
    state.lastClickYm = "";
    state.lastClickAt = 0;
    state.tempAll = false;
    state.tempStart = ym;
    state.tempEnd = ym;
    state.clickStage = 2;
    state.hoverYm = "";
    confirmSelection();
    return;
  }

  state.lastClickYm = ym;
  state.lastClickAt = now;
  state.tempAll = false;

  if (state.mode === "single") {
    state.tempStart = ym;
    state.tempEnd = ym;
    updateVisualsOnly();
    return;
  }
  if (state.clickStage === 0 || state.clickStage === 2) {
    state.tempStart = ym;
    state.tempEnd = ym;
    state.clickStage = 1;
  } else {
    if (ymToInt(ym) < ymToInt(state.tempStart)) {
      state.tempEnd = state.tempStart;
      state.tempStart = ym;
    } else {
      state.tempEnd = ym;
    }
    state.clickStage = 2;
    state.hoverYm = "";
  }
  updateVisualsOnly();
}

function handlePresetClick(idx) {
  var p = state.presets[idx];
  if (!p) return;
  var now = Date.now();
  var isDouble = (idx === state.lastPresetIdx) && ((now - state.lastPresetAt) <= 450);
  state.lastPresetIdx = idx;
  state.lastPresetAt = now;
  state.lastClickYm = "";
  state.lastClickAt = 0;

  if (p.all_selected) {
    state.tempAll = true;
    if (isDouble) { confirmSelection(); return; }
    updateVisualsOnly();
    return;
  }
  state.tempAll = false;
  state.tempStart = p.start;
  state.tempEnd = (state.mode === "single") ? p.start : (p.end || p.start);
  state.clickStage = 2;
  state.hoverYm = "";

  if (isDouble) {
    confirmSelection();
    return;
  }

  var ey = parseInt((state.tempEnd || state.tempStart).split("-")[0], 10);
  var newRY = !isNaN(ey) ? Math.max(state.minYear + 1, Math.min(state.maxYear, ey)) : state.rightYear;
  if (newRY !== state.rightYear) {
    state.rightYear = newRY;
    buildDom();
  } else {
    updateVisualsOnly();
  }
}

/* ★ 高速・無再構築ビジュアル更新：既存DOMのclassとテキストだけ差し替える（ダブルクリックを絶対に壊さない） */
function updateVisualsOnly() {
  var root = document.getElementById("root");
  if (!root) return;

  var sInt = ymToInt(state.tempStart);
  var eInt = ymToInt(state.tempEnd || state.tempStart);
  if (sInt > eInt) { var t = sInt; sInt = eInt; eInt = t; }

  var pMin = 0, pMax = 0;
  if (state.mode === "range" && state.clickStage === 1 && state.hoverYm && !state.tempAll) {
    var hInt = ymToInt(state.hoverYm);
    pMin = Math.min(sInt, hInt);
    pMax = Math.max(sInt, hInt);
  }

  var mBtns = root.querySelectorAll(".mcp-m-btn");
  for (var i = 0; i < mBtns.length; i++) {
    var b = mBtns[i];
    var ym = b.getAttribute("data-ym");
    var isAvail = !!state.availSet[ym];
    var mInt = ymToInt(ym);
    b.classList.remove("selected", "in-range", "preview-range");
    if (!state.tempAll && isAvail) {
      if (mInt === sInt || mInt === eInt) {
        b.classList.add("selected");
      } else if (state.mode === "range" && mInt > sInt && mInt < eInt) {
        b.classList.add("in-range");
      } else if (pMin > 0 && mInt >= pMin && mInt <= pMax) {
        b.classList.add("preview-range");
      }
    }
  }

  var pBtns = root.querySelectorAll(".mcp-preset-btn");
  for (var j = 0; j < pBtns.length; j++) {
    var pb = pBtns[j];
    var pi = parseInt(pb.getAttribute("data-pidx"), 10);
    var pr = state.presets[pi];
    if (!pr) continue;
    var isAct = (pr.all_selected && state.tempAll) ||
      (!pr.all_selected && !state.tempAll && pr.start === state.tempStart && (pr.end || pr.start) === (state.tempEnd || state.tempStart));
    if (isAct) pb.classList.add("active-p");
    else pb.classList.remove("active-p");
  }

  var prevEl = document.getElementById("mcpPreviewTxt");
  if (prevEl) prevEl.textContent = displayText(state.tempStart, state.tempEnd, state.tempAll);
}

function buildYearColHtml(yearVal, showLeftArrow, showRightArrow, extraCls) {
  var canPrev = (yearVal - 1) >= state.minYear;
  var canNext = yearVal < state.maxYear;
  var leftBtn = showLeftArrow
    ? '<button type="button" class="mcp-nav-btn" data-nav="-1" ' + (canPrev ? '' : 'disabled') + ' title="前年へ">&lt;</button>'
    : '<span class="mcp-nav-spacer"></span>';
  var rightBtn = showRightArrow
    ? '<button type="button" class="mcp-nav-btn" data-nav="1" ' + (canNext ? '' : 'disabled') + ' title="翌年へ">&gt;</button>'
    : '<span class="mcp-nav-spacer"></span>';

  var cells = "";
  for (var m = 1; m <= 12; m++) {
    var ym = makeYm(yearVal, m);
    var isAvail = !!state.availSet[ym];
    var cls = ["mcp-m-btn"];
    if (!isAvail) cls.push("disabled");
    if (ym === state.curYm) cls.push("is-cur");
    cells += '<button type="button" class="' + cls.join(" ") + '" data-ym="' + ym + '" ' + (isAvail ? '' : 'disabled') + '>' + m + '月</button>';
  }
  return (
    '<div class="mcp-year-col ' + (extraCls || "") + '">' +
      '<div class="mcp-y-hdr">' + leftBtn + '<div class="mcp-y-title">' + yearVal + '</div>' + rightBtn + '</div>' +
      '<div class="mcp-grid">' + cells + '</div>' +
    '</div>'
  );
}

function buildDom() {
  var root = document.getElementById("root");
  if (!root) return;
  var lmode = getLayoutMode();
  var html = "";
  if (state.label) {
    html += '<div class="mcp-label">' + state.label + '</div>';
  }
  html += '<div class="mcp-trigger' + (state.open ? ' open' : '') + '" id="mcpTrigger">' +
            '<span class="mcp-trigger-left">' +
              '<span class="mcp-cal-ico">📅</span>' +
              '<span class="mcp-val-txt" id="mcpTriggerVal">' + displayText(state.start, state.end, state.allSelected) + '</span>' +
            '</span>' +
            '<span class="mcp-chev">' + (state.open ? '▴' : '▾') + '</span>' +
          '</div>';

  if (state.open) {
    var rY = state.rightYear;
    var lY = rY - 1;
    var panelCls = "mcp-panel" + (lmode !== "wide" ? " compact" : "") + (lmode === "narrow" ? " narrow" : "");
    var yearsHtml = (lmode === "narrow")
      ? buildYearColHtml(rY, true, true, "")
      : buildYearColHtml(lY, true, false, "") + buildYearColHtml(rY, false, true, "second-year");

    var presetsHtml = "";
    if (state.presets && state.presets.length > 0) {
      presetsHtml += '<div class="mcp-presets">';
      for (var i = 0; i < state.presets.length; i++) {
        presetsHtml += '<button type="button" class="mcp-preset-btn" data-pidx="' + i + '">' + state.presets[i].label + '</button>';
      }
      presetsHtml += '</div>';
    }

    var hintTxt = (state.mode === "range") ? "開始月→終了月を選択 ／ 単月はダブルクリックで即決定" : "月をダブルクリックで即決定";
    html += '<div class="' + panelCls + '">' +
              '<div class="mcp-body">' +
                '<div class="mcp-years">' + yearsHtml + '</div>' +
                presetsHtml +
              '</div>' +
              '<div class="mcp-footer">' +
                '<div class="mcp-preview-wrap">' +
                  '<span class="mcp-preview-txt" id="mcpPreviewTxt">' + displayText(state.tempStart, state.tempEnd, state.tempAll) + '</span>' +
                  '<span class="mcp-hint-txt">' + hintTxt + '</span>' +
                '</div>' +
                '<button type="button" class="mcp-cancel-btn" id="mcpCancel">キャンセル</button>' +
                '<button type="button" class="mcp-ok-btn" id="mcpOk">決定</button>' +
              '</div>' +
            '</div>';
  }

  root.innerHTML = html;

  var trig = document.getElementById("mcpTrigger");
  if (trig) {
    trig.addEventListener("mousedown", function(e) { e.preventDefault(); });
    trig.addEventListener("click", function() {
      if (state.open) closePicker(); else openPicker();
    });
  }

  if (state.open) {
    updateVisualsOnly();

    var navBtns = root.querySelectorAll(".mcp-nav-btn");
    navBtns.forEach(function(b) {
      b.addEventListener("mousedown", function(e) { e.preventDefault(); });
      b.addEventListener("click", function() {
        var delta = parseInt(this.getAttribute("data-nav"), 10);
        var nextR = state.rightYear + delta;
        var minR = (lmode === "narrow") ? state.minYear : (state.minYear + 1);
        state.rightYear = Math.max(minR, Math.min(state.maxYear, nextR));
        buildDom();
      });
    });

    var mBtns = root.querySelectorAll(".mcp-m-btn");
    mBtns.forEach(function(b) {
      var ym = b.getAttribute("data-ym");
      b.addEventListener("mousedown", function(e) { e.preventDefault(); });
      b.addEventListener("click", function() { handleMonthClick(ym); });
      if (state.mode === "range") {
        b.addEventListener("mouseenter", function() {
          if (state.clickStage === 1 && state.availSet[ym] && state.hoverYm !== ym) {
            state.hoverYm = ym;
            updateVisualsOnly();
          }
        });
      }
    });

    var yearsWrap = root.querySelector(".mcp-years");
    if (yearsWrap && state.mode === "range") {
      yearsWrap.addEventListener("mouseleave", function() {
        if (state.clickStage === 1 && state.hoverYm) {
          state.hoverYm = "";
          updateVisualsOnly();
        }
      });
    }

    var pBtns = root.querySelectorAll(".mcp-preset-btn");
    pBtns.forEach(function(b) {
      b.addEventListener("mousedown", function(e) { e.preventDefault(); });
      b.addEventListener("click", function() {
        var idx = parseInt(this.getAttribute("data-pidx"), 10);
        handlePresetClick(idx);
      });
    });

    var cBtn = document.getElementById("mcpCancel");
    if (cBtn) cBtn.addEventListener("click", closePicker);
    var oBtn = document.getElementById("mcpOk");
    if (oBtn) oBtn.addEventListener("click", confirmSelection);
  }
  syncHeight();
}

window.addEventListener("resize", function() { if (state.open) buildDom(); });

window.addEventListener("message", function(event) {
  if (event.data.type !== "streamlit:render") return;
  var args = event.data.args || {};
  state.mode = args.mode || "range";
  state.label = args.label || "";
  state.available = args.available || [];
  state.availSet = {};
  var yrs = [];
  for (var i = 0; i < state.available.length; i++) {
    var ym = state.available[i];
    state.availSet[ym] = true;
    var yy = parseInt(ym.split("-")[0], 10);
    if (!isNaN(yy)) yrs.push(yy);
  }
  state.curYm = args.cur_ym || "";
  var cy = state.curYm ? parseInt(state.curYm.split("-")[0], 10) : 2026;
  var minY = yrs.length ? Math.min.apply(null, yrs) : (cy - 1);
  var maxY = yrs.length ? Math.max.apply(null, yrs) : cy;
  state.maxYear = Math.max(maxY, cy);
  state.minYear = Math.min(minY, state.maxYear - 1);

  var argStart = args.start || "";
  var argEnd = args.end || argStart;
  var argAll = !!args.all_selected;

  // 確定直後に古い値が届いた中間リランを無視してスナップバックを防止
  var nowT = Date.now();
  if (state.pendingTs && (nowT - state.pendingTs) < 2000) {
    if (argStart === state.pendingStart && argEnd === state.pendingEnd && argAll === state.pendingAll) {
      state.pendingTs = 0;
    } else {
      argStart = state.pendingStart;
      argEnd = state.pendingEnd;
      argAll = state.pendingAll;
    }
  } else {
    state.pendingTs = 0;
  }

  state.start = argStart;
  state.end = argEnd;
  state.allSelected = argAll;
  state.allowAll = !!args.allow_all;
  state.presets = args.presets || [];

  if (!state.open) {
    state.tempStart = state.start;
    state.tempEnd = state.end;
    state.tempAll = state.allSelected;
    var fy = (state.end || state.start || state.curYm || String(state.maxYear)).split("-")[0];
    var fyi = parseInt(fy, 10);
    state.rightYear = isNaN(fyi) ? state.maxYear : Math.max(state.minYear + 1, Math.min(state.maxYear, fyi));
    buildDom();
  } else {
    // パネルを開いて操作中ならDOMを壊さずトリガー表示だけ同期
    var tv = document.getElementById("mcpTriggerVal");
    if (tv) tv.textContent = displayText(state.start, state.end, state.allSelected);
  }
});
init();
</script>
</body>
</html>"""
_ensure_component_html_once(_MONTH_CAL_HTML, _MONTH_CAL_CONTENT)
_month_cal_picker_func = components.declare_component("month_cal_picker_v2", path=_MONTH_CAL_DIR)


def _ym_ja_to_iso(ym_str):
    m = re.search(r'(20\d{2})\D*(1[0-2]|0?[1-9])', str(ym_str or ""))
    if not m:
        return ""
    return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"


def _ym_iso_to_ja(iso_str):
    m = re.match(r'^(20\d{2})-(\d{2})$', str(iso_str or "").strip())
    if not m:
        return ""
    return f"{int(m.group(1)):04d}年{int(m.group(2)):02d}月"


def _build_default_month_presets(avail_isos, mode="range", allow_all=False, include_fiscal=False):
    if not avail_isos:
        return []
    asc = sorted(set(avail_isos))
    latest_iso = asc[-1]
    ly_int = int(latest_iso[:4])
    presets = []

    if mode == "range":
        this_yr = [x for x in asc if x.startswith(f"{ly_int:04d}-")]
        if this_yr:
            presets.append({"label": "今年", "start": this_yr[0], "end": this_yr[-1]})
        prev_yr = [x for x in asc if x.startswith(f"{ly_int - 1:04d}-")]
        if prev_yr:
            presets.append({"label": "昨年", "start": prev_yr[0], "end": prev_yr[-1]})
        if len(asc) >= 2:
            r13_s = asc[max(0, len(asc) - 13)]
            presets.append({"label": "最新の13ヵ月", "start": r13_s, "end": latest_iso})
        if include_fiscal:
            lm_int = int(latest_iso[5:7])
            fy = ly_int if lm_int >= 7 else (ly_int - 1)
            fy_s, fy_e = f"{fy:04d}-07", latest_iso
            cur_fy = [x for x in asc if fy_s <= x <= fy_e]
            if cur_fy:
                presets.append({"label": "当期累計", "start": cur_fy[0], "end": cur_fy[-1]})
            pfy_s, pfy_e = f"{fy - 1:04d}-07", f"{fy:04d}-06"
            prev_fy = [x for x in asc if pfy_s <= x <= pfy_e]
            if prev_fy:
                presets.append({"label": "前期累計", "start": prev_fy[0], "end": prev_fy[-1]})
        if len(asc) >= 2:
            presets.append({"label": "全期間", "start": asc[0], "end": asc[-1]})
    else:
        presets.append({"label": "最新月", "start": latest_iso, "end": latest_iso})
        if len(asc) >= 2:
            presets.append({"label": "前月", "start": asc[-2], "end": asc[-2]})
        yoy_cand = f"{ly_int - 1:04d}-{latest_iso[5:7]}"
        if yoy_cand in asc:
            presets.append({"label": "前年同月", "start": yoy_cand, "end": yoy_cand})
        if allow_all:
            presets.append({"label": "全月合算", "all_selected": True, "start": asc[0], "end": latest_iso})
    return presets


def render_month_calendar_picker(
    label,
    available_yms,
    start_ym,
    end_ym=None,
    mode="range",
    key="ym_cal_picker",
    allow_all=False,
    is_all_selected=False,
    include_fiscal=False,
    custom_presets=None,
):
    """
    楽天RMS風の2年横並び月次カレンダーピッカーを描画し、確定された月度（単月: str / 範囲: (start_ym, end_ym)）を返す。
    全過去年（2025年以前含む）を `<` `>` で無制限に切替可能。
    """
    avail_isos = sorted({iso for ym in (available_yms or []) for iso in [_ym_ja_to_iso(ym)] if iso})
    if not avail_isos:
        now_ja = _now_jst_safe().strftime("%Y年%m月")
        return now_ja if mode == "single" else (now_ja, now_ja)

    cur_s_iso = _ym_ja_to_iso(start_ym) or avail_isos[-1]
    if cur_s_iso not in avail_isos:
        cur_s_iso = avail_isos[-1]
    cur_e_iso = _ym_ja_to_iso(end_ym) if (mode == "range" and end_ym) else cur_s_iso
    if cur_e_iso not in avail_isos:
        cur_e_iso = cur_s_iso
    if cur_s_iso > cur_e_iso:
        cur_s_iso, cur_e_iso = cur_e_iso, cur_s_iso

    comp_key = f"mcp_comp_v2_{key}"
    ts_state_k = f"_mcp_last_ts_{key}"

    # ★重要：コンポーネント描画前に新しい選択イベントを先読みして反映（古い値でのスナップバックを根絶）
    pending_res = st.session_state.get(comp_key)
    eff_all = bool(is_all_selected)
    if isinstance(pending_res, dict) and pending_res.get("ts") and pending_res.get("ts") != st.session_state.get(ts_state_k):
        if pending_res.get("all_selected") and allow_all:
            eff_all = True
        else:
            eff_all = False
            ps = _ym_ja_to_iso(pending_res.get("start"))
            pe = _ym_ja_to_iso(pending_res.get("end")) or ps
            if ps in avail_isos:
                cur_s_iso = ps
            if pe in avail_isos:
                cur_e_iso = pe
            elif mode == "single":
                cur_e_iso = cur_s_iso
            if cur_s_iso > cur_e_iso:
                cur_s_iso, cur_e_iso = cur_e_iso, cur_s_iso

    presets = custom_presets if custom_presets is not None else _build_default_month_presets(
        avail_isos, mode=mode, allow_all=allow_all, include_fiscal=include_fiscal
    )
    cur_real_ym = _now_jst_safe().strftime("%Y-%m")

    res = _month_cal_picker_func(
        label=label,
        mode=mode,
        available=avail_isos,
        cur_ym=cur_real_ym,
        start=cur_s_iso,
        end=cur_e_iso,
        all_selected=eff_all,
        allow_all=bool(allow_all),
        presets=presets,
        key=comp_key,
        default=None,
    )

    if isinstance(res, dict) and res.get("ts") and res.get("ts") != st.session_state.get(ts_state_k):
        st.session_state[ts_state_k] = res["ts"]
        if res.get("all_selected") and allow_all:
            return "（全月合算）"
        new_s = _ym_iso_to_ja(res.get("start")) or _ym_iso_to_ja(cur_s_iso)
        new_e = _ym_iso_to_ja(res.get("end")) or new_s
        if new_s > new_e:
            new_s, new_e = new_e, new_s
        return new_s if mode == "single" else (new_s, new_e)

    if eff_all and allow_all:
        return "（全月合算）"
    out_s = _ym_iso_to_ja(cur_s_iso)
    out_e = _ym_iso_to_ja(cur_e_iso)
    return out_s if mode == "single" else (out_s, out_e)


def render_clickable_customer_table(df_data, selected_cust="", comp_key="cust_rank_clickable_tbl_v3", max_h=580):
    if df_data is None or df_data.empty:
        st.info("該当するデータがありません。")
        return None
    center_cols = {"番号", "順位", "日付", "販売期間", "最終売上日", "初回売上日", "未販売期間", "目標達成率", "通期進捗率", "前年比", "粗利率", "構成比"}
    left_cols = {"得意先名", "商品コード", "商品名", "商品番号", "ランク名", "担当者", "客先名", "販売価格帯"}

    col_width_map = {
        "順位": "44px", "得意先名": "210px", "担当者": "60px", "販売金額": "105px",
        "当年売上": "96px", "前年売上": "96px", "増減額": "104px", "前年比": "64px",
        "粗利額": "100px", "粗利率": "68px", "原価合計": "100px", "数量": "74px", "取扱品目数": "74px", "構成比": "68px"
    }

    header_cells = []
    for c in df_data.columns:
        align = 'center' if c in center_cols else ('left' if c in left_cols else 'right')
        w_px = col_width_map.get(c, "90px")
        header_cells.append(f"<th style='text-align:{align}; width:{w_px}; min-width:{w_px}; max-width:{w_px};'>{c}</th>")

    col_max_map = compute_column_max_positive(df_data)
    body_rows = []
    for _, row in df_data.iterrows():
        cells = []
        row_cust = str(row.get("得意先名", ""))
        row_cls = " class='selected-row'" if row_cust and row_cust == selected_cust else ""
        for c in df_data.columns:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            w_px = col_width_map.get(c, "90px")
            _is_fin_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            if _is_fin_num and c not in center_cols:
                val_str = f"{int(round(val)):+,}" if c in ["増減", "増減額", "目標差額", "粗利増減"] else f"{int(round(val)):,}"
            is_neg = (_is_fin_num and val < 0) or (isinstance(val_str, str) and (val_str.startswith("-") or val_str.startswith("▲-")))
            is_pos_diff = (c in ["増減", "増減額"] and _is_fin_num and val > 0)
            style_extra = "color: #dc2626; font-weight: bold;" if is_neg else ("color: #16a34a; font-weight: bold;" if is_pos_diff else "")
            vis = evaluate_table_cell_visuals(c, val, val_str, max_val_in_col=col_max_map.get(c, 0.0), is_total_row=False)

            if c == "得意先名":
                safe_c = val_str.replace('"', '&quot;')
                cells.append(f"<td style='text-align:left; width:{w_px}; min-width:{w_px}; max-width:{w_px};' title=\"{safe_c}\"><span class='cust-link' data-cust=\"{safe_c}\">🔍 {val_str}</span></td>")
            else:
                cells.append(f"<td style='text-align:{align}; width:{w_px}; min-width:{w_px}; max-width:{w_px}; {style_extra} {vis.get('bg_css', '')}'>{val_str}</td>")
        body_rows.append(f"<tr{row_cls}>{''.join(cells)}</tr>")

    full_html = f"<div class='tbl-wrap' style='max-height:{max_h}px;'><table><thead><tr>{''.join(header_cells)}</tr></thead><tbody>{''.join(body_rows)}</tbody></table></div>"
    calc_h = min(max_h + 20, 75 + len(df_data) * 35)
    return _clickable_cust_table_func(table_html=full_html, height=calc_h, key=comp_key)

@st.dialog("📊 得意先別・商品ごとの前年比 変動内訳", width="large")
def show_customer_yoy_product_diff_dialog(cust_name, cur_sub_df, ly_sub_df, period_text, ly_period_text, mode="down"):
    st.markdown(f"#### 🏢 対象得意先：**{cust_name}**")
    st.caption(f"📅 当年：`{period_text}`  vs  前年：`{ly_period_text}`")

    cur_p = (
        cur_sub_df.groupby("商品コード", as_index=False).agg(
            商品名=("商品名", "last"),
            当年数量=("数量", "sum"),
            当年売上=("金額", "sum"),
            当年粗利=("粗利額", "sum"),
        )
        if (cur_sub_df is not None and not cur_sub_df.empty)
        else pd.DataFrame(columns=["商品コード", "商品名", "当年数量", "当年売上", "当年粗利"])
    )
    ly_p = (
        ly_sub_df.groupby("商品コード", as_index=False).agg(
            商品名_前年=("商品名", "last"),
            前年数量=("数量", "sum"),
            前年売上=("金額", "sum"),
        )
        if (ly_sub_df is not None and not ly_sub_df.empty)
        else pd.DataFrame(columns=["商品コード", "商品名_前年", "前年数量", "前年売上"])
    )

    merged = pd.merge(cur_p, ly_p, on="商品コード", how="outer")
    if merged.empty:
        st.info("該当する商品データがありません。")
        return

    merged["商品名"] = merged["商品名"].fillna("").astype(str).str.strip()
    merged["商品名_前年"] = merged["商品名_前年"].fillna("").astype(str).str.strip()
    merged["商品名"] = merged.apply(lambda r: r["商品名"] if r["商品名"] else (r["商品名_前年"] or str(r["商品コード"])), axis=1)
    for nc in ("当年数量", "前年数量", "当年売上", "前年売上", "当年粗利"):
        merged[nc] = merged[nc].fillna(0).round().astype(int)
    merged["数量増減"] = merged["当年数量"] - merged["前年数量"]
    merged["増減額"] = merged["当年売上"] - merged["前年売上"]
    merged["前年比"] = merged.apply(
        lambda r: f"{(r['当年売上'] / r['前年売上'] * 100):.0f}%" if r["前年売上"] > 0 else ("新規" if r["当年売上"] > 0 else "-"),
        axis=1,
    )

    def _classify_prod_diff(r):
        cy, ly, d = int(r["当年売上"]), int(r["前年売上"]), int(r["増減額"])
        if ly > 0 and cy == 0:
            return "🔴 取引消滅"
        if ly == 0 and cy > 0:
            return "✨ 新規導入"
        if d < 0:
            return "📉 減少"
        if d > 0:
            return "📈 増加"
        return "➡️ 横ばい"

    merged["判定"] = merged.apply(_classify_prod_diff, axis=1)

    tot_cur = int(merged["当年売上"].sum())
    tot_ly = int(merged["前年売上"].sum())
    tot_diff = tot_cur - tot_ly
    tot_yoy = f"{(tot_cur / tot_ly * 100):.1f}%" if tot_ly > 0 else ("新規" if tot_cur > 0 else "-")
    down_only = merged[merged["増減額"] < 0]
    gone_cnt = int((merged["判定"] == "🔴 取引消滅").sum())
    up_only = merged[merged["増減額"] > 0]
    diff_color = "#dc2626" if tot_diff < 0 else "#15803d"

    st.markdown(
        f"<div class='total-card' style='border-left-color:{diff_color}; margin-bottom:10px;'>"
        f"<b>当年売上:</b> ¥{tot_cur:,} &nbsp;|&nbsp; "
        f"<b>前年売上:</b> ¥{tot_ly:,} &nbsp;|&nbsp; "
        f"<b>増減額:</b> <span style='color:{diff_color}; font-size:16px; font-weight:bold;'>{tot_diff:+,}円</span>（前年比 <b>{tot_yoy}</b>）<br>"
        f"<span style='font-size:12px;'>"
        f"📉 減少商品: <b style='color:#dc2626;'>{len(down_only):,}品目 ({int(down_only['増減額'].sum()):+,}円)</b>"
        f"（うち取引消滅: <b>{gone_cnt:,}品目</b>） &nbsp;｜&nbsp; "
        f"📈 増加・新規商品: <b style='color:#15803d;'>{len(up_only):,}品目 ({int(up_only['増減額'].sum()):+,}円)</b>"
        f"</span></div>",
        unsafe_allow_html=True,
    )

    fc1, fc2, fc3 = st.columns([2.1, 1.9, 1.1])
    with fc1:
        flt_opt = st.radio(
            "絞り込み",
            ["すべて", "📉 減少のみ", "🔴 取引消滅のみ", "📈 増加・新規のみ"],
            index=1 if mode == "down" and len(down_only) > 0 else (3 if mode == "up" and len(up_only) > 0 else 0),
            horizontal=True,
            key=f"yoy_dlg_flt_{cust_name}_{mode}",
        )
    with fc2:
        sort_opt = st.radio(
            "並び順",
            ["📉 減少額が大きい順", "📈 増加額が大きい順", "💰 当年売上順"],
            index=0 if mode == "down" else 1,
            horizontal=True,
            key=f"yoy_dlg_sort_{cust_name}_{mode}",
        )

    view_df = merged.copy()
    if flt_opt == "📉 減少のみ":
        view_df = view_df[view_df["増減額"] < 0]
    elif flt_opt == "🔴 取引消滅のみ":
        view_df = view_df[view_df["判定"] == "🔴 取引消滅"]
    elif flt_opt == "📈 増加・新規のみ":
        view_df = view_df[view_df["増減額"] > 0]

    if sort_opt == "📉 減少額が大きい順":
        view_df = view_df.sort_values(["増減額", "前年売上"], ascending=[True, False])
    elif sort_opt == "📈 増加額が大きい順":
        view_df = view_df.sort_values(["増減額", "当年売上"], ascending=[False, False])
    else:
        view_df = view_df.sort_values(["当年売上", "前年売上"], ascending=[False, False])

    view_df = view_df.reset_index(drop=True)
    view_df.insert(0, "順位", range(1, len(view_df) + 1))
    show_cols = ["順位", "判定", "商品コード", "商品名", "当年数量", "前年数量", "数量増減", "当年売上", "前年売上", "増減額", "前年比"]
    out_df = view_df[show_cols]

    with fc3:
        st.write("")
        st.download_button(
            "📥 Excel保存",
            data=generate_excel_bytes(out_df, f"{cust_name}_商品別変動"),
            file_name=f"得意先別商品変動_{cust_name}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"yoy_dlg_dl_{cust_name}_{mode}",
        )

    render_universal_table(out_df, max_h=460)

# build_customer_all_products_df は core.sales_calc からインポート済み

@st.dialog("🏢 得意先別 購入商品一覧（全件）", width="large")
def show_customer_top10_dialog(cust_name, sub_df, period_str):
    st.markdown(f"#### 🎯 対象得意先: **{cust_name}**")
    st.caption(f"指定期間: {period_str}")
    show_p_df = build_customer_all_products_df(sub_df)
    if show_p_df.empty:
        st.info("該当期間の売上データはありません。")
        return
    tot_s = int(show_p_df["販売金額"].sum())
    tot_q = int(show_p_df["数量"].sum())
    tot_cnt = len(show_p_df)
    c_d1, c_d2 = st.columns([3.2, 1.5])
    with c_d1:
        st.markdown(f"<div class='total-card' style='margin-bottom:0;'><b>該当品目数:</b> {tot_cnt:,} 品目 &nbsp;|&nbsp; <b>数量合計:</b> {tot_q:,} 個 &nbsp;|&nbsp; <b>売上合計:</b> <span style='color:#d93025; font-weight:bold;'>¥{tot_s:,}</span></div>", unsafe_allow_html=True)
    with c_d2:
        st.download_button(
            label="📥 この得意先の内訳をExcel保存",
            data=generate_excel_bytes(show_p_df, f"{cust_name}_商品内訳"),
            file_name=f"得意先別商品内訳_{cust_name}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_modal_cust_{cust_name}"
        )
    st.write("")
    render_universal_table(show_p_df, max_h=500)

# _extract_top5_and_other は core.sales_calc からインポート済み
# build_meeting_comparison_card_data / render_meeting_card_html / generate_meeting_comparison_excel / generate_meeting_top_cust_excel は exports.excel_export からインポート済み


def _norm_ymd10_global(val_s):
    s = str(val_s or "").strip()
    if len(s) < 10 or s.startswith("0000"):
        return ""
    cand = s[:10].replace("/", "-")
    return cand if re.match(r'^20\d{2}-\d{2}-\d{2}$', cand) else ""


@st.cache_data(show_spinner=False, max_entries=1)
def _calc_b2b_unship_raw_all_global(b_path, b_mtime, b_size, df_len, c2s_items):
    c2s_map = dict(c2s_items) if c2s_items else {}
    order_rows = []
    detail_rows = []
    if not b_path or not os.path.exists(b_path):
        return pd.DataFrame(), pd.DataFrame()
    try:
        with open(b_path, "r", encoding="utf-8") as f_b:
            b_orders = json.load(f_b).get("orders_map", {}).values()
        for od in b_orders:
            st_cd = str(od.get("order_status", "")).strip()
            st_nm = str(od.get("order_status_name", "")).strip()
            if st_cd == "17" or "キャンセル" in st_nm or "取消" in st_nm or "在庫確保" in st_nm:
                continue
            c_dt = str(od.get("commit_date", "") or "").strip()
            if c_dt and len(c_dt) >= 10 and not c_dt.startswith("0000"):
                continue
            oid = str(od.get("serial_order_id", "") or "").strip()
            ec_oid = str(od.get("ec_order_id", "") or "").strip()
            comp_b = clean_cust_name(str(od.get("order_company_name", "")).strip()) or str(od.get("order_name01", "")).strip()
            s_raw = str(od.get("customer_charge", "") or "").strip()
            s_norm = normalize_target_staff_name(s_raw) if s_raw else c2s_map.get(comp_b, "")
            ord_dt = str(od.get("plg_raku2_order_date") or od.get("order_date") or od.get("create_date") or "").strip()[:16]
            ord_ymd = _norm_ymd10_global(ord_dt)
            hasso_dt = str(od.get("hasso_date", "") or "").strip()
            hasso_ymd = _norm_ymd10_global(hasso_dt)
            basis_ymd = hasso_ymd or ord_ymd

            details_list = od.get("details") or []
            amt_b = 0
            qty_b = 0
            item_tags = []
            per_order_details = []
            for dt_i in details_list:
                if not isinstance(dt_i, dict):
                    continue
                sku_i = clean_code_str(dt_i.get("product_code") or dt_i.get("order_product_code") or "")
                pnm_i = clean_product_name(str(dt_i.get("product_name", "") or "").strip())
                q_i = int(clean_num(dt_i.get("product_quantity", 0)))
                up_i = int(clean_num(dt_i.get("product_price_notax", dt_i.get("product_price", 0))))
                line_i = up_i * q_i
                amt_b += line_i
                qty_b += q_i
                if sku_i or pnm_i:
                    item_tags.append(f"{sku_i or pnm_i[:10]}({q_i})")
                per_order_details.append({
                    "担当者": s_norm or "（未設定）",
                    "受注ID": oid,
                    "EC注文番号": ec_oid,
                    "受注日時": ord_dt,
                    "出荷予定日": hasso_ymd,
                    "_基準日": basis_ymd,
                    "ステータス": st_nm,
                    "得意先名": comp_b,
                    "商品コード": sku_i,
                    "商品名": pnm_i or sku_i,
                    "数量": q_i,
                    "単価": up_i,
                    "金額": line_i,
                })

            if amt_b > 0:
                summary_str = " / ".join(item_tags[:3]) + (f" 他{len(item_tags)-3}品" if len(item_tags) > 3 else "")
                order_rows.append({
                    "担当者": s_norm or "（未設定）",
                    "受注ID": oid,
                    "EC注文番号": ec_oid,
                    "受注日時": ord_dt,
                    "出荷予定日": hasso_ymd,
                    "_基準日": basis_ymd,
                    "ステータス": st_nm,
                    "得意先名": comp_b,
                    "品目数": len(per_order_details),
                    "数量計": qty_b,
                    "未出荷金額": amt_b,
                    "商品概要": summary_str,
                })
                detail_rows.extend(per_order_details)
    except Exception:
        pass
    return pd.DataFrame(order_rows), pd.DataFrame(detail_rows)


def _get_b2b_unship_for_period(bl_start_str, bl_end_str, df_len, c2s_map):
    """対象期間（YYYY-MM-DD〜YYYY-MM-DD）に属するB2B未出荷注文のみ抽出して返す"""
    today_jst_str = _now_jst_safe().strftime("%Y-%m-%d")
    is_past_closed = (bl_end_str < today_jst_str)
    b2b_cands = [
        p for p in [
            os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json"),
            os.path.join(BASE_SHARE, "b2b_orders_cache.json"),
            os.path.join(BASE_DIR, "b2b_orders_cache.json"),
        ] if os.path.exists(p)
    ]
    b2b_cands.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    b_path = b2b_cands[0] if b2b_cands else ""
    if b_path:
        c2s_tuple = tuple(sorted((str(k), str(v)) for k, v in (c2s_map or {}).items()))
        all_ord, all_det = _calc_b2b_unship_raw_all_global(
            b_path, os.path.getmtime(b_path), os.path.getsize(b_path), df_len, c2s_tuple
        )
    else:
        all_ord, all_det = pd.DataFrame(), pd.DataFrame()

    if is_past_closed or all_ord.empty:
        in_ord = all_ord.iloc[0:0].copy() if not all_ord.empty else pd.DataFrame()
        in_det = all_det.iloc[0:0].copy() if not all_det.empty else pd.DataFrame()
        ex_ord = all_ord.copy()
        by_staff = {}
    else:
        m_o = (all_ord["_基準日"] >= bl_start_str) & (all_ord["_基準日"] <= bl_end_str)
        m_d = (all_det["_基準日"] >= bl_start_str) & (all_det["_基準日"] <= bl_end_str)
        in_ord = all_ord[m_o].copy()
        in_det = all_det[m_d].copy()
        ex_ord = all_ord[~m_o].copy()
        by_staff = (
            in_ord[in_ord["担当者"] != "（未設定）"]
            .groupby("担当者")["未出荷金額"]
            .sum()
            .to_dict()
            if not in_ord.empty else {}
        )

    if is_past_closed:
        note = f"終了済の過去期間（{bl_start_str} 〜 {bl_end_str}）のため、現在未出荷の注文は着地見込に含めていません（確定実績のみ）。"
    else:
        ex_c = len(ex_ord) if not ex_ord.empty else 0
        ex_a = int(ex_ord["未出荷金額"].sum()) if not ex_ord.empty else 0
        note = (
            f"着地見込の未出荷残は対象期間（{bl_start_str} 〜 {bl_end_str}）の出荷予定分（予定日空欄は受注日）のみ計上しています。"
            + (f" ※期間外（他月・滞留）の {ex_c:,}件 / ¥{ex_a:,} は自動除外済。" if ex_c > 0 else "")
        )
    return by_staff, in_ord, in_det, ex_ord, is_past_closed, note


# _build_meeting_inventory_alert_summary は core.sales_calc からインポート済み
# generate_sales_meeting_pptx は exports.pptx_meeting からインポート済み


# ========================================================
# ★ ⚡ Phase 3 高速化・省メモリ：使う画面だけマスタ遅延読み込みエンジン
# ========================================================
_data_sig = _get_data_files_signature()
df, file_count, cost_master_dict = load_and_prep_data(_data_sig)

# 軽量なファイル更新日時だけ取得（CSV/Excel本体はまだ読まない）
ao_info, ng_info, kk_info, hc_info = get_inventory_files_info()

# 遅延読み込み対象マスタの初期プレースホルダ（必要な画面でのみ実体を読込）
member_p_path, member_p_mtime = None, 0
member_cust_sku_map, member_default_min_map = {}, {}
member_cust_sku_counts = {}
rank_price_master_map = {}
est_cust_options = ["（手動入力）"]
est_cust_lookup = {}
est_cust_lookup_norm = {}
est_cust_rank_map = {}
lotmember_sku_meta_dict = {}
member_group_master_dict = {}
jan_master_dict, jan_title_dict, jan_std_price_dict = {}, {}, {}
customer_master_df = pd.DataFrame()
staff_target_master = DEFAULT_STAFF_TARGETS
hanko_bytes, hanko_file_path = None, None
logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map = {}, {}, pd.DataFrame(), {}
raw_prod_title_map = {}

_loaded_master_flags = set()

def _get_order_r_master_zero_copy():
    """@st.cache_resource の order_r 辞書をコピー無し・0.1ms で取得する"""
    m_p, m_t = get_order_r_master_info()
    if m_p:
        return _load_order_r_all_sheets(m_p, m_t), m_p, m_t
    return None, None, 0

def ensure_cost_master():
    global cost_master_dict
    if not cost_master_dict:
        m_data, _, _ = _get_order_r_master_zero_copy()
        if m_data and m_data.get("cost_dict"):
            cost_master_dict = m_data["cost_dict"]
        else:
            _cp, _cm = get_cost_master_file_info()
            cost_master_dict = load_cost_master(_cp, _cm)
    if cost_master_dict:
        _loaded_master_flags.add("cost")
    return cost_master_dict

def ensure_jan_master():
    global jan_master_dict, jan_title_dict, jan_std_price_dict
    if "jan" not in _loaded_master_flags:
        m_data, _, _ = _get_order_r_master_zero_copy()
        if m_data and (m_data.get("jan_dict") or m_data.get("full_title_dict")):
            jan_master_dict = m_data["jan_dict"]
            jan_title_dict = m_data["full_title_dict"]
            jan_std_price_dict = m_data["std_price_dict"]
        else:
            _jp, _jm = get_jan_file_info()
            jan_master_dict, jan_title_dict, jan_std_price_dict = load_jan_master_v2(_jp, _jm)
        if jan_master_dict or jan_title_dict:
            _loaded_master_flags.add("jan")
    return jan_master_dict, jan_title_dict, jan_std_price_dict

def ensure_member_price_master():
    global member_p_path, member_p_mtime, member_cust_sku_map, member_default_min_map, member_cust_sku_counts, rank_price_master_map
    if "member_price" not in _loaded_master_flags:
        m_data, m_p, m_t = _get_order_r_master_zero_copy()
        if m_data and (m_data.get("cust_sku_map") or m_data.get("default_min_map")):
            member_p_path, member_p_mtime = m_p, m_t
            member_cust_sku_map = m_data["cust_sku_map"]
            member_default_min_map = m_data["default_min_map"]
            member_cust_sku_counts = m_data.get("cust_sku_counts") or {}
            rank_price_master_map = m_data.get("rank_price_map") or {}
        else:
            member_p_path, member_p_mtime = get_member_price_file_info()
            member_cust_sku_map, member_default_min_map = load_member_price_master_v2(member_p_path, member_p_mtime)
        _loaded_master_flags.add("member_price")
    return member_cust_sku_map, member_default_min_map

def ensure_lotmember_and_group_masters():
    global lotmember_sku_meta_dict, member_group_master_dict
    if "lot_grp" not in _loaded_master_flags:
        m_data, _, _ = _get_order_r_master_zero_copy()
        sku_m = (m_data.get("sku_meta") or {}) if isinstance(m_data, dict) else {}
        grp_m = (m_data.get("grp_map") or {}) if isinstance(m_data, dict) else {}
        if not sku_m:
            _lp, _lm = get_lotmember_template_file_info()
            sku_m = load_lotmember_sku_master(_lp, _lm) or {}
        if not grp_m:
            _gp, _gm = get_member_group_file_info()
            grp_m = load_member_group_master(_gp, _gm) or {}
        lotmember_sku_meta_dict = sku_m
        member_group_master_dict = grp_m
        if sku_m and grp_m:
            _loaded_master_flags.add("lot_grp")
    return lotmember_sku_meta_dict, member_group_master_dict

def ensure_customer_master():
    global customer_master_df, est_cust_options, est_cust_lookup, est_cust_lookup_norm, est_cust_rank_map
    if "customer" not in _loaded_master_flags:
        m_data, _, _ = _get_order_r_master_zero_copy()
        if m_data and isinstance(m_data.get("customer_df"), pd.DataFrame) and not m_data["customer_df"].empty:
            customer_master_df = m_data["customer_df"]
            est_cust_options = m_data.get("cust_options") or ["（手動入力）"]
            est_cust_lookup = m_data.get("cust_lookup") or {}
            est_cust_lookup_norm = m_data.get("cust_lookup_norm") or {}
            est_cust_rank_map = m_data.get("cust_rank_map") or {}
        else:
            _cup, _cum = get_customer_file_info()
            customer_master_df = load_customer_master(_cup, _cum)
            if not customer_master_df.empty:
                cust_built = build_customer_master_entries(
                    customer_master_df,
                    norm_comp_fn=_norm_comp_key_strict,
                    normalize_rank_fn=_normalize_cust_rank_label,
                )
                est_cust_options = cust_built["cust_options"]
                est_cust_lookup = cust_built["cust_lookup"]
                est_cust_lookup_norm = cust_built["cust_lookup_norm"]
                est_cust_rank_map = cust_built["cust_rank_map"]
        if not customer_master_df.empty and len(est_cust_options) > 1:
            _loaded_master_flags.add("customer")
    return customer_master_df

def ensure_target_master():
    global staff_target_master
    if "target" not in _loaded_master_flags:
        _tp, _tm = get_target_file_info()
        staff_target_master = load_staff_target_master(_tp, _tm)
        _loaded_master_flags.add("target")
    return staff_target_master

def ensure_hanko():
    global hanko_bytes, hanko_file_path
    if "hanko" not in _loaded_master_flags:
        hanko_bytes, hanko_file_path = get_hanko_bytes()
        _loaded_master_flags.add("hanko")
    return hanko_bytes, hanko_file_path

@st.cache_data(show_spinner=False, ttl=60, max_entries=1)
def _read_b2b_json_slim_cached(file_path, file_mtime):
    try:
        with open(file_path, "r", encoding="utf-8") as fp:
            d = json.load(fp)
        return {"orders_map": d.get("orders_map") or {}, "updated_at": d.get("updated_at") or file_mtime}
    except Exception:
        return {"orders_map": {}, "updated_at": ""}


def _sync_b2b_cache_lightweight_if_needed(min_check_interval=60):
    """
    クラウド環境（スタッフモード含む）で在庫チャット・在庫アラート・発注検討表を開いた際、
    b2b_orders_cache.json 1ファイルだけの modifiedTime を軽量確認（最大60秒に1回）して
    スマレジ在庫確保・最新注文をタイムラグ少なく自動反映する。ローカルGドライブ直結時は即スキップ。
    """
    if LOCAL_MEETING_MODE or os.path.exists(BASE_SHARE):
        return False
    b2b_dst = os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json")
    now_ts = time.time()
    last_chk = float(st.session_state.get("_b2b_lw_drive_check_ts", 0.0))
    if os.path.exists(b2b_dst) and (now_ts - last_chk) < float(min_check_interval):
        return False
    st.session_state["_b2b_lw_drive_check_ts"] = now_ts
    marker_p = b2b_dst + ".drive_mtime"
    saved_mt = ""
    if os.path.exists(marker_p):
        try:
            with open(marker_p, "r", encoding="utf-8") as fm:
                saved_mt = fm.read().strip()
        except Exception:
            saved_mt = ""
    service, folder_id = get_gdrive_service_and_folder(timeout_sec=12)
    if not service or not folder_id:
        return False
    try:
        q = f"'{folder_id}' in parents and name = 'b2b_orders_cache.json' and trashed = false"
        res = service.files().list(
            q=q,
            fields="files(id, name, modifiedTime)",
            orderBy="modifiedTime desc",
            pageSize=3,
            supportsAllDrives=True,
            includeItemsFromAllDrives=True,
        ).execute().get("files", [])
        if not res:
            return False
        it0 = res[0]
        drive_mt = str(it0.get("modifiedTime", "") or "").strip()
        if (not os.path.exists(b2b_dst)) or (drive_mt and drive_mt != saved_mt):
            _download_gdrive_file_atomic(service, it0["id"], b2b_dst, copy_to_base=True, is_gsheet=False, drive_mtime=drive_mt)
            clear_caches_for_changed_files(["b2b_orders_cache.json"])
            return True
    except Exception:
        pass
    return False


def _load_b2b_cache_for_stock_chat():
    """在庫チャット疑似RT用の軽量B2Bキャッシュ読込（API非実行・60秒キャッシュ＋クラウド軽量鮮度確認）"""
    _sync_b2b_cache_lightweight_if_needed(min_check_interval=60)
    cands = [
        os.path.join(BASE_SHARE, "b2b_orders_cache.json"),
        os.path.join(GDRIVE_SYNC_DIR, "b2b_orders_cache.json"),
        os.path.join(BASE_DIR, "b2b_orders_cache.json"),
    ]
    best_p, best_mt = None, -1.0
    for cp in cands:
        if cp and os.path.exists(cp):
            try:
                mt = os.path.getmtime(cp)
                if mt > best_mt:
                    best_mt, best_p = mt, cp
            except Exception:
                pass
    if not best_p:
        return {"orders_map": {}, "updated_at": ""}
    return _read_b2b_json_slim_cached(best_p, best_mt)


def _get_inv_files_meta_for_freshness():
    """4ソース鮮度ガード用：青山・名古屋ロジザード／弥生確保／発注表の実更新時刻（Drive同期メタ優先）を返す"""
    sync_meta_by_name = {}
    meta_p = os.path.join(GDRIVE_SYNC_DIR, "_sync_meta.json")
    if os.path.exists(meta_p):
        try:
            with open(meta_p, "r", encoding="utf-8") as fp:
                sm = json.load(fp)
            if isinstance(sm, dict):
                for _k, _v in sm.items():
                    if isinstance(_k, str) and _k.startswith("__name__:") and _v:
                        sync_meta_by_name[_k[len("__name__:"):]] = str(_v)
                    elif isinstance(_v, dict) and _v.get("name") and _v.get("modifiedTime"):
                        sync_meta_by_name[str(_v["name"])] = str(_v["modifiedTime"])
        except Exception:
            pass

    def _ts_of(info_tup):
        p, mt = info_tup if isinstance(info_tup, (list, tuple)) and len(info_tup) >= 2 else (None, 0)
        if not p or not os.path.exists(p):
            return None
        marker = str(p) + ".drive_mtime"
        if os.path.exists(marker):
            try:
                txt = open(marker, "r", encoding="utf-8").read().strip()
                if txt:
                    return txt
            except Exception:
                pass
        # クラウド同期フォルダまたはBASE_DIR複製ファイルでも _sync_meta.json の実Drive modifiedTime を優先（DL時刻による偽最新を防止！）
        try:
            bn = os.path.basename(p)
            if bn in sync_meta_by_name and (
                os.path.abspath(p).startswith(os.path.abspath(GDRIVE_SYNC_DIR))
                or os.path.abspath(p).startswith(os.path.abspath(BASE_DIR))
            ):
                return sync_meta_by_name[bn]
        except Exception:
            pass
        return mt if mt and mt > 0 else os.path.getmtime(p)
    return {
        "aoyama_ts": _ts_of(ao_info),
        "nagoya_ts": _ts_of(ng_info),
        "kakuho_ts": _ts_of(kk_info),
        "hacchu_ts": _ts_of(hc_info),
    }


@st.cache_data(ttl=60, show_spinner=False)
def _load_shared_proc_edits_cached():
    try:
        d = load_saved_procurement_edits(prefer_drive=(not os.path.exists(BASE_SHARE)))
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}

def _overlay_proc_shared_edits_on_hacchu(base_hm):
    edits = _load_shared_proc_edits_cached()
    if not edits:
        return base_hm
    out_hm = dict(base_hm or {})
    for raw_k, ed in edits.items():
        if not isinstance(ed, dict):
            continue
        sk = clean_code_str(ed.get("sku") or raw_k)
        if not sk:
            continue
        entry = dict(out_hm.get(sk) or {})
        if str(ed.get("dec", "") or "").strip():
            entry["decision"] = str(ed.get("dec")).strip()
        if str(ed.get("odate", "") or "").strip():
            entry["order_date"] = str(ed.get("odate")).strip()
        if str(ed.get("ndate", "") or "").strip():
            entry["incoming_date"] = str(ed.get("ndate")).strip()
        p1_v = int(clean_num(ed.get("p1", 0)))
        p2_v = int(clean_num(ed.get("p2", 0)))
        if p1_v + p2_v > 0:
            entry["order_point"] = float(p1_v + p2_v)
            entry["order_point_1"] = p1_v
            entry["order_point_2"] = p2_v
        if ed.get("updated_at"):
            entry["shared_updated_at"] = str(ed.get("updated_at"))
        out_hm[sk] = entry
    return out_hm

def ensure_inventory_masters():
    global logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map
    if "inventory" not in _loaded_master_flags:
        _sync_b2b_cache_lightweight_if_needed(min_check_interval=60)
        _li, _yk_map, _yk_df, _hm = load_inventory_and_order_data(ao_info, ng_info, kk_info, hc_info)
        logi_inv_map = _li
        hacchu_master_map = _overlay_proc_shared_edits_on_hacchu(_hm)
        yayoi_kakuho_map, yayoi_kakuho_df = _overlay_smaregi_kakuho_on_masters(
            _yk_map, _yk_df, hacchu_master_map, _get_b2b_cache_file_info(),
            cust_to_staff_map=globals().get("cached_cust_to_staff_map"),
        )
        _loaded_master_flags.add("inventory")
    return logi_inv_map, yayoi_kakuho_map, yayoi_kakuho_df, hacchu_master_map

@st.cache_resource(show_spinner=False, max_entries=1)
def _build_raw_prod_title_map_cached(df_len, sig, m_p_raw, m_t_raw):
    rmap = {}
    if not df.empty and "元商品名" in df.columns and "商品コード" in df.columns:
        rmap = df.dropna(subset=["商品コード", "元商品名"]).drop_duplicates(subset=["商品コード"]).set_index("商品コード")["元商品名"].to_dict()
    if m_p_raw:
        _m_data_raw = _load_order_r_all_sheets(m_p_raw, m_t_raw)
        if _m_data_raw:
            if _m_data_raw.get("full_title_dict"):
                for _kt, _vt in _m_data_raw["full_title_dict"].items():
                    if _kt not in rmap and _vt:
                        rmap[_kt] = str(_vt).strip()
            if _m_data_raw.get("raw_title_dict"):
                rmap.update(_m_data_raw["raw_title_dict"])
    return rmap

def ensure_raw_prod_title_map():
    global raw_prod_title_map
    if "raw_title" not in _loaded_master_flags:
        _mp, _mt = get_order_r_master_info()
        raw_prod_title_map = _build_raw_prod_title_map_cached(len(df), _data_sig, _mp, _mt)
        _loaded_master_flags.add("raw_title")
    return raw_prod_title_map

@st.cache_data(show_spinner=False, max_entries=1)
def _get_sales_summary_meta(df_len, sig):
    """27万行フルスキャンを毎回走らせず、最新日・年月一覧・担当者辞書を1回だけキャッシュ"""
    if df.empty:
        return None, [], [], datetime(2022, 1, 1).date(), datetime.now().date(), [], {}
    if "得意先名" in df.columns and "日付_dt" in df.columns:
        _y_mask = df["得意先名"] != "アマゾンセラー"
        _max_y_dt = df.loc[_y_mask, "日付_dt"].max()
    elif "日付_dt" in df.columns:
        _max_y_dt = df["日付_dt"].max()
    else:
        _max_y_dt = None

    _v_ym = sorted([str(x).strip() for x in df["年月"].dropna().unique() if str(x).strip() not in ["", "nan", "None"]]) if "年月" in df.columns else []
    _desc_ym = sorted(_v_ym, reverse=True)
    _v_dts = df["日付_dt"].dropna() if "日付_dt" in df.columns else pd.Series(dtype="datetime64[ns]")
    _min_d = _v_dts.min().date() if not _v_dts.empty else datetime(2022, 1, 1).date()
    _max_d = _v_dts.max().date() if not _v_dts.empty else datetime.now().date()
    _staffs = sorted([str(x).strip() for x in df["担当者"].dropna().unique() if str(x).strip() not in ["", "nan", "None"]]) if "担当者" in df.columns else []
    _c2s = {}
    if "得意先名" in df.columns and "担当者" in df.columns:
        _st_non_empty = df[df["担当者"].astype(str).str.strip().ne("")]
        if not _st_non_empty.empty:
            _c2s = _st_non_empty.groupby("得意先名")["担当者"].last().to_dict()
    return _max_y_dt, _v_ym, _desc_ym, _min_d, _max_d, _staffs, _c2s

@st.cache_data(show_spinner=False, max_entries=1)
def _get_code_to_name_fast(df_len, sig, jan_len):
    c2n = (
        df.dropna(subset=["商品コード", "商品名"])
        .drop_duplicates(subset=["商品コード"])
        .set_index("商品コード")["商品名"]
        .to_dict()
        if not df.empty else {}
    )
    for _kt, _vt in (jan_title_dict or {}).items():
        _sk = str(_kt).strip()
        if _vt and str(_vt).strip() not in ("", "nan") and _sk not in c2n:
            c2n[_sk] = str(_vt).strip()
    return c2n

_max_yayoi_dt, valid_ym, desc_valid_ym, min_date, max_date, cached_staff_list, cached_cust_to_staff_map = _get_sales_summary_meta(len(df), _data_sig)
_max_dt_str = _max_yayoi_dt.strftime("%Y/%m/%d") if pd.notna(_max_yayoi_dt) else "未取得"

# Phase 2: URLパラメータ ?staff=... とサイドバーの「マイ担当者」を先に初期化
_valid_staff_names = list(STAFF_MAP.values())
_qp_staff_raw = st.query_params.get("staff", "")
_qp_staff_str = _qp_staff_raw[0] if isinstance(_qp_staff_raw, list) else str(_qp_staff_raw or "")
_qp_staff_norm = convert_staff_name(_qp_staff_str.strip()) if _qp_staff_str.strip() else ""
if "_bookmark_staff_sel" not in st.session_state:
    st.session_state["_bookmark_staff_sel"] = _qp_staff_norm if _qp_staff_norm in _valid_staff_names else "（指定なし）"

_qp_mobile_raw = st.query_params.get("mobile", "")
_qp_mobile_str = _qp_mobile_raw[0] if isinstance(_qp_mobile_raw, list) else str(_qp_mobile_raw)
if "mobile_opt_toggle" not in st.session_state and (
    _qp_mobile_str.strip().lower() in ("1", "true", "yes", "on")
    or bool(st.session_state.get("_mobile_mode_locked", False))
):
    st.session_state["mobile_opt_toggle"] = True
elif bool(st.session_state.get("_mobile_mode_locked", False)) and not st.session_state.get("mobile_opt_toggle", False):
    st.session_state["mobile_opt_toggle"] = True

_cur_bm_staff_preview = "" if st.session_state.get("_bookmark_staff_sel", "（指定なし）") == "（指定なし）" else st.session_state.get("_bookmark_staff_sel", "")
is_mobile_view = bool(st.session_state.get("mobile_opt_toggle", False))
if (not _is_mtg_proj_clean) and (not is_mobile_view):
    st.markdown(
        build_sync_health_bar_html(
            _max_yayoi_dt,
            ao_info[1],
            ng_info[1],
            active_staff=_cur_bm_staff_preview,
            is_staff_role=IS_STAFF_ROLE,
        ),
        unsafe_allow_html=True
    )

    _cur_vm_hdr_preview = st.session_state.get("active_view_mode", "")
    _show_client_safe_pc = is_client_safe_supported_view(_cur_vm_hdr_preview)
    if _show_client_safe_pc:
        col_status, col_safe_tg, col_mob_toggle, col_upload = st.columns([2.25, 0.95, 0.95, 1.55])
    else:
        col_status, col_mob_toggle, col_upload = st.columns([2.85, 0.95, 1.6])
        col_safe_tg = None
    with col_status:
        if IS_STAFF_ROLE:
            st.markdown(
                f"<div class='pc-hdr-title-line'>📊 <b>売上管理＆営業分析</b> ｜ 最新日: <b>{_max_dt_str}</b>（{len(df):,}行）</div>",
                unsafe_allow_html=True,
            )
        else:
            _diag_msg = st.session_state.get("_gdrive_diag", "同期未実行")
            st.markdown(
                f"<div class='pc-hdr-title-line' title='{str(_diag_msg).replace(chr(39), '')}'>📊 <b>売上管理＆営業分析</b> ｜ 最新日: <b>{_max_dt_str}</b>（{len(df):,}行）｜ 🔍 {_diag_msg}</div>",
                unsafe_allow_html=True,
            )
    if col_safe_tg is not None:
        with col_safe_tg:
            st.toggle(
                "🕶️ 商談モード",
                value=bool(st.session_state.get("client_safe_mode", False)),
                key="client_safe_mode",
                help="ONにすると原価・粗利・他社名（確保内訳等）を一括非表示にします（チャット・売上・発注画面対象）。",
            )
    with col_mob_toggle:
        is_mobile_view = st.toggle("📱 スマホ表示", value=False, key="mobile_opt_toggle")
    with col_upload:
        if LOCAL_MEETING_MODE:
            if st.button("🔄 ローカル再読込", type="primary", use_container_width=True, key="top_local_reload_btn", help="ローカル会議モード（自動同期OFF）でキャッシュを再読込します"):
                clear_all_app_caches()
                st.rerun()
        elif IS_STAFF_ROLE:
            if st.button("🔄 最新データに更新", type="primary", use_container_width=True, key="staff_manual_diff_sync_btn", help="スタッフは自動同期OFFで高速動作中です。最新化したい時だけ押してください。"):
                with st.spinner("最新ファイルを差分確認しています..."):
                    sync_all_from_gdrive(force=False, ignore_interval=True)
                    st.session_state["_just_gdrive_sync_msg"] = st.session_state.get("_gdrive_diag", "")
                st.rerun()
        if IS_ADMIN_ROLE:
            with st.expander("🔑 管理人メニュー", expanded=False):
                if _AUTH_USING_DEFAULT_PW:
                    st.warning(
                        "⚠️ 初期パスワードが有効です。Streamlit Cloud の **Secrets** に "
                        "`admin_password` と `staff_password` を設定してください。"
                    )
                _auto_st_ui = _load_auto_sync_state()
                _int_opts = [5, 10, 15, 30, 60, 0]
                _cur_int = _auto_st_ui.get("interval_min", DEFAULT_AUTO_SYNC_INTERVAL_MIN)
                if _cur_int not in _int_opts:
                    _cur_int = DEFAULT_AUTO_SYNC_INTERVAL_MIN
                _sel_int = st.selectbox(
                    "⏱️ Googleドライブ自動差分同期の間隔（管理人ログイン時）",
                    _int_opts,
                    index=_int_opts.index(_cur_int),
                    format_func=lambda m: f"{m}分ごとに自動で最新CSVを確認" if m > 0 else "手動のみ（自動同期OFF）",
                    key="gdrive_auto_sync_interval_sel",
                )
                if _sel_int != _cur_int:
                    _auto_st_ui["interval_min"] = int(_sel_int)
                    _save_auto_sync_state(_auto_st_ui)
                    st.rerun()

                _sync_b1, _sync_b2 = st.columns([1.6, 1.0])
                with _sync_b1:
                    if st.button("☁️ 今すぐ最新ファイルを差分同期（高速）", type="primary", use_container_width=True):
                        sync_all_from_gdrive(force=False, ignore_interval=True)
                        st.session_state["_just_gdrive_sync_msg"] = st.session_state.get("_gdrive_diag", "")
                        st.rerun()
                with _sync_b2:
                    if st.button("🔁 全件再DL", use_container_width=True, help="キャッシュを無視して全ファイルを強制再ダウンロードします"):
                        sync_all_from_gdrive(force=True, ignore_interval=True)
                        st.session_state["_just_gdrive_sync_msg"] = st.session_state.get("_gdrive_diag", "")
                        clear_all_app_caches()
                        st.rerun()

                if st.button(
                    "🛟 欠損売上データを自動復旧（ドライブ過去版＋済フォルダCSVから完全復元）",
                    type="primary",
                    use_container_width=True,
                    key="admin_recover_missing_sales_btn",
                    help="11月・12月などの欠損日をGoogleドライブの過去版履歴と『済』フォルダ内CSV・アマゾン年別フォルダから自動復元します。",
                ):
                    with st.spinner("Googleドライブの過去版履歴と『済』フォルダ等の売上CSVから欠損データを復元しています..."):
                        _rec_ok, _rec_msg = recover_missing_sales_from_gdrive_and_local(df, days_back=120)
                    st.session_state["_just_gdrive_sync_msg"] = _rec_msg
                    if _rec_ok:
                        st.success(_rec_msg)
                        time.sleep(0.5)
                        st.rerun()
                    else:
                        st.error(_rec_msg)

                if st.button("🔄 全弥生CSVのM列(担当コード)から担当者を再読込・修復", use_container_width=True):
                    with st.spinner("Googleドライブ（『済』フォルダ含む）とローカルの弥生CSVからM列の担当コードを再読込しています..."):
                        service, folder_id = get_gdrive_service_and_folder()
                        if service and folder_id:
                            try:
                                from googleapiclient.http import MediaIoBaseDownload
                                q_y = "name contains 'yayoi_' and trashed = false"
                                res_y = service.files().list(
                                    q=q_y, fields="files(id, name, modifiedTime)", pageSize=500,
                                    supportsAllDrives=True, includeItemsFromAllDrives=True
                                ).execute().get("files", [])
                                res_y.sort(key=lambda x: x.get("modifiedTime", ""), reverse=True)
                                seen_y = set()
                                for it in res_y:
                                    fn = it.get("name", "")
                                    if fn.lower().endswith(".csv") and fn not in seen_y:
                                        seen_y.add(fn)
                                        dst_p = os.path.join(GDRIVE_SYNC_DIR, fn)
                                        if not os.path.exists(dst_p):
                                            req = service.files().get_media(fileId=it["id"], supportsAllDrives=True)
                                            fh = io.BytesIO()
                                            dl = MediaIoBaseDownload(fh, req)
                                            done = False
                                            while not done:
                                                _, done = dl.next_chunk()
                                            with open(dst_p, "wb") as f_out:
                                                f_out.write(fh.getvalue())
                            except Exception:
                                pass

                        all_y_csvs = (
                            glob.glob(os.path.join(GDRIVE_SYNC_DIR, "yayoi_*.csv")) +
                            glob.glob(os.path.join(BASE_SHARE, "**", "yayoi_*.csv"), recursive=True) +
                            glob.glob(os.path.join(BASE_DIR, "yayoi_*.csv"))
                        )
                        uniq_map = {}
                        for p in all_y_csvs:
                            bn = os.path.basename(p)
                            if bn not in uniq_map:
                                uniq_map[bn] = p
                        raw_list = [_read_single_csv(p) for p in uniq_map.values()]
                        valid_r = [d for d in raw_list if d is not None and not d.empty]
                        if valid_r:
                            re_df = _parse_raw_df_to_standard(pd.concat(valid_r, ignore_index=True))
                            re_dates = set(re_df["日付"].dropna().unique())
                            ensure_cost_master()
                            ensure_jan_master()
                            kept_df = df[~df["日付"].isin(re_dates) | (df["得意先名"] == "アマゾンセラー")].copy()
                            fixed_df = finalize_sales_df(pd.concat([kept_df, re_df], ignore_index=True), cost_master_dict, jan_title_dict)
                            save_parquet_and_sync(fixed_df, CACHE_FILE, "sales_cache.parquet")
                            clear_all_app_caches()
                            st.success(f"✅ {len(valid_r)}件の弥生CSVのM列（担当コード）から担当者を正確に復元しました！")
                            time.sleep(0.5)
                            st.rerun()

                up_tab1, up_tab2, up_tab3, up_tab4, up_tab5 = st.tabs([
                    "📄 売上CSV追加",
                    "📦 在庫・確保更新",
                    "💾 バックアップ",
                    "📊 利用ログ・要望",
                    "🛡️ 検品・障害監視"
                ])

                with up_tab1:
                    up_csv_type = st.radio("種類", ["弥生売上CSV", "アマゾンセラーCSV"], horizontal=True, key="up_csv_type_radio")
                    amz_ym_input = ""
                    if up_csv_type == "アマゾンセラーCSV":
                        amz_ym_input = st.text_input("対象年月 (ファイル名に年月が無い場合に適用)", value=datetime.now().strftime("%Y年%m月"), key="amz_ym_input_box")

                    uploaded_files = st.file_uploader("CSVファイルを選択 (複数可)", type=["csv"], accept_multiple_files=True, key="csv_uploader_widget")
                    if uploaded_files and st.button("＋ 売上データベースに追加反映", type="primary", use_container_width=True):
                        added_yayoi, added_amz = [], []
                        for uf in uploaded_files:
                            if up_csv_type == "弥生売上CSV":
                                raw_d = _read_single_csv(uf, explicit_name=uf.name)
                                if raw_d is not None and not raw_d.empty:
                                    added_yayoi.append(_parse_raw_df_to_standard(raw_d))
                            else:
                                has_m_in_name = bool(re.search(r'(20\d{2})[年/\-_]*(\d{1,2})月?', uf.name))
                                amz_d = _read_amazon_seller_csv(uf, explicit_name=uf.name, override_ym=(None if has_m_in_name else amz_ym_input))
                                if amz_d is not None and not amz_d.empty:
                                    added_amz.append(amz_d)
                                else:
                                    st.warning(f"⚠️ `{uf.name}` はアマゾンセラー売上CSVの形式ではないためスキップしました（種類が「弥生売上CSV」でないかご確認ください）。")

                        base_df = df.copy()
                        if added_amz:
                            amz_concat = pd.concat(added_amz, ignore_index=True)
                            replace_yms = set(amz_concat["年月"].dropna().unique())
                            base_df = base_df[~((base_df["得意先名"] == "アマゾンセラー") & (base_df["年月"].isin(replace_yms)))].copy()
                            added_yayoi.append(amz_concat)

                        if added_yayoi:
                            ensure_cost_master()
                            ensure_jan_master()
                            new_merged = pd.concat([base_df] + added_yayoi, ignore_index=True)
                            name_lookup = dict(jan_title_dict or {})
                            valid_names = new_merged[(new_merged["商品名"].notna()) & (new_merged["商品名"].astype(str) != new_merged["商品コード"].astype(str)) & (new_merged["商品名"].astype(str).str.strip() != "")]
                            if not valid_names.empty:
                                name_lookup.update(valid_names.drop_duplicates(subset=["商品コード"]).set_index("商品コード")["商品名"].to_dict())
                            new_merged = finalize_sales_df(new_merged, cost_master_dict, name_lookup)

                            try:
                                save_parquet_and_sync(new_merged, CACHE_FILE, "sales_cache.parquet")
                                clear_all_app_caches()
                                st.success("データを追加・保存しました！")
                                st.rerun()
                            except Exception as e:
                                st.error(f"保存エラー: {e}")

                with up_tab2:
                    st.caption("ロジザード在庫csv（青山・名古屋）、在庫確保.xlsx、発注検討表.xlsx、order_r（マスター）.xlsxを自動検品してから最新に上書きします。")
                    inv_up_files = st.file_uploader("在庫・確保・マスターファイルを選択", type=["csv", "xlsx", "xls"], accept_multiple_files=True, key="inv_uploader_widget")
                    _inv_insp_results = []
                    _inv_has_ng = False
                    if inv_up_files:
                        for iuf in inv_up_files:
                            _ires = inspect_csv_or_excel(iuf.getvalue(), filename=iuf.name)
                            _inv_insp_results.append((iuf, _ires))
                            if not _ires["ok"]:
                                _inv_has_ng = True
                                st.error(f"🔴 `{iuf.name}`：{_ires['summary']}")
                                for _ie in _ires["errors"][:3]:
                                    st.caption(f"・{_ie}")
                            elif _ires["warnings"]:
                                st.warning(f"🟡 `{iuf.name}`：{_ires['summary']}")
                            else:
                                st.success(f"✅ `{iuf.name}` → `{_ires.get('target_filename') or iuf.name}`（{_ires['detected_label']} / {_ires['row_count']:,}行）")
                    if inv_up_files and st.button("📁 検品済データを最新に更新", type="primary", use_container_width=True, disabled=_inv_has_ng):
                        for iuf, _ires in _inv_insp_results:
                            fn = iuf.name
                            save_name = _ires.get("target_filename") or fn
                            if save_name == fn:
                                if "青山" in fn and fn.endswith(".csv"): save_name = "ロジザード在庫 (青山).csv"
                                elif "名古屋" in fn and fn.endswith(".csv"): save_name = "ロジザード在庫 (名古屋).csv"
                                elif "在庫確保" in fn: save_name = "在庫確保.xlsx"
                                elif "発注検討" in fn: save_name = "発注検討表.xlsx"
                                elif "order_r" in fn.lower() or "マスター" in fn: save_name = "order_r（マスター）.xlsx"
                            for target_d in [GDRIVE_SYNC_DIR, BASE_DIR]:
                                with open(os.path.join(target_d, save_name), "wb") as f_out:
                                    f_out.write(iuf.getbuffer())
                            upload_file_to_gdrive(os.path.join(BASE_DIR, save_name), save_name)
                        clear_all_app_caches()
                        st.success("✅ 検品済みデータを更新しました！")
                        time.sleep(0.4)
                        st.rerun()

                with up_tab3:
                    if st.button("📦 バックアップDLボタンを準備（押した時だけ読込）", use_container_width=True, key="prep_admin_backup_btn"):
                        st.session_state["_admin_backup_ready"] = True
                    if st.session_state.get("_admin_backup_ready"):
                        if os.path.exists(CACHE_FILE):
                            with open(CACHE_FILE, "rb") as f_pq:
                                st.download_button("💾 ① 売上DB (sales_cache.parquet) DL", data=f_pq.read(), file_name="sales_cache.parquet", mime="application/octet-stream", use_container_width=True)
                        quotes_now = load_saved_quotes()
                        st.download_button("💾 ② 保存済み見積 (saved_estimates.json) DL", data=json.dumps(quotes_now, ensure_ascii=False, indent=2).encode("utf-8"), file_name="saved_estimates.json", mime="application/json", use_container_width=True)
                        meeting_now = load_saved_meeting_sheet_data()
                        st.download_button("💾 ③ 会議シート (saved_meeting_sheet.json) DL", data=json.dumps(meeting_now, ensure_ascii=False, indent=2).encode("utf-8"), file_name="saved_meeting_sheet.json", mime="application/json", use_container_width=True)
                        _prop_raw_bak = _load_newest_json_from_paths([os.path.join(BASE_SHARE, "saved_proposals.json"), os.path.join(BASE_DIR, "saved_proposals.json"), os.path.join(GDRIVE_SYNC_DIR, "saved_proposals.json")], list) or []
                        st.download_button("💾 ④ 商品提案 (saved_proposals.json) DL", data=json.dumps(_prop_raw_bak, ensure_ascii=False, indent=2).encode("utf-8"), file_name="saved_proposals.json", mime="application/json", use_container_width=True)
                    _bak_cnt = len(glob.glob(os.path.join(_get_backup_dir(), "*.bak.json")))
                    st.caption(f"🛡️ 自動世代バックアップ保護中（直近3世代自動退避／現在 {_bak_cnt} ファイル保持）")
                    restore_json = st.file_uploader("📂 JSONバックアップを復元", type=["json"], key="restore_json_up")
                    if restore_json and st.button("♻️ JSONを復元反映", use_container_width=True):
                        try:
                            loaded_j = json.loads(restore_json.getvalue().decode("utf-8"))
                            if isinstance(loaded_j, list):
                                is_prop_json = ("proposal" in restore_json.name.lower()) or any(isinstance(x, dict) and "prop_id" in x for x in loaded_j[:5])
                                if is_prop_json:
                                    _t_pf = os.path.join(BASE_SHARE, "saved_proposals.json") if os.path.exists(BASE_SHARE) else os.path.join(BASE_DIR, "saved_proposals.json")
                                    _atomic_write_json(_t_pf, loaded_j, keep_backups=3)
                                    _mirror_json_to_sync_cache(loaded_j, "saved_proposals.json")
                                    upload_file_to_gdrive(_t_pf, "saved_proposals.json")
                                    st.success(f"✅ 商品提案データ（{len(loaded_j)}件）を復元しました！")
                                else:
                                    save_quotes_list(loaded_j)
                                    st.session_state.saved_estimates = loaded_j
                                    st.success(f"✅ 保存済み見積（{len(loaded_j)}件）を復元しました！")
                            elif isinstance(loaded_j, dict):
                                save_meeting_sheet_data(loaded_j)
                                st.success("✅ 営業会議シートを復元しました！")
                            time.sleep(0.4)
                            st.rerun()
                        except Exception as e:
                            st.error(f"復元エラー: {e}")

                with up_tab4:
                    _u_stats = _load_usage_stats_data(prefer_drive=False)
                    _u_fb_list = _load_user_feedback_list(prefer_drive=False)
                    _lg_r1, _lg_r2 = st.columns([1.8, 1.0])
                    with _lg_r1:
                        st.caption("※スタッフ利用分のみ集計（管理人除外）。棚卸し・辞書追加・要望対応に使えます。")
                    with _lg_r2:
                        if st.button("☁️ 最新ログ再取得", key="admin_reload_usage_logs_btn", use_container_width=True):
                            _u_stats = _load_usage_stats_data(prefer_drive=True)
                            _u_fb_list = _load_user_feedback_list(prefer_drive=True)
                            st.rerun()

                    st.markdown("**💬 1行要望・不具合メモ**")
                    if not _u_fb_list:
                        st.caption("まだ要望メモはありません。")
                    else:
                        _open_cnt = sum(1 for x in _u_fb_list if str(x.get("status", "open")) != "done")
                        st.caption(f"未対応：{_open_cnt}件 ／ 全{len(_u_fb_list)}件")
                        for _fbi, _fb in enumerate(_u_fb_list[:20]):
                            _fb_id = str(_fb.get("id") or f"idx_{_fbi}")
                            _fb_done = str(_fb.get("status", "open")) == "done"
                            _fb_badge = "✅ 対応済" if _fb_done else "🟡 未対応"
                            _fbc1, _fbc2 = st.columns([3.2, 1.0])
                            with _fbc1:
                                st.markdown(
                                    f"<div style='font-size:12px; padding:4px 7px; border-radius:6px; border:1px solid #e2e8f0; background:{'#f8fafc' if _fb_done else '#fffbeb'}; margin-bottom:4px;'>"
                                    f"<b>{_fb_badge}</b> [{_fb.get('ts', '')}] 👤{_fb.get('staff', '未指定')} ({_fb.get('device', 'pc')})<br>"
                                    f"<span style='color:#0f172a;'>{str(_fb.get('text', '')).replace('<', '&lt;')}</span>"
                                    f"<div style='font-size:10.5px; color:#64748b;'>画面: {str(_fb.get('view', '')).replace('<', '&lt;')}</div>"
                                    f"</div>",
                                    unsafe_allow_html=True,
                                )
                            with _fbc2:
                                if st.button(
                                    "↩️ 戻す" if _fb_done else "✅ 対応済",
                                    key=f"admin_fb_toggle_{_fb_id}_{_fbi}",
                                    use_container_width=True,
                                ):
                                    _toggle_user_feedback_status_safe(_fb_id)
                                    st.rerun()

                    st.markdown("**📈 スタッフ画面別アクセス累計**")
                    _u_tots = _u_stats.get("totals") or {}
                    if _u_tots:
                        _u_rows = sorted(
                            [
                                {
                                    "画面": k,
                                    "合計": int(v or 0),
                                    "PC": int((_u_stats.get("pc_totals") or {}).get(k, 0) or 0),
                                    "スマホ": int((_u_stats.get("mobile_totals") or {}).get(k, 0) or 0),
                                }
                                for k, v in _u_tots.items()
                            ],
                            key=lambda r: -r["合計"],
                        )
                        st.dataframe(pd.DataFrame(_u_rows), use_container_width=True, hide_index=True, height=180)
                    else:
                        st.caption("まだ画面アクセス記録はありません。")

                    st.markdown("**🔎 0件検索語ログ（直近・辞書追加ヒント）**")
                    _u_zh = _u_stats.get("zero_hit_queries") or []
                    if _u_zh:
                        _zh_rows = [
                            {
                                "日時": x.get("ts", ""),
                                "検索語": x.get("query", ""),
                                "回数": int(x.get("count", 1) or 1),
                                "端末": x.get("device", "pc"),
                            }
                            for x in _u_zh[:30]
                            if isinstance(x, dict)
                        ]
                        st.dataframe(pd.DataFrame(_zh_rows), use_container_width=True, hide_index=True, height=180)
                    else:
                        st.caption("0件検索語はまだありません。")

                with up_tab5:
                    st.markdown("**🔍 アップロード前 総合CSV検品チェッカー（投入箱バッチと同一エンジン）**")
                    st.caption("スマレジ注文CSV・価格変更CSV・ロジザード在庫CSV・弥生/Amazon CSVをドロップすると、別会社上書き・原価割れ・99999・未登録品番・±25%ズレ等を即診断します。")
                    _chk_files = st.file_uploader(
                        "検品したいCSV / Excelを選択（複数可・反映は行いません）",
                        type=["csv", "xlsx", "xls"],
                        accept_multiple_files=True,
                        key="admin_precheck_csv_uploader",
                    )
                    if _chk_files:
                        ensure_cost_master()
                        ensure_jan_master()
                        ensure_member_price_master()
                        _known_skus_chk = set(clean_code_str(k) for k in (jan_title_dict or {}).keys()) | set(clean_code_str(k) for k in (cost_master_dict or {}).keys())
                        if not df.empty and "商品コード" in df.columns:
                            _known_skus_chk |= set(clean_code_str(s) for s in df["商品コード"].dropna().unique())
                        _b2b_chk_dict = _load_b2b_cache_for_stock_chat()
                        for _cf in _chk_files:
                            _cres = inspect_csv_or_excel(
                                _cf.getvalue(),
                                filename=_cf.name,
                                known_skus=_known_skus_chk if _known_skus_chk else None,
                                cost_master_dict=cost_master_dict,
                                registered_price_map=member_default_min_map,
                                b2b_orders_map=(_b2b_chk_dict or {}).get("orders_map") if isinstance(_b2b_chk_dict, dict) else None,
                            )
                            if _cres["ok"] and not _cres["warnings"]:
                                st.success(f"✅ `{_cf.name}` — {_cres['summary']}")
                            elif _cres["ok"]:
                                st.warning(f"🟡 `{_cf.name}` — {_cres['summary']}")
                            else:
                                st.error(f"🔴 `{_cf.name}` — {_cres['summary']}")
                            for _em in _cres["errors"]:
                                st.markdown(f"- 🔴 **エラー**：{_em}")
                            for _wm in _cres["warnings"]:
                                st.markdown(f"- 🟡 **注意**：{_wm}")

                    st.markdown("---")
                    st.markdown("**🛡️ サイレント障害ヘルスチェック ＆ 2段階通知ログ**")
                    _hc_b1, _hc_b2 = st.columns(2)
                    with _hc_b1:
                        _run_hc_now = st.button("🔍 今すぐヘルスチェック実行", type="primary", use_container_width=True, key="admin_run_health_check_btn")
                    with _hc_b2:
                        _save_bl_now = st.button("📌 現在の状態をベースライン保存", use_container_width=True, key="admin_save_health_baseline_btn")

                    if _save_bl_now or _run_hc_now:
                        ensure_cost_master()
                        ensure_jan_master()
                        ensure_member_price_master()
                        _cur_snap = compute_sales_health_snapshot(
                            df,
                            cost_master_dict=cost_master_dict,
                            jan_master_dict=jan_master_dict,
                            member_default_min_map=member_default_min_map,
                            now_jst=_now_jst_safe(),
                        )
                        if _save_bl_now:
                            _bl_path = _get_lightweight_log_primary_path(HEALTH_BASELINE_FILENAME)
                            _atomic_write_json(_bl_path, _cur_snap, keep_backups=2)
                            _mirror_json_to_sync_cache(_cur_snap, HEALTH_BASELINE_FILENAME)
                            try:
                                upload_file_to_gdrive(_bl_path, HEALTH_BASELINE_FILENAME)
                            except Exception:
                                pass
                            st.success(f"✅ ベースラインを保存しました（対象月数: {len(_cur_snap.get('monthly_sales') or {})}ヶ月 / 原価0円: {_cur_snap.get('zero_cost_count', 0)}件）。")

                        if _run_hc_now:
                            _prev_bl = _load_newest_json_from_paths(_get_lightweight_log_paths(HEALTH_BASELINE_FILENAME), dict) or {}
                            _prev_as = _load_newest_json_from_paths(_get_lightweight_log_paths(ALERT_STATE_FILENAME), dict) or {}
                            _ov_alerts_list = _load_newest_json_from_paths(_get_lightweight_log_paths("b2b_overwrite_alerts.json"), list) or []
                            _ov_open_cnt = sum(1 for x in _ov_alerts_list if isinstance(x, dict) and str(x.get("status", "open")) != "resolved")
                            _ng_dir_chk = os.path.join(BASE_SHARE, "投入箱", "要修正")
                            _ng_files_now = [
                                f for f in os.listdir(_ng_dir_chk)
                                if os.path.isfile(os.path.join(_ng_dir_chk, f)) and not f.endswith("_エラー理由.txt")
                            ] if os.path.isdir(_ng_dir_chk) else []
                            _b2b_up_s, _b2b_mt_v = _read_b2b_cache_updated_at_fast()
                            _b2b_dt_v = None
                            if _b2b_up_s:
                                for _fmt_h in ("%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M"):
                                    try:
                                        _b2b_dt_v = datetime.strptime(_b2b_up_s, _fmt_h)
                                        break
                                    except Exception:
                                        continue
                            if _b2b_dt_v is None and _b2b_mt_v > 0:
                                _b2b_dt_v = datetime.utcfromtimestamp(_b2b_mt_v) + timedelta(hours=9)

                            _act_alerts = evaluate_health_checks(
                                current_snapshot=_cur_snap,
                                baseline_snapshot=_prev_bl,
                                b2b_overwrite_open_count=_ov_open_cnt,
                                inbox_ng_files=_ng_files_now,
                                aoyama_mtime=float(ao_info[1] or 0),
                                nagoya_mtime=float(ng_info[1] or 0),
                                b2b_updated_at=_b2b_dt_v,
                                now_jst=_now_jst_safe(),
                            )
                            _next_as, _to_notify, _recovered = reconcile_alert_state(_prev_as, _act_alerts, now_jst=_now_jst_safe())
                            _as_path = _get_lightweight_log_primary_path(ALERT_STATE_FILENAME)
                            _atomic_write_json(_as_path, _next_as, keep_backups=2)
                            _mirror_json_to_sync_cache(_next_as, ALERT_STATE_FILENAME)
                            try:
                                upload_file_to_gdrive(_as_path, ALERT_STATE_FILENAME)
                            except Exception:
                                pass
                            _nlog_path = _get_lightweight_log_primary_path(ALERT_NOTIFICATION_LOG_FILENAME)
                            dispatch_alerts([LogFileNotificationAdapter(_nlog_path)], _to_notify, _recovered)
                            if not _act_alerts:
                                st.success("✅ 異常は検知されませんでした（オールグリーン）。")
                            else:
                                st.info(f"検知完了：発生中 {len(_act_alerts)}件（新規/再通知 {len(_to_notify)}件・復旧 {len(_recovered)}件）")

                    _disp_as = _load_newest_json_from_paths(_get_lightweight_log_paths(ALERT_STATE_FILENAME), dict) or {}
                    _disp_active = (_disp_as.get("active") or {}).values()
                    if _disp_active:
                        st.markdown("**現在発生中のアラート**")
                        for _da in _disp_active:
                            if not isinstance(_da, dict):
                                continue
                            if str(_da.get("severity")) == "critical":
                                st.error(f"**{_da.get('title', '')}**\n\n{_da.get('detail', '')}")
                            else:
                                st.warning(f"**{_da.get('title', '')}**\n\n{_da.get('detail', '')}")
                    else:
                        st.caption("現在アクティブな障害アラートはありません。")

                    _disp_hist = _disp_as.get("history") or []
                    if _disp_hist:
                        with st.expander(f"📜 通知・復旧履歴（直近 {min(len(_disp_hist), 20)} 件）", expanded=False):
                            st.dataframe(
                                pd.DataFrame([
                                    {
                                        "日時": h.get("ts", ""),
                                        "種別": "✅復旧" if h.get("event") == "recovered" else ("🔴即通知" if h.get("severity") == "critical" else "🟡ログ"),
                                        "タイトル": h.get("title", ""),
                                        "詳細": h.get("detail", ""),
                                    }
                                    for h in _disp_hist[:20]
                                    if isinstance(h, dict)
                                ]),
                                use_container_width=True,
                                hide_index=True,
                                height=180,
                            )

if df.empty:
    st.error("売上データが見つかりませんでした。右上の「📥 データ追加・在庫更新・バックアップ」から「☁️ Googleドライブの最新ファイルを今すぐ同期」を押すか、GitHubの `sales_cache.parquet` を確認してください。")
    st.stop()

_cur_ym_cap = _now_jst_safe().strftime("%Y年%m月")
_non_future_valid_ym = [ym for ym in valid_ym if ym <= _cur_ym_cap]
latest_ym = _non_future_valid_ym[-1] if _non_future_valid_ym else (valid_ym[-1] if valid_ym else _cur_ym_cap)

curr_y = int(latest_ym[:4]) if len(latest_ym) >= 4 else _now_jst_safe().year
curr_m = int(latest_ym[5:7]) if len(latest_ym) >= 7 else 1
fiscal_year = curr_y if curr_m >= 7 else curr_y - 1

VIEW_CATEGORIES = {
    "🏛️ 営業会議": [
        '🏛️ 営業会議ダッシュボード（統合版）',
    ],
    "🤖 AIアシスタント": [
        AI_ASSISTANT_VIEW_NAME,
    ],
    "📊 売上分析": [
        '🏢 得意先別ランキング',
        '📦 商品別売上ランキング',
        '👤 担当者別 売上＆目標達成分析',
        '✨ 新商品売上分析（直近1年）',
        '📈 商品別 前年実績比較',
        '📊 得意先別 前年実績比較',
    ],
    "⚡ B2B・在庫・Amazon・楽天": [
        '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)',
        '🏭 在庫・確保数＆発注検討アラート',
        PROCUREMENT_VIEW_NAME,
        '🛒 アマゾン日別注文数＆利益計算出力',
        '📦 Amazon注文・FBA出荷実績（SP-API）',
        '📢 Amazon広告ROAS・損益分岐分析',
        '🔍 Amazon売れ筋リサーチ',
        '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)',
    ],
    "🧮 見積・価格改定": [
        '🧮 簡易見積＆利益シミュレーター',
        '🏷️ ランク価格マスタ一覧',
    ],
    "💡 企画・個別会議シート": [
        '💡 商品提案・進捗管理',
        '📊 営業会議用：上位社 売上比較シート',
        '📑 営業会議用：上位客先別売上実績',
    ],
    "📖 ヘルプ・マニュアル": [
        MANUAL_VIEW_NAME,
    ],
}
VIEW_MODES = [m for modes in VIEW_CATEGORIES.values() for m in modes]

# PC上部クイックバー ＆ サイドバー最上段「⭐ まずここ（よく使う5画面）」
PC_QUICK_NAV_ITEMS = [
    ("💬 在庫・売上チャット", AI_ASSISTANT_VIEW_NAME),
    ("🧮 見積・価格CSV", '🧮 簡易見積＆利益シミュレーター'),
    ("📦 商品別の売れ数", '📦 商品別売上ランキング'),
    ("🏢 得意先別ランキング", '🏢 得意先別ランキング'),
    ("📋 発注検討・在庫", PROCUREMENT_VIEW_NAME),
]

# サイドバー「📂 その他の画面」（カテゴリ別折りたたみ・現在画面のグループのみ自動展開）
SIDEBAR_OTHER_GROUPS = [
    (
        "📊 売上・担当者を詳しく見る",
        [
            ("👤 担当者別 売上＆目標達成分析", '👤 担当者別 売上＆目標達成分析'),
            ("✨ 新商品売上分析（直近1年）", '✨ 新商品売上分析（直近1年）'),
            ("📈 商品別 前年実績比較", '📈 商品別 前年実績比較'),
            ("📊 得意先別 前年実績比較", '📊 得意先別 前年実績比較'),
        ],
    ),
    (
        "⚡ 受注速報・在庫・価格",
        [
            ("⚡ 楽楽B2B リアルタイム受注速報", '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)'),
            ("🏭 在庫・確保数アラート", '🏭 在庫・確保数＆発注検討アラート'),
            ("🏷️ ランク価格マスタ一覧", '🏷️ ランク価格マスタ一覧'),
        ],
    ),
    (
        "🏛️ 営業会議・商品提案",
        [
            ("🏛️ 営業会議ダッシュボード（統合版）", '🏛️ 営業会議ダッシュボード（統合版）'),
            ("📊 上位社 売上比較シート", '📊 営業会議用：上位社 売上比較シート'),
            ("📑 上位客先別売上実績", '📑 営業会議用：上位客先別売上実績'),
            ("💡 商品提案・進捗管理", '💡 商品提案・進捗管理'),
        ],
    ),
    (
        "🛒 Amazon・楽天分析",
        [
            ("🛒 Amazon日別注文・利益計算", '🛒 アマゾン日別注文数＆利益計算出力'),
            ("📦 Amazon注文・FBA出荷実績", '📦 Amazon注文・FBA出荷実績（SP-API）'),
            ("📢 Amazon広告ROAS分析", '📢 Amazon広告ROAS・損益分岐分析'),
            ("🔍 Amazon売れ筋リサーチ", '🔍 Amazon売れ筋リサーチ'),
            ("🛍️ 楽天：商品分析", '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)'),
        ],
    ),
]

_qp_view_raw = st.query_params.get("view", "")
_qp_view = _qp_view_raw[0] if isinstance(_qp_view_raw, list) else str(_qp_view_raw)
if (
    _qp_view.strip().lower() in ("stock", "在庫", "在庫チャット")
    or st.session_state.pop("_mobile_init_stock_view", False)
):
    _qp_view = AI_ASSISTANT_VIEW_NAME
    if not st.session_state.get("_qp_stock_applied"):
        st.session_state["_qp_stock_applied"] = True
        st.session_state["_ai_stock_quick_mode"] = True
        st.session_state["active_view_mode"] = AI_ASSISTANT_VIEW_NAME
        try:
            st.query_params["view"] = AI_ASSISTANT_VIEW_NAME
        except Exception:
            pass
if _qp_view.strip().lower() in ("manual", "help", "マニュアル", "操作マニュアル", "ヘルプ"):
    _qp_view = MANUAL_VIEW_NAME
if _qp_view == '🚚 Amazon FBA出荷実績（SP-API）':
    _qp_view = '📦 Amazon注文・FBA出荷実績（SP-API）'
if st.session_state.get("active_view_mode") == '🚚 Amazon FBA出荷実績（SP-API）':
    st.session_state["active_view_mode"] = '📦 Amazon注文・FBA出荷実績（SP-API）'
if "active_view_mode" not in st.session_state or st.session_state["active_view_mode"] not in VIEW_MODES:
    _default_home_view = '🏛️ 営業会議ダッシュボード（統合版）' if LOCAL_MEETING_MODE else '🏢 得意先別ランキング'
    st.session_state["active_view_mode"] = _qp_view if _qp_view in VIEW_MODES else _default_home_view

# ★ Phase 2: サイドバー（⭐ よく使う5画面 ＋ 4カテゴリ折りたたみ ＋ 下段の設定）
with st.sidebar:
    if not LOCAL_MEETING_MODE:
        _sb_rc1, _sb_rc2 = st.columns([1.65, 1.0])
        with _sb_rc1:
            if IS_ADMIN_ROLE:
                st.markdown("<div style='font-size:12px; font-weight:800; color:#92400e; background:#fef3c7; border:1px solid #fde68a; border-radius:6px; padding:5px 8px;'>🔑 管理人（自動同期ON）</div>", unsafe_allow_html=True)
            else:
                st.markdown("<div style='font-size:12px; font-weight:800; color:#065f46; background:#ecfdf5; border:1px solid #a7f3d0; border-radius:6px; padding:5px 8px;'>👤 スタッフ（手動同期）</div>", unsafe_allow_html=True)
        with _sb_rc2:
            if st.button("🚪 ログアウト", key="sb_logout_btn", use_container_width=True):
                st.session_state.pop("auth_role", None)
                st.session_state.pop("_auth_exp_ts", None)
                st.session_state.pop("_auth_session_tok", None)
                st.session_state["_logged_out_explicitly"] = True
                st.session_state["_pending_clear_auth_cookie"] = True
                st.rerun()

    _cur_active_view = st.session_state["active_view_mode"]
    st.markdown("<div class='sb-quick-title'>⭐ まずここ（よく使う5画面）</div>", unsafe_allow_html=True)
    for _q_idx, (_q_lbl, _q_mode) in enumerate(PC_QUICK_NAV_ITEMS):
        _is_cur = (_q_mode == _cur_active_view)
        if st.button(
            _q_lbl,
            key=f"sb_quick_nav_btn_{_q_idx}",
            type="primary" if _is_cur else "secondary",
            use_container_width=True,
        ):
            if not _is_cur:
                st.session_state["active_view_mode"] = _q_mode
                st.session_state["main_view_mode_sel"] = _q_mode
                try:
                    st.query_params["view"] = _q_mode
                except Exception:
                    pass
                st.rerun()

    st.markdown("<div class='sb-cat-title'>📂 その他の画面（押すと展開）</div>", unsafe_allow_html=True)
    for _g_idx, (_g_title, _g_items) in enumerate(SIDEBAR_OTHER_GROUPS):
        _g_has_cur = any(_m == _cur_active_view for _, _m in _g_items)
        with st.expander(_g_title, expanded=_g_has_cur):
            for _m_idx, (_m_lbl, _m_mode) in enumerate(_g_items):
                _is_cur = (_m_mode == _cur_active_view)
                if st.button(
                    _m_lbl,
                    key=f"sb_nav_btn_{_g_idx}_{_m_idx}",
                    type="primary" if _is_cur else "secondary",
                    use_container_width=True,
                ):
                    if not _is_cur:
                        st.session_state["active_view_mode"] = _m_mode
                        st.session_state["main_view_mode_sel"] = _m_mode
                        try:
                            st.query_params["view"] = _m_mode
                        except Exception:
                            pass
                        st.rerun()

    st.markdown("---")
    _is_manual_cur = (_cur_active_view == MANUAL_VIEW_NAME)
    if st.button(
        "📖 使い方・操作マニュアル",
        key="sb_nav_manual_btn",
        type="primary" if _is_manual_cur else "secondary",
        use_container_width=True,
    ):
        if not _is_manual_cur:
            st.session_state["active_view_mode"] = MANUAL_VIEW_NAME
            st.session_state["main_view_mode_sel"] = MANUAL_VIEW_NAME
            try:
                st.query_params["view"] = MANUAL_VIEW_NAME
            except Exception:
                pass
            st.rerun()

    _bm_opts = ["（指定なし）"] + _valid_staff_names
    if st.session_state.get("_bookmark_staff_sel") not in _bm_opts:
        st.session_state["_bookmark_staff_sel"] = "（指定なし）"
    _has_bm_pre = st.session_state.get("_bookmark_staff_sel", "（指定なし）") != "（指定なし）"
    with st.expander("⚙️ 自分用設定（マイ担当者・自動収納）", expanded=_has_bm_pre):
        _sel_bm_staff = st.selectbox(
            "👤 マイ担当者（URLブックマーク）",
            _bm_opts,
            key="_bookmark_staff_sel",
            help="担当者を選ぶとURLに ?staff=担当者名 が自動付与され、各画面の担当者が初期選択されます。そのままブックマークすれば毎回ワンクリックで自分専用画面が開きます。"
        )
        active_bookmark_staff = "" if _sel_bm_staff == "（指定なし）" else _sel_bm_staff

        try:
            _cur_qp_st = st.query_params.get("staff", "")
            _cur_qp_st = _cur_qp_st[0] if isinstance(_cur_qp_st, list) else str(_cur_qp_st or "")
            if active_bookmark_staff:
                if _cur_qp_st != active_bookmark_staff:
                    st.query_params["staff"] = active_bookmark_staff
            elif "staff" in st.query_params:
                del st.query_params["staff"]
        except Exception:
            pass

        if active_bookmark_staff:
            st.caption(f"🔖 **?staff={active_bookmark_staff}** 適用中（このままブックマークOK）")
        else:
            st.caption("💡 担当者を選ぶと専用URLでブックマークできます")

        # マイ担当者が変更された（または初回URL指定時）に各画面の担当者フィルタへ一括反映
        if st.session_state.get("_last_applied_bookmark_staff") != active_bookmark_staff:
            st.session_state["_last_applied_bookmark_staff"] = active_bookmark_staff
            if active_bookmark_staff:
                st.session_state["est_staff_selector_box_v3"] = active_bookmark_staff
                st.session_state["prop_current_operator"] = active_bookmark_staff
                st.session_state["analysis_staff_sel_v2"] = active_bookmark_staff
                st.session_state["meeting_staff_sel_v3"] = active_bookmark_staff
                st.session_state["topcust_staff_sel_v3"] = active_bookmark_staff
                st.session_state["b2b_drill_staff"] = active_bookmark_staff
            else:
                st.session_state["analysis_staff_sel_v2"] = "（すべて）"
                st.session_state["meeting_staff_sel_v3"] = "（すべて）"
                st.session_state["topcust_staff_sel_v3"] = "（すべて）"
                st.session_state["b2b_drill_staff"] = "（すべて）"

        _sb_auto_close_on = st.toggle(
            "⏱️ 30秒でサイドバーを自動収納",
            value=True,
            key="sb_auto_close_10s_toggle",
            help="サイドバー上で操作がない状態が30秒続くと自然に閉じます（上部の「☰ 全メニューを開く」からいつでも再表示できます）。"
        )
        st.caption(f"📘 マニュアル {build_manual_version_badge_text()}")

    with st.expander("💬 1行要望・不具合メモ", expanded=False):
        with st.form("sb_user_feedback_form", clear_on_submit=True):
            _fb_txt_in = st.text_input(
                "要望・気付き（1行）",
                placeholder="例：〇〇で検索しても出なかった / △△が欲しい",
                label_visibility="collapsed",
                key="sb_feedback_text_input",
            )
            _fb_sub = st.form_submit_button("📨 管理人へメモ送信", use_container_width=True)
        if _fb_sub and _fb_txt_in and _fb_txt_in.strip():
            _ok_fb = _append_user_feedback_safe(
                _fb_txt_in.strip(),
                staff=active_bookmark_staff or ("管理人" if IS_ADMIN_ROLE else "スタッフ"),
                view_name=st.session_state.get("active_view_mode", ""),
                is_mobile=bool(st.session_state.get("mobile_opt_toggle", False)),
            )
            if _ok_fb:
                st.success("✅ 送信しました！ありがとうございます。")
            else:
                st.warning("送信に失敗しました。時間をおいて再度お試しください。")

# ★ iPhone 12 mini（幅375px）向け アプリ風スマホUI（?mobile=1 または スマホ最適化ON時のみ表示・PC表示は完全不変）
if is_mobile_view and (not _is_mtg_proj_clean):
    st.markdown(
        """
        <style>
        /* iPhone 12 mini (375px) 向け：余白圧縮・ノッチ/ホームバー配慮・自動ズーム防止・横並びアプリナビ固定 */
        .block-container {
            padding-top: max(0.45rem, env(safe-area-inset-top)) !important;
            padding-left: 0.65rem !important;
            padding-right: 0.65rem !important;
            padding-bottom: calc(2.0rem + env(safe-area-inset-bottom)) !important;
        }
        input, textarea, select,
        [data-baseweb="input"] input,
        [data-baseweb="textarea"] textarea,
        [data-baseweb="select"] input,
        [data-baseweb="select"] div[role="combobox"] {
            font-size: 16px !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker) {
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            gap: 6px !important;
            align-items: center !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker) [data-testid="stVerticalBlock"],
        div[data-testid="stHorizontalBlock"]:has(.mob-ratio-row-marker) [data-testid="stVerticalBlock"],
        div[data-testid="stHorizontalBlock"]:has(.mob-util-row-marker) [data-testid="stVerticalBlock"] {
            gap: 0 !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker) div.stButton,
        div[data-testid="stHorizontalBlock"]:has(.mob-ratio-row-marker) div.stButton,
        div[data-testid="stHorizontalBlock"]:has(.mob-util-row-marker) div.stButton {
            margin: 0 !important;
            padding: 0 !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker) > div[data-testid="column"],
        div[data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker) > div[data-testid="stColumn"] {
            flex: 1 1 0 !important;
            min-width: 0 !important;
            width: auto !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-keep-row-marker) button {
            padding: 0 0.35rem !important;
            height: 42px !important;
            min-height: 42px !important;
            margin: 0 !important;
            font-size: 13.5px !important;
            font-weight: 800 !important;
            white-space: nowrap !important;
            box-sizing: border-box !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-ratio-row-marker) {
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            gap: 5px !important;
            align-items: center !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-ratio-row-marker) > div[data-testid="column"],
        div[data-testid="stHorizontalBlock"]:has(.mob-ratio-row-marker) > div[data-testid="stColumn"] {
            min-width: 0 !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-ratio-row-marker) button {
            padding: 0 0.45rem !important;
            height: 42px !important;
            min-height: 42px !important;
            margin: 0 !important;
            font-size: 13.5px !important;
            font-weight: 800 !important;
            white-space: nowrap !important;
            box-sizing: border-box !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-util-row-marker) {
            flex-direction: row !important;
            flex-wrap: nowrap !important;
            gap: 6px !important;
            align-items: center !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-util-row-marker) > div[data-testid="column"],
        div[data-testid="stHorizontalBlock"]:has(.mob-util-row-marker) > div[data-testid="stColumn"] {
            flex: 1 1 0 !important;
            min-width: 0 !important;
            width: auto !important;
        }
        div[data-testid="stHorizontalBlock"]:has(.mob-util-row-marker) button {
            padding: 0 0.35rem !important;
            height: 36px !important;
            min-height: 36px !important;
            margin: 0 !important;
            font-size: 12.5px !important;
            font-weight: 700 !important;
            white-space: nowrap !important;
            box-sizing: border-box !important;
        }
        .mob-app-meta-strip {
            display: flex;
            justify-content: space-between;
            align-items: center;
            background: linear-gradient(90deg, #0f172a, #1e3a8a);
            color: #ffffff;
            border-radius: 10px;
            padding: 7px 11px;
            margin-bottom: 6px;
            font-size: 12px;
            font-weight: 700;
        }
        /* iOS Safari で selectbox プルダウンが上方向にスクロールできなくなる現象を防止 */
        div[data-baseweb="popover"] ul[role="listbox"] {
            max-height: 44vh !important;
            overflow-y: auto !important;
            -webkit-overflow-scrolling: touch !important;
            overscroll-behavior: contain !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )
    _cur_vm_mob = st.session_state.get("active_view_mode", AI_ASSISTANT_VIEW_NAME)
    _mob_safe_supported = is_client_safe_supported_view(_cur_vm_mob)
    _mob_safe_on = bool(st.session_state.get("client_safe_mode", False)) and _mob_safe_supported
    _mob_staff_badge = f" 👤{_cur_bm_staff_preview}" if _cur_bm_staff_preview else ""
    if _mob_safe_on:
        st.markdown(
            f"<div class='mob-app-meta-strip' style='background:linear-gradient(90deg, #065f46, #15803d);'>"
            f"<span>🕶️ 商談モードON（社外秘非表示）{_mob_staff_badge}</span>"
            f"<span style='font-size:11px; color:#bbf7d0;'>更新: {_max_dt_str}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            f"<div class='mob-app-meta-strip'>"
            f"<span>📦 営業アプリモード{_mob_staff_badge}</span>"
            f"<span style='font-size:11px; color:#bae6fd;'>更新: {_max_dt_str}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    _is_mob_chat = (_cur_vm_mob == AI_ASSISTANT_VIEW_NAME)
    _is_mob_sales = _cur_vm_mob in (
        '👤 担当者別 売上＆目標達成分析',
        '🏢 得意先別ランキング',
        '📦 商品別売上ランキング',
        '🏛️ 営業会議ダッシュボード（統合版）',
    )
    _is_mob_proc = _cur_vm_mob in (PROCUREMENT_VIEW_NAME, '🏭 在庫・確保数＆発注検討アラート')
    _mn1, _mn2, _mn3 = st.columns(3)
    with _mn1:
        st.markdown("<span class='mob-keep-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
        if st.button(
            "💬 チャット",
            key="mob_top_nav_chat",
            type="primary" if _is_mob_chat else "secondary",
            use_container_width=True,
        ):
            st.session_state["_ai_stock_quick_mode"] = True
            st.session_state["active_view_mode"] = AI_ASSISTANT_VIEW_NAME
            st.session_state["mobile_view_mode_sel"] = AI_ASSISTANT_VIEW_NAME
            st.session_state["_last_synced_mob_view"] = AI_ASSISTANT_VIEW_NAME
            try:
                st.query_params["view"] = AI_ASSISTANT_VIEW_NAME
            except Exception:
                pass
            st.rerun()
    with _mn2:
        if st.button(
            "📊 売上",
            key="mob_top_nav_sales",
            type="primary" if _is_mob_sales else "secondary",
            use_container_width=True,
        ):
            st.session_state["active_view_mode"] = '📦 商品別売上ランキング'
            st.session_state["mobile_view_mode_sel"] = '📦 商品別売上ランキング'
            st.session_state["_last_synced_mob_view"] = '📦 商品別売上ランキング'
            st.session_state["prod_rank_agg_mode_radio"] = "📦 商品コード別（全取引先合算）"
            st.session_state["prod_rank_sort_radio"] = "数量"
            try:
                st.query_params["view"] = '📦 商品別売上ランキング'
            except Exception:
                pass
            st.rerun()
    with _mn3:
        if st.button(
            "📋 発注",
            key="mob_top_nav_proc",
            type="primary" if _is_mob_proc else "secondary",
            use_container_width=True,
        ):
            st.session_state["active_view_mode"] = PROCUREMENT_VIEW_NAME
            st.session_state["mobile_view_mode_sel"] = PROCUREMENT_VIEW_NAME
            st.session_state["_last_synced_mob_view"] = PROCUREMENT_VIEW_NAME
            try:
                st.query_params["view"] = PROCUREMENT_VIEW_NAME
            except Exception:
                pass
            st.rerun()

    if _mob_safe_supported:
        _mu1, _mu2, _mu3 = st.columns(3)
    else:
        _mu1, _mu3 = st.columns(2)
        _mu2 = None
    with _mu1:
        st.markdown("<span class='mob-keep-row-marker mob-util-row-marker' style='display:none;'></span>", unsafe_allow_html=True)
        if st.button("🔄 更新", key="mob_top_sync_btn", use_container_width=True):
            if LOCAL_MEETING_MODE:
                clear_all_app_caches()
            else:
                with st.spinner("最新データを同期中..."):
                    sync_all_from_gdrive(force=False, ignore_interval=True)
                    st.session_state["_just_gdrive_sync_msg"] = st.session_state.get("_gdrive_diag", "")
            st.rerun()
    if _mu2 is not None:
        with _mu2:
            if st.button(
                "🕶️ 商談:ON" if _mob_safe_on else "🕶️ 商談OFF",
                key="mob_top_client_safe_btn",
                type="primary" if _mob_safe_on else "secondary",
                use_container_width=True,
                help="原価・粗利・他社名（確保内訳）を一括非表示にします",
            ):
                st.session_state["client_safe_mode"] = not bool(st.session_state.get("client_safe_mode", False))
                st.rerun()
    with _mu3:
        if st.button("🖥️ PC表示", key="mob_top_exit_btn", use_container_width=True):
            st.session_state["mobile_opt_toggle"] = False
            st.session_state["_mobile_mode_locked"] = False
            st.session_state["_ai_stock_quick_mode"] = False
            try:
                if "mobile" in st.query_params:
                    del st.query_params["mobile"]
            except Exception:
                pass
            st.rerun()

# PC向け常設トップクイックナビバー（サイドバーを閉じても定番5画面へ1クリック＋左端の青い「☰ 全メニュー」で即展開）
if (not is_mobile_view) and (not _is_mtg_proj_clean):
    _cur_vm_pc = st.session_state.get("active_view_mode", "")
    _qn_cols = st.columns([1.28, 1.28, 1.12, 1.18, 1.24, 1.15])
    with _qn_cols[0]:
        st.markdown(
            "<div id='asahi-pc-menu-toggle-slot' class='pc-quick-nav-marker' style='margin:0; padding:0; line-height:1;'></div>",
            unsafe_allow_html=True,
        )
    for _qi, (_q_lbl, _q_mode) in enumerate(PC_QUICK_NAV_ITEMS):
        with _qn_cols[_qi + 1]:
            _is_q_cur = (_cur_vm_pc == _q_mode)
            if st.button(
                _q_lbl,
                key=f"pc_top_quick_btn_{_qi}",
                type="primary" if _is_q_cur else "secondary",
                use_container_width=True,
            ):
                if not _is_q_cur:
                    st.session_state["active_view_mode"] = _q_mode
                    st.session_state["main_view_mode_sel"] = _q_mode
                    try:
                        st.query_params["view"] = _q_mode
                    except Exception:
                        pass
                    st.rerun()

# サイドバー30秒自動収納コントローラ ＆ PC「☰ 全メニューを開く」ボタン連携（操作中・ホバー移動中はカウントリセット）
components.html(f"""<script>
(function() {{
  try {{
    var pWin = window.parent;
    var pDoc = pWin.document;
    var ENABLED = {"true" if _sb_auto_close_on else "false"};
    var DELAY_MS = 30000;

    if (!pWin.__asahiSbAutoClose) {{
      pWin.__asahiSbAutoClose = {{
        enabled: ENABLED,
        lastActive: Date.now(),
        wasExpanded: false,
        boundSidebar: null,
        timerId: null
      }};
    }}
    var state = pWin.__asahiSbAutoClose;
    state.enabled = ENABLED;
    state.lastActive = Date.now();

    function findSidebar() {{
      return pDoc.querySelector('section[data-testid="stSidebar"]');
    }}

    function isExpanded(sb) {{
      if (!sb) return false;
      var attr = sb.getAttribute('aria-expanded');
      if (attr === 'false') return false;
      var rect = sb.getBoundingClientRect();
      return rect && rect.width > 80;
    }}

    function findCollapseBtn(sb) {{
      if (!sb) return null;
      var sels = [
        '[data-testid="stSidebarCollapseButton"] button',
        'button[data-testid="stSidebarCollapseButton"]',
        '[data-testid="stSidebarHeader"] button',
        'button[aria-label*="Collapse"]',
        'button[aria-label*="Close"]',
        'button[title*="Collapse"]',
        'button[kind="header"]',
        'button[kind="headerNoPadding"]'
      ];
      for (var i = 0; i < sels.length; i++) {{
        var btn = sb.querySelector(sels[i]);
        if (btn && btn.offsetParent !== null) return btn;
      }}
      var docBtn = pDoc.querySelector('[data-testid="stSidebarCollapseButton"] button, button[data-testid="stSidebarCollapseButton"]');
      if (docBtn && docBtn.offsetParent !== null) return docBtn;
      return null;
    }}

    function findExpandBtn() {{
      var sels = [
        'button[data-testid="stExpandSidebarButton"]',
        '[data-testid="stExpandSidebarButton"] button',
        '[data-testid="stSidebarCollapsedControl"] button',
        '[data-testid="collapsedControl"] button',
        'button[aria-label*="Expand"]',
        'button[aria-label*="Open sidebar"]',
        'button[title*="Expand"]'
      ];
      for (var i = 0; i < sels.length; i++) {{
        var btn = pDoc.querySelector(sels[i]);
        if (btn && btn.offsetParent !== null) return btn;
      }}
      return null;
    }}

    function syncMenuSlotButton(expNow) {{
      var slot = pDoc.getElementById('asahi-pc-menu-toggle-slot');
      if (!slot) return;
      // サイドバーが開いている時は上部クイックバー（サイドバーと重複）を隠して縦幅を節約し、閉じたら即表示する
      var qnRow = slot.closest ? slot.closest('div[data-testid="stHorizontalBlock"]') : null;
      if (qnRow) {{
        qnRow.classList.toggle('asahi-qn-hidden', !!expNow);
      }}
      var btn = slot.querySelector('button.asahi-pc-menu-btn');
      if (!btn) {{
        btn = pDoc.createElement('button');
        btn.type = 'button';
        btn.className = 'asahi-pc-menu-btn';
        btn.addEventListener('click', function() {{
          var sbNow = findSidebar();
          if (isExpanded(sbNow)) {{
            var cBtn = findCollapseBtn(sbNow);
            if (cBtn) {{
              state.wasExpanded = false;
              cBtn.click();
              setTimeout(function() {{ syncMenuSlotButton(false); }}, 80);
            }}
          }} else {{
            var eBtn = findExpandBtn();
            if (eBtn) {{
              state.lastActive = Date.now();
              state.wasExpanded = true;
              eBtn.click();
              setTimeout(function() {{ syncMenuSlotButton(true); }}, 80);
            }}
          }}
        }});
        slot.innerHTML = '';
        slot.appendChild(btn);
      }}
      if (expNow) {{
        btn.textContent = '✕ メニューを閉じる';
        btn.classList.remove('is-closed');
        btn.classList.add('is-open');
        btn.title = '左のサイドバーを閉じます';
      }} else {{
        btn.textContent = '☰ 全メニューを開く';
        btn.classList.remove('is-open');
        btn.classList.add('is-closed');
        btn.title = '左のサイドバーを開いて全画面・設定を表示します';
      }}
    }}

    function bindEvents(sb) {{
      if (!sb || state.boundSidebar === sb) return;
      state.boundSidebar = sb;
      var touchFn = function() {{ state.lastActive = Date.now(); }};
      ['mousemove', 'mousedown', 'click', 'keydown', 'wheel', 'touchstart'].forEach(function(ev) {{
        sb.addEventListener(ev, touchFn, {{ passive: true }});
      }});
    }}

    syncMenuSlotButton(isExpanded(findSidebar()));

    // 単一選択プルダウン（Streamlit 1.65 stSelectbox ＆ 旧BaseWeb両対応）で Backspace / Delete により空にした瞬間・空のまま押した瞬間に選択解除する
    if (!pWin.__asahiSelectBackspaceV2) {{
      pWin.__asahiSelectBackspaceV2 = true;
      var findSelectClearBtn = function(selWrap) {{
        if (!selWrap) return null;
        var btn = selWrap.querySelector(
          'button[aria-label="Clear value"], button[aria-label*="Clear" i], [role="button"][aria-label*="Clear" i], svg[title*="Clear" i], svg[aria-label*="Clear" i]'
        );
        if (btn) return btn;
        var svgs = Array.prototype.slice.call(selWrap.querySelectorAll('svg'));
        if (svgs.length >= 2) {{
          for (var si = 0; si < svgs.length; si++) {{
            var sTitle = (svgs[si].getAttribute('title') || svgs[si].getAttribute('aria-label') || '').toLowerCase();
            if (sTitle.indexOf('open') === -1 && sTitle.indexOf('chevron') === -1) {{
              return (svgs[si].closest && svgs[si].closest('button, [role="button"]')) || svgs[si];
            }}
          }}
        }}
        return null;
      }};
      var triggerSelectClear = function(clearEl) {{
        if (!clearEl) return;
        try {{
          if (typeof pWin.PointerEvent === 'function') {{
            clearEl.dispatchEvent(new pWin.PointerEvent('pointerdown', {{ bubbles: true, cancelable: true, pointerId: 1, isPrimary: true, button: 0, buttons: 1 }}));
            clearEl.dispatchEvent(new pWin.PointerEvent('pointerup', {{ bubbles: true, cancelable: true, pointerId: 1, isPrimary: true, button: 0, buttons: 0 }}));
          }}
        }} catch (pe) {{}}
        clearEl.dispatchEvent(new MouseEvent('mousedown', {{ bubbles: true, cancelable: true, button: 0 }}));
        clearEl.dispatchEvent(new MouseEvent('mouseup', {{ bubbles: true, cancelable: true, button: 0 }}));
        if (typeof clearEl.click === 'function') {{
          clearEl.click();
        }} else {{
          clearEl.dispatchEvent(new MouseEvent('click', {{ bubbles: true, cancelable: true, button: 0 }}));
        }}
      }};
      pDoc.addEventListener('keydown', function(e) {{
        if (e.key !== 'Backspace' && e.key !== 'Delete') return;
        var t = e.target;
        if (!t || !t.closest) return;
        var selWrap = t.closest('[data-testid="stSelectbox"], [data-baseweb="select"]');
        if (!selWrap) return;
        if (selWrap.querySelector('[data-baseweb="tag"]') || selWrap.closest('[data-testid="stMultiSelect"]')) return;
        var clearEl = findSelectClearBtn(selWrap);
        if (!clearEl) return;
        var curVal = (t.tagName === 'INPUT') ? String(t.value || '') : '';
        if (curVal.length === 0) {{
          e.preventDefault();
          e.stopPropagation();
          triggerSelectClear(clearEl);
          return;
        }}
        // 最後の1文字削除や全選択(Ctrl+A)+Backspace で直後に空になるケースを検知して即クリア
        var selStart = (typeof t.selectionStart === 'number') ? t.selectionStart : -1;
        var selEnd = (typeof t.selectionEnd === 'number') ? t.selectionEnd : -1;
        var willBeEmpty = (
          (selStart === 0 && selEnd >= curVal.length) ||
          (curVal.length === 1 && (
            (e.key === 'Backspace' && selStart >= 1) ||
            (e.key === 'Delete' && selStart === 0)
          ))
        );
        if (willBeEmpty) {{
          setTimeout(function() {{
            if (String(t.value || '').length === 0) {{
              var cNow = findSelectClearBtn(selWrap);
              if (cNow) triggerSelectClear(cNow);
            }}
          }}, 0);
        }}
      }}, true);
    }}

    if (state.timerId) {{
      pWin.clearInterval(state.timerId);
    }}
    state.timerId = pWin.setInterval(function() {{
      var sb = findSidebar();
      var expNow = isExpanded(sb);
      syncMenuSlotButton(expNow);
      if (!sb) return;
      bindEvents(sb);
      if (expNow && !state.wasExpanded) {{
        state.lastActive = Date.now();
      }}
      state.wasExpanded = expNow;
      if (!state.enabled || !expNow) return;
      if (Date.now() - state.lastActive >= DELAY_MS) {{
        var btn = findCollapseBtn(sb);
        if (btn) {{
          state.wasExpanded = false;
          btn.click();
          setTimeout(function() {{ syncMenuSlotButton(false); }}, 80);
        }}
      }}
    }}, 500);
  }} catch (e) {{}}
}})();
</script>""", height=0, width=0)

view_type = st.session_state["active_view_mode"]
_active_cat_name = next((c for c, ms in VIEW_CATEGORIES.items() if view_type in ms), "📊 売上分析")

# ★ Phase 3: 選択中の表示モードに必要なマスタだけをオンデマンド読込（不要マスタはメモリ消費ゼロ）
if view_type == '🧮 簡易見積＆利益シミュレーター':
    ensure_cost_master()
    ensure_member_price_master()
    ensure_lotmember_and_group_masters()
    ensure_jan_master()
    ensure_customer_master()
    ensure_hanko()
    ensure_raw_prod_title_map()
    ensure_inventory_masters()
elif view_type == '🏷️ ランク価格マスタ一覧':
    ensure_cost_master()
    ensure_member_price_master()
    ensure_jan_master()
elif view_type == '🏭 在庫・確保数＆発注検討アラート':
    ensure_inventory_masters()
    ensure_jan_master()
elif view_type == '🛒 アマゾン日別注文数＆利益計算出力':
    ensure_cost_master()
    ensure_jan_master()
elif view_type == '📦 Amazon注文・FBA出荷実績（SP-API）':
    ensure_cost_master()
    ensure_jan_master()
elif view_type == '👤 担当者別 売上＆目標達成分析':
    ensure_target_master()
elif view_type == '📊 営業会議用：上位社 売上比較シート':
    ensure_customer_master()
elif view_type == '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)':
    ensure_cost_master()
    ensure_inventory_masters()
elif view_type == '📢 Amazon広告ROAS・損益分岐分析':
    ensure_cost_master()
    ensure_member_price_master()
    ensure_jan_master()
elif view_type == '🏛️ 営業会議ダッシュボード（統合版）':
    ensure_target_master()
elif view_type == PROCUREMENT_VIEW_NAME:
    ensure_cost_master()  # 発注検討表: 原価マスタのみ遅延読込（在庫・確保は発注検討表側で必要分のみ読む）
elif view_type == AI_ASSISTANT_VIEW_NAME:
    ensure_cost_master()
    ensure_member_price_master()
    ensure_lotmember_and_group_masters()
    ensure_jan_master()
    ensure_customer_master()
    ensure_target_master()
    ensure_inventory_masters()

try:
    if _qp_view != view_type:
        st.query_params["view"] = view_type
except Exception:
    pass

# Phase 1 軽量ログ：スタッフ画面アクセス集計（管理人除外・セッション内の画面切替時のみカウント）
_record_staff_page_view_if_changed(view_type, is_mobile=is_mobile_view)

# Phase 1 商談モード（チャット・売上・発注の3画面限定で有効化）
_active_client_safe_mode = bool(st.session_state.get("client_safe_mode", False)) and is_client_safe_supported_view(view_type)
if _active_client_safe_mode and (not is_mobile_view) and (not _is_mtg_proj_clean):
    st.markdown(
        "<div class='client-safe-banner'>"
        "<span>🕶️ 商談モードON — 原価・粗利・他社名（在庫確保内訳等）を自動非表示にしています</span>"
        "<span style='font-size:11.5px; color:#bbf7d0;'>右上の「🕶️ 商談モード」でいつでも解除できます</span>"
        "</div>",
        unsafe_allow_html=True,
    )

_MOB_TOP_PRIMARY_VIEWS = frozenset({
    AI_ASSISTANT_VIEW_NAME,
    '📦 商品別売上ランキング',
    PROCUREMENT_VIEW_NAME,
})


def _render_mobile_other_views_footer(cur_view_name):
    """スマホ最下部の『その他の画面』切替パネル（上部3ボタンと重複する3画面は除外し、ファーストビューの重複をゼロ化）"""
    if not is_mobile_view or _is_mtg_proj_clean:
        return
    if st.session_state.get("_last_synced_mob_view") != cur_view_name:
        st.session_state["mobile_view_mode_sel"] = cur_view_name
        st.session_state["_last_synced_mob_view"] = cur_view_name
    other_modes = [m for m in VIEW_MODES if m not in _MOB_TOP_PRIMARY_VIEWS]
    st.markdown("---")
    with st.expander(f"📂 その他の画面へ切替（現在：{cur_view_name}）", expanded=False):
        for _mv_idx, _mv_name in enumerate(other_modes):
            if st.button(
                _mv_name,
                key=f"mob_view_switch_btn_{_mv_idx}",
                type="primary" if _mv_name == cur_view_name else "secondary",
                use_container_width=True,
            ):
                st.session_state["active_view_mode"] = _mv_name
                st.session_state["mobile_view_mode_sel"] = _mv_name
                st.session_state["_last_synced_mob_view"] = _mv_name
                try:
                    st.query_params["view"] = _mv_name
                except Exception:
                    pass
                st.rerun()


if view_type == '🏛️ 営業会議ダッシュボード（統合版）':
    quick_choice = '当月'
else:
    col_top1, col_top2 = st.columns([1.6, 2])
    with col_top1:
        if not is_mobile_view:
            st.markdown(
                f"<div class='active-mode-banner'>{_active_cat_name} &nbsp;›&nbsp; {view_type}</div>",
                unsafe_allow_html=True
            )

    with col_top2:
        if view_type == '🧮 簡易見積＆利益シミュレーター':
            st.write("")
            cost_status = f"原価: **{len(cost_master_dict):,} 件**" if cost_master_dict else "⚠️ 原価未検出(0件)"
            jan_status = f"JAN: **{len(jan_master_dict):,} 件**" if jan_master_dict else "⚠️ JAN未検出"
            hanko_status = "角印: **読込完了**" if hanko_bytes else "⚠️ 印鑑未検出"
            grp_status = f"グループ管理: **{len(member_group_master_dict):,} 件**" if member_group_master_dict else "⚠️ グループ未検出"
            try:
                _b2b_up_fast, _b2b_mt_fast = _read_b2b_cache_updated_at_fast()
                inv_fresh_status = format_inventory_freshness_badge(
                    _get_inv_files_meta_for_freshness(),
                    {"updated_at": _b2b_up_fast or _b2b_mt_fast},
                )
            except Exception:
                inv_fresh_status = "在庫更新: 未取得"
            st.info(f"📁 {cost_status} | {grp_status} | {jan_status} | {hanko_status} | 🕒 {inv_fresh_status}")
            _ord_data_chk, _ord_mp_chk, _ = _get_order_r_master_zero_copy()
            _ord_diag = _get_order_r_diag_state()
            _ord_err_chk = str(_ord_diag.get("err") or globals().get("_LAST_ORDER_R_ERR", "") or "").strip()
            _ord_jan_ok = bool(isinstance(_ord_data_chk, dict) and len(_ord_data_chk.get("jan_dict") or {}) >= 1000)
            if (not _ord_jan_ok) or _ord_err_chk:
                _diag_parts = []
                if _ord_mp_chk:
                    _sz_mb = (os.path.getsize(_ord_mp_chk) / (1024 * 1024)) if os.path.exists(_ord_mp_chk) else 0.0
                    _diag_parts.append(f"検出ファイル:`{os.path.basename(_ord_mp_chk)}` ({_sz_mb:.1f}MB)")
                else:
                    _diag_parts.append("検出ファイル:`未検出`")
                if _ord_diag.get("sheets"):
                    _diag_parts.append(f"シート:{len(_ord_diag['sheets'])}件")
                if _ord_err_chk:
                    _diag_parts.append(f"詳細:`{_ord_err_chk}`")
                st.warning(
                    "⚠️ **`order_r（マスター）.xlsx` が正常読込できていないため、同梱の旧個別Excel（`select`シートJAN未収録）へフォールバック中です。** "
                    + " / ".join(_diag_parts)
                )
                if st.button("🔄 order_r（マスター）.xlsx を今すぐ再取得・再読込", key="btn_force_refetch_order_r_top"):
                    _ord_diag["fetch_ts"] = 0.0
                    _ord_diag["err"] = ""
                    clear_all_app_caches()
                    _direct_fetch_order_r_from_gdrive(force=True)
                    st.rerun()
            _missing_masters_warn = []
            if not cost_master_dict:
                _missing_masters_warn.append("原価マスタ")
            if len(est_cust_options or []) <= 1:
                _missing_masters_warn.append("得意先マスタ")
            if _missing_masters_warn:
                st.warning(
                    f"⚠️ **{'・'.join(_missing_masters_warn)} が 0 件です。** "
                    "`order_r（マスター）.xlsx` が Excel で開かれてロック中か未同期の可能性があります（右上の再読込／更新をお試しください）。"
                )
            quick_choice = '当月'
        elif view_type == '🏭 在庫・確保数＆発注検討アラート':
            st.write("")
            st.info(f"📦 ロジザード登録: **{len(logi_inv_map):,} 品番** | 🔒 弥生確保: **{len(yayoi_kakuho_map):,} 品番** | 📋 発注検討表: **{len(hacchu_master_map):,} 品番**")
            quick_choice = '当月'
        elif view_type == MANUAL_VIEW_NAME:
            st.write("")
            st.info(f"📘 操作マニュアル **{MANUAL_VERSION}** ｜ 最終更新：**{MANUAL_UPDATED_AT}** ｜ URL直通：`?view=manual`")
            quick_choice = '当月'
        elif view_type in ['⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)', '📢 Amazon広告ROAS・損益分岐分析', '🔍 Amazon売れ筋リサーチ', '📦 Amazon注文・FBA出荷実績（SP-API）', '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)', AI_ASSISTANT_VIEW_NAME, PROCUREMENT_VIEW_NAME]:
            st.write("")
            quick_choice = '当月'
        else:
            if st.session_state.pop("_ana_expand_12m_req", False):
                st.session_state["period_shortcut_radio_top"] = "直近12ヶ月"
                st.session_state["date_mode_radio_analysis"] = "年月で指定"
            quick_choice = st.radio("期間ショートカット", ['当月', '前月', '当期累計', '前期累計', '昨年(1〜12月)', '直近12ヶ月', '全データ累計', '手動指定'], horizontal=True, key="period_shortcut_radio_top")

# ========================================================
# ★ 🛒 アマゾン日別注文数＆利益計算出力（セラー日次CSV ＆ 弥生ベンダー自動連動）
# ========================================================
@st.cache_data(show_spinner=False, max_entries=1)
def load_amazon_sku_and_profit_masters():
    asin_to_sku = {}
    sku_to_clean_name = {}
    sku_f, _ = find_file_multidir("*SKU*.xls*")
    if sku_f and os.path.exists(sku_f):
        try:
            sdf = pd.read_excel(sku_f)
            for _, r in sdf.iterrows():
                c_asin = str(r.get("(子) ASIN", r.iloc[1] if len(r) > 1 else "")).strip()
                p_asin = str(r.iloc[0]).strip() if len(r) > 0 else ""
                sk = str(r.get("SKU", r.iloc[2] if len(r) > 2 else "")).strip()
                nm = str(r.get("商品名", r.iloc[3] if len(r) > 3 else "")).strip()
                if sk and sk not in ["nan", "None"]:
                    if c_asin and c_asin not in ["nan", "None"]: asin_to_sku[c_asin] = (sk, nm)
                    if p_asin and p_asin not in ["nan", "None"] and p_asin not in asin_to_sku: asin_to_sku[p_asin] = (sk, nm)
                    if sk not in sku_to_clean_name and nm not in ["nan", "None", ""]: sku_to_clean_name[sk] = nm
        except Exception: pass

    seller_prof_map = {}
    vendor_prof_map = {}
    prof_f, _ = find_file_multidir("*アマゾン利益計算*.xls*")
    if prof_f and os.path.exists(prof_f):
        try:
            with pd.ExcelFile(prof_f) as xls_p:
                if "SKU" in xls_p.sheet_names and not asin_to_sku:
                    sdf2 = pd.read_excel(xls_p, sheet_name="SKU")
                    for _, r in sdf2.iterrows():
                        c_asin = str(r.get("(子) ASIN", "")).strip()
                        sk = str(r.get("SKU", "")).strip()
                        nm = str(r.get("商品名", "")).strip()
                        if sk and sk != "nan":
                            if c_asin and c_asin != "nan": asin_to_sku[c_asin] = (sk, nm)
                            if sk not in sku_to_clean_name: sku_to_clean_name[sk] = nm
                if "アマゾン出荷商品" in xls_p.sheet_names:
                    adf = pd.read_excel(xls_p, sheet_name="アマゾン出荷商品")
                    for _, r in adf.iterrows():
                        sk = str(r.get("商品", "")).strip()
                        if not sk or sk == "nan": continue
                        seller_prof_map[sk] = {
                            "unit_profit": clean_num(r.get("粗利", 0)),
                            "margin_rate": clean_num(r.get("粗利率", 0)),
                            "asahi_price": clean_num(r.get("旭電機の売値", 0)),
                            "name": str(r.get("商品名", "")).strip()
                        }
                if "ベンダー" in xls_p.sheet_names:
                    vdf = pd.read_excel(xls_p, sheet_name="ベンダー")
                    for _, r in vdf.iterrows():
                        sk = str(r.get("SKU", "")).strip()
                        if not sk or sk == "nan": continue
                        vendor_prof_map[sk] = {
                            "sell_price": clean_num(r.get("売値", 0)),
                            "cost": clean_num(r.get("原価", 0)),
                            "margin_rate": clean_num(r.get("利益率", 0)),
                            "unit_profit": clean_num(r.get("粗利", 0)),
                            "name": str(r.get("商品名", "")).strip()
                        }
        except Exception: pass

    return asin_to_sku, sku_to_clean_name, seller_prof_map, vendor_prof_map

# parse_month_day_from_csv_name 〜 画面本体は views/amazon_daily_view.py へ分離済み
if view_type == '🛒 アマゾン日別注文数＆利益計算出力':
    render_amazon_daily_view({
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "AMZ_DAILY_STORE_DIR": AMZ_DAILY_STORE_DIR,
        "AMZ_DAILY_SYNC_DIR": AMZ_DAILY_SYNC_DIR,
        "AMZ_SHIP_CACHE_DIR": AMZ_SHIP_CACHE_DIR,
        "IS_ADMIN_ROLE": IS_ADMIN_ROLE,
        "IS_STAFF_ROLE": IS_STAFF_ROLE,
        "LOCAL_MEETING_MODE": LOCAL_MEETING_MODE,
        "df": df,
        "_data_sig": _data_sig,
        "desc_valid_ym": desc_valid_ym,
        "cost_master_dict": cost_master_dict,
        "jan_title_dict": jan_title_dict,
        "load_amazon_sku_and_profit_masters": load_amazon_sku_and_profit_masters,
        "_get_code_to_name_fast": _get_code_to_name_fast,
        "_atomic_write_json": _atomic_write_json,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "_find_direct_subfolder_ids_global": _find_direct_subfolder_ids_global,
        "_list_drive_children_all_global": _list_drive_children_all_global,
        "_download_gdrive_file_atomic": _download_gdrive_file_atomic,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "_list_amazon_daily_ym_folders_from_gdrive": _list_amazon_daily_ym_folders_from_gdrive,
        "_sync_amazon_daily_month_from_gdrive": _sync_amazon_daily_month_from_gdrive,
        "render_month_calendar_picker": render_month_calendar_picker,
        "render_universal_table": render_universal_table,
    })

# ========================================================
# ★ 🏭 在庫・確保数＆発注検討アラート（views/inventory_alert_view.py へ分離済み）
# ========================================================
if view_type == '🏭 在庫・確保数＆発注検討アラート':
    render_inventory_alert_view({
        "df": df,
        "max_date": max_date,
        "jan_title_dict": jan_title_dict,
        "logi_inv_map": logi_inv_map,
        "yayoi_kakuho_map": yayoi_kakuho_map,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "hacchu_master_map": hacchu_master_map,
        "is_mobile_view": is_mobile_view,
        "client_safe_mode": _active_client_safe_mode,
        "render_universal_table": render_universal_table,
    })

# ========================================================
# ★ 📦 発注検討表（views/procurement_view.py へ分離・選択時のみ実行／全ユーザー共通）
# ========================================================
if view_type == PROCUREMENT_VIEW_NAME:
    render_procurement_view({
        "df": df,
        "cost_master_dict": cost_master_dict,
        "inv_files": get_inventory_files_info(),
        "sync_fn": sync_all_from_gdrive,
        "sync_b2b_cache_fn": _sync_b2b_cache_lightweight_if_needed,
        "is_mobile_view": is_mobile_view,
        "client_safe_mode": _active_client_safe_mode,
        "load_proc_edits_fn": load_saved_procurement_edits,
        "save_proc_edits_fn": merge_and_save_procurement_edits,
        "get_proc_save_err_fn": get_last_gdrive_upload_error,
        "auth_role": st.session_state.get("auth_role", ""),
    })
    _render_mobile_other_views_footer(view_type)
    st.stop()

# ========================================================
# ★ 📦 商品コードクリック対応テーブル ＆ 在庫・確保詳細ポップアップ（POP）
# ========================================================
_CLICKABLE_PROD_DIR = os.path.join(BASE_DIR, "_prod_table_comp_v2")
os.makedirs(_CLICKABLE_PROD_DIR, exist_ok=True)
_CLICKABLE_PROD_HTML = os.path.join(_CLICKABLE_PROD_DIR, "index.html")
_PROD_COMP_CONTENT = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body { margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; font-size: 13px; background: transparent; }
  .tbl-wrap { overflow-x: auto; max-height: 600px; border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff; }
  table { width: 100%; border-collapse: collapse; }
  th { border: 1px solid #cbd5e1; padding: 8px 10px; background: #f1f5f9; white-space: nowrap; position: sticky; top: 0; z-index: 1; color: #0f172a; }
  td { border: 1px solid #e2e8f0; padding: 6px 10px; font-variant-numeric: tabular-nums; white-space: nowrap; color: #0f172a; }
  tr:nth-child(even) { background: #f8fafc; }
  tr:nth-child(odd) { background: #ffffff; }
  tr:hover { background: #eff6ff !important; }
  .sku-link { color: #1d4ed8; font-weight: bold; text-decoration: underline; cursor: pointer; }
  .sku-link:hover { color: #1e40af; }
  .sku-sub-name { display: block; font-size: 11px; color: #475569; font-weight: 500; max-width: 145px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; margin-top: 2px; }
  .asahi-cp-btn { margin-left: 5px; padding: 0 4px; font-size: 11px; line-height: 1.4; border: 1px solid #cbd5e1; border-radius: 4px; background: #f8fafc; color: #334155; cursor: pointer; vertical-align: middle; }
  .asahi-cp-btn:hover { background: #dbeafe; border-color: #2563eb; color: #1d4ed8; }
  .asahi-cp-btn.copied { background: #dcfce7; border-color: #16a34a; color: #15803d; }
  .cust-cnt-link { color: #0f766e; font-weight: bold; text-decoration: underline; cursor: pointer; background: #f0fdfa; padding: 2px 7px; border-radius: 4px; border: 1px solid #99f6e4; display: inline-block; }
  .cust-cnt-link:hover { background: #ccfbf1; color: #115e59; }
</style>
</head>
<body>
<div id="root"></div>
<script>
function sendMessageToStreamlitClient(type, data) {
  var outData = Object.assign({ isStreamlitMessage: true, type: type }, data);
  window.parent.postMessage(outData, "*");
}
function init() { sendMessageToStreamlitClient("streamlit:componentReady", {apiVersion: 1}); }
function setFrameHeight(height) { sendMessageToStreamlitClient("streamlit:setFrameHeight", {height: height}); }
function sendValue(value) { sendMessageToStreamlitClient("streamlit:setComponentValue", {value: value}); }

window.addEventListener("message", function(event) {
  if (event.data.type !== "streamlit:render") return;
  var args = event.data.args;
  var root = document.getElementById("root");
  root.innerHTML = args.table_html || "";
  var links = root.querySelectorAll(".sku-link");
  links.forEach(function(el) {
    el.addEventListener("click", function() {
      var s_code = this.getAttribute("data-sku");
      sendValue({sku: s_code, action: "inventory", ts: Date.now()});
    });
  });
  var custLinks = root.querySelectorAll(".cust-cnt-link");
  custLinks.forEach(function(el) {
    el.addEventListener("click", function() {
      var s_code = this.getAttribute("data-sku");
      sendValue({sku: s_code, action: "customers", ts: Date.now()});
    });
  });
  var cpBtns = root.querySelectorAll(".asahi-cp-btn");
  cpBtns.forEach(function(btn) {
    btn.addEventListener("click", function(ev) {
      ev.stopPropagation();
      var txt = this.getAttribute("data-copy") || "";
      if (!txt) return;
      var self = this;
      var done = function() {
        self.textContent = "✓";
        self.classList.add("copied");
        setTimeout(function() { self.textContent = "📋"; self.classList.remove("copied"); }, 1100);
      };
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(txt).then(done).catch(function() {
          var ta = document.createElement("textarea"); ta.value = txt; document.body.appendChild(ta); ta.select();
          try { document.execCommand("copy"); done(); } catch(err) {}
          document.body.removeChild(ta);
        });
      } else {
        var ta = document.createElement("textarea"); ta.value = txt; document.body.appendChild(ta); ta.select();
        try { document.execCommand("copy"); done(); } catch(err) {}
        document.body.removeChild(ta);
      }
    });
  });
  setFrameHeight(args.height || 610);
});
init();
</script>
</body>
</html>"""
_ensure_component_html_once(_CLICKABLE_PROD_HTML, _PROD_COMP_CONTENT)
_clickable_prod_table_func = components.declare_component("clickable_prod_table_v2", path=_CLICKABLE_PROD_DIR)

# ========================================================
# ★ 📖 操作マニュアル・更新履歴（views/manual_view.py へ分離）
# ========================================================
if view_type == MANUAL_VIEW_NAME:
    render_manual_view({
        "BASE_DIR": BASE_DIR,
        "is_mobile_view": is_mobile_view,
        "IS_ADMIN_ROLE": IS_ADMIN_ROLE,
        "render_universal_table": render_universal_table,
    })

# ========================================================
# ★ 🤖 AI営業アシスタント（完全無料・ローカル確定抽出チャット）
# ========================================================
if view_type == AI_ASSISTANT_VIEW_NAME:
    render_ai_assistant_view({
        "df": df,
        "valid_ym": valid_ym,
        "latest_ym": latest_ym,
        "fiscal_year": fiscal_year,
        "cached_staff_list": cached_staff_list,
        "active_bookmark_staff": active_bookmark_staff,
        "staff_target_master": ensure_target_master(),
        "cost_master_dict": cost_master_dict,
        "jan_master_dict": jan_master_dict,
        "jan_title_dict": jan_title_dict,
        "jan_std_price_dict": jan_std_price_dict,
        "member_cust_sku_map": member_cust_sku_map,
        "member_default_min_map": member_default_min_map,
        "rank_price_master_map": rank_price_master_map,
        "est_cust_rank_map": est_cust_rank_map,
        "customer_master_df": customer_master_df,
        "est_cust_options": est_cust_options,
        "member_group_master_dict": member_group_master_dict,
        "lotmember_sku_meta_dict": lotmember_sku_meta_dict,
        "lookup_group_info_by_comp": lookup_group_info_by_comp,
        "create_lotmember_csv_bytes": create_lotmember_csv_bytes,
        "max_date": max_date,
        "EST_RANK_MULTIPLIERS": EST_RANK_MULTIPLIERS,
        "_normalize_cust_rank_label": _normalize_cust_rank_label,
        "logi_inv_map": logi_inv_map,
        "yayoi_kakuho_map": yayoi_kakuho_map,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "hacchu_master_map": hacchu_master_map,
        "inv_files_meta": _get_inv_files_meta_for_freshness(),
        "b2b_cache_dict": _load_b2b_cache_for_stock_chat(),
        "is_mobile_view": is_mobile_view,
        "client_safe_mode": _active_client_safe_mode,
        "record_zero_hit_query_fn": _record_zero_hit_query_safe,
        "_norm_comp_key_strict": _norm_comp_key_strict,
        "render_universal_table": render_universal_table,
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "OTHER_DATA_DIR": OTHER_DATA_DIR,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "_atomic_write_json": _atomic_write_json,
        "_mirror_json_to_sync_cache": _mirror_json_to_sync_cache,
        "_load_newest_json_from_paths": _load_newest_json_from_paths,
        "_fetch_latest_json_from_gdrive": _fetch_latest_json_from_gdrive,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "_clickable_prod_table_func": _clickable_prod_table_func,
        "render_mobile_other_views_footer": _render_mobile_other_views_footer,
    })

def render_clickable_product_table(df_data, comp_key="prod_rank_clickable_tbl_v1", max_h=620, clickable_cust_count=False, two_line_sku_name=False):
    if df_data is None or df_data.empty:
        st.info("該当するデータがありません。")
        return None
    center_cols = {"番号", "順位", "優先", "日付", "販売期間", "最終売上日", "初回売上日", "未販売期間", "目標達成率", "通期進捗率", "前年比", "粗利率", "構成比", "判定", "チャネル", "状態", "ROAS", "損益分岐ROAS", "ACOS", "CVR", "実効粗利率", "検索上部IS", "前回比ROAS", "ROAS変動"}
    left_cols = {
        "得意先名", "商品コード", "商品名", "商品番号", "ランク名", "担当者", "客先名", "販売価格帯",
        "提案商品名", "提案者", "進捗ステータス", "資料", "目標時期", "進捗メモ", "更新日時",
        "キャンペーン名", "原価根拠", "ターゲティング"
    }
    narrow_cols = {"番号", "順位", "優先"}
    _use_two_line = bool(two_line_sku_name) and ("商品コード" in df_data.columns) and ("商品名" in df_data.columns)
    disp_cols = [c for c in df_data.columns if not (_use_two_line and c == "商品名")]
    col_max_map = compute_column_max_positive(df_data)

    header_cells = []
    for c in disp_cols:
        align = 'center' if (c in center_cols or (clickable_cust_count and c == "導入社数")) else ('left' if c in left_cols else 'right')
        w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
        hdr_lbl = "品番 / 商品名" if (_use_two_line and c == "商品コード") else c
        header_cells.append(f"<th style='text-align:{align}; {w_style}'>{hdr_lbl}</th>")

    body_rows = []
    for _, row in df_data.iterrows():
        row_sku_val = str(row.get("商品コード", "") or "").strip() if "商品コード" in df_data.columns else ""
        row_pname_val = str(row.get("商品名", "") or "").strip() if _use_two_line else ""
        cells = []
        for c in disp_cols:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c in narrow_cols else ""
            _is_fin_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            if _is_fin_num and c not in center_cols:
                val_str = f"{int(round(val)):+,}" if c in ["増減", "増減額", "目標差額", "粗利増減", "広告純利益"] else f"{int(round(val)):,}"
            is_neg = (_is_fin_num and val < 0) or (isinstance(val_str, str) and (val_str.startswith("-") or val_str.startswith("▲-") or "🚨" in val_str or "🔻" in val_str or "🔥" in val_str or "📉" in val_str))
            style_extra = "color: #dc2626; font-weight: bold;" if is_neg else ("color: #16a34a; font-weight: bold;" if any(k in val_str for k in ("✅", "🌟", "🔺", "🚀", "✨")) else "")
            vis = evaluate_table_cell_visuals(c, val, val_str, max_val_in_col=col_max_map.get(c, 0.0), is_total_row=False)

            if c in ("商品コード", "SKU"):
                safe_s = val_str.replace('"', '&quot;')
                _tip = "クリックして1個あたりの手数料・粗利を表示" if c == "SKU" else "クリックして在庫・確保情報を表示"
                cp_html = "" if _use_two_line else f"<button type='button' class='asahi-cp-btn' data-copy=\"{safe_s}\" title='品番をコピー'>📋</button>"
                sub_name_html = ""
                if _use_two_line and row_pname_val:
                    safe_pn = row_pname_val.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
                    sub_name_html = f"<span class='sku-sub-name' title=\"{safe_pn}\">{safe_pn}</span>"
                cells.append(f"<td style='text-align:left;' title='{_tip}'><span class='sku-link' data-sku=\"{safe_s}\">🔍 {val_str}</span>{cp_html}{sub_name_html}</td>")
            elif clickable_cust_count and c == "導入社数" and row_sku_val and _is_fin_num and int(round(val)) > 0:
                safe_row_sku = row_sku_val.replace('"', '&quot;')
                cells.append(f"<td style='text-align:center;' title='クリックして導入会社の内訳を表示'><span class='cust-cnt-link' data-sku=\"{safe_row_sku}\">🏢 {int(round(val)):,}社</span></td>")
            else:
                cp_html = ""
                if vis.get("copy_value"):
                    safe_cp = str(vis["copy_value"]).replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;").replace(">", "&gt;")
                    cp_html = f"<button type='button' class='asahi-cp-btn' data-copy=\"{safe_cp}\" title='クリックでコピー'>📋</button>"
                cells.append(f"<td style='text-align:{align}; {w_style} {style_extra} {vis.get('bg_css', '')}'>{val_str}{cp_html}</td>")
        body_rows.append(f"<tr>{''.join(cells)}</tr>")

    full_html = f"<div class='tbl-wrap' style='max-height:{max_h}px;'><table><thead><tr>{''.join(header_cells)}</tr></thead><tbody>{''.join(body_rows)}</tbody></table></div>"
    row_px = 46 if _use_two_line else 36
    calc_h = min(max_h + 20, 80 + len(df_data) * row_px)
    return _clickable_prod_table_func(table_html=full_html, height=calc_h, key=comp_key)

@st.dialog("📦 商品別 在庫・確保数・発注検討ステータス詳細", width="large")
def show_product_inventory_dialog(sku_code, prod_name):
    import html as _html_dlg
    from core.inventory_calc import compute_pseudo_rt_sku_stock, evaluate_four_source_freshness, sanitize_b2b_orders_for_rt_stock
    ensure_inventory_masters()
    sk_clean = clean_code_str(sku_code)
    h_info = hacchu_master_map.get(sk_clean, {})
    _f_meta = _get_inv_files_meta_for_freshness()
    _b2b_d = _load_b2b_cache_for_stock_chat()
    _fresh_d = evaluate_four_source_freshness(
        aoyama_ts=_f_meta.get("aoyama_ts"),
        nagoya_ts=_f_meta.get("nagoya_ts"),
        b2b_updated_at=_b2b_d.get("updated_at"),
        kakuho_ts=_f_meta.get("kakuho_ts"),
        hacchu_ts=_f_meta.get("hacchu_ts"),
    )
    _b2b_rt = sanitize_b2b_orders_for_rt_stock(_b2b_d.get("orders_map") or {}, anchor_dt=_fresh_d.get("anchor_dt"))
    _stk = compute_pseudo_rt_sku_stock(
        sk_clean,
        req_qty=1,
        logi_inv_map=logi_inv_map,
        yayoi_kakuho_map=yayoi_kakuho_map,
        hacchu_master_map=hacchu_master_map,
        jan_title_dict=jan_title_dict,
        b2b_rt_summary=_b2b_rt,
        freshness_info=_fresh_d,
    )
    good_q = int(_stk["good_qty"])
    avail_q = int(_stk["avail_qty"])
    ao_good = int(_stk["aoyama_avail"])
    ng_good = int(_stk["nagoya_avail"])
    uninsp_q = int(_stk["uninspected_qty"])
    logi_res_q = int(_stk["reserved_logi"])
    inc_q = int(_stk["incoming_qty"])
    y_res = int(_stk["yayoi_res"])
    b2b_ded = int(_stk["b2b_net_deduct"])
    wh_str = str(_stk["wh_str"])
    ord_pt = int(_stk["order_point"])
    free_after_inc = int(_stk["after_inc"])
    order_diff = free_after_inc - ord_pt
    res_gap = logi_res_q - y_res
    inc_date_str = str(h_info.get("incoming_date") or _stk["incoming_date"] or "-")
    _dec_pref = str(h_info.get("decision") or "").strip()
    _prev_pref = str(h_info.get("prev_note") or "").strip()
    note_str = _dec_pref or str(_stk["decision_memo"] or "").strip() or _prev_pref or "-"

    dt_30_ago = pd.Timestamp(max_date) - pd.Timedelta(days=30)
    dt_90_ago = pd.Timestamp(max_date) - pd.Timedelta(days=90)
    sub_s = df[df["商品コード"] == sk_clean] if not df.empty else pd.DataFrame()
    q_30 = int(sub_s[sub_s["日付_dt"] >= dt_30_ago]["数量"].sum()) if not sub_s.empty else 0
    q_90 = int(sub_s[sub_s["日付_dt"] >= dt_90_ago]["数量"].sum()) if not sub_s.empty else 0
    daily_avg = q_90 / 90.0 if q_90 > 0 else (clean_num(h_info.get("term77_qty", 0)) / 365.0)
    days_left_str = f"約 {int(round(max(0, free_after_inc) / daily_avg))} 日分" if daily_avg > 0 else "-"

    if _stk["is_discontinued"]:
        badge_html = "<span style='background:#64748b; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>⏹️ 処分品</span>"
    elif free_after_inc < 0:
        badge_html = "<span style='background:#dc2626; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>🚨 確保割れ（在庫不足）</span>"
    elif ord_pt > 0 and order_diff < 0:
        badge_html = "<span style='background:#ea580c; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>🚨 要発注検討（発注点割れ）</span>"
    else:
        badge_html = "<span style='background:#16a34a; color:white; padding:4px 10px; border-radius:4px; font-weight:bold;'>✅ 在庫適正</span>"

    st.markdown(f"#### 🎯 【{_html_dlg.escape(sk_clean)}】 {_html_dlg.escape(str(prod_name or _stk['name']))} &nbsp; {badge_html}", unsafe_allow_html=True)

    _kk_brk_dlg = split_kakuho_breakdown_for_sku(yayoi_kakuho_df, sk_clean, total_kakuho_qty=y_res)
    _kk_dept_dlg = format_smaregi_dept_breakdown_text(_kk_brk_dlg, compact=True)
    _kk_sm_dlg_txt = f"スマレジ:{_kk_brk_dlg['smaregi_qty']:,}({_kk_dept_dlg})" if _kk_dept_dlg else f"スマレジ:{_kk_brk_dlg['smaregi_qty']:,}"
    _kk_brk_sub = (
        f"弥生:{_kk_brk_dlg['yayoi_only_qty']:,} / {_kk_sm_dlg_txt} ｜ ロジ確保:<b>{logi_res_q:,}</b>"
        if _kk_brk_dlg["smaregi_qty"] > 0
        else f"ロジ確保分: <b>{logi_res_q:,}</b> (ズレ: {res_gap:+,})"
    )
    st.markdown(
        "".join([
            '<div style="display:grid; grid-template-columns: repeat(4, 1fr); gap:10px; margin-top:10px; margin-bottom:12px;">',
            '<div style="border:1px solid #cbd5e1; border-top:4px solid #2563eb; border-radius:6px; padding:10px; background:#f8fafc;">',
            '<div style="font-size:12px; color:#475569;">📦 ロジザード出荷可能（良品）</div>',
            f'<div style="font-size:20px; font-weight:bold; color:#0f172a; margin-top:2px;">{avail_q:,} 個 <span style="font-size:12px; color:#64748b;">(良品{good_q:,})</span></div>',
            f'<div style="font-size:11px; color:#64748b; margin-top:2px;">青山: <b>{ao_good:,}</b> / 名古屋: <b>{ng_good:,}</b> (倉庫:{_html_dlg.escape(wh_str)})</div>',
            '</div>',
            '<div style="border:1px solid #cbd5e1; border-top:4px solid #0284c7; border-radius:6px; padding:10px; background:#f8fafc;">',
            '<div style="font-size:12px; color:#475569;">🚢 未検品 ・ 入荷予定</div>',
            f'<div style="font-size:20px; font-weight:bold; color:#0f172a; margin-top:2px;">未検: {uninsp_q:,} / 入荷: {inc_q:,}</div>',
            f'<div style="font-size:11px; color:#64748b; margin-top:2px;">入荷予定日: <b>{_html_dlg.escape(inc_date_str)}</b></div>',
            '</div>',
            '<div style="border:1px solid #cbd5e1; border-top:4px solid #dc2626; border-radius:6px; padding:10px; background:#fef2f2;">',
            '<div style="font-size:12px; color:#991b1b;">🔒 在庫確保 / B2B差引</div>',
            f'<div style="font-size:20px; font-weight:bold; color:#dc2626; margin-top:2px;">{y_res:,} / {b2b_ded:,}</div>',
            f'<div style="font-size:11px; color:#7f1d1d; margin-top:2px;">{_kk_brk_sub}</div>',
            '</div>',
            '<div style="border:1px solid #cbd5e1; border-top:4px solid #16a34a; border-radius:6px; padding:10px; background:#f0fdf4;">',
            f'<div style="font-size:12px; color:#166534;">✅ 有効フリー在庫（疑似RT即納 {int(_stk["rt_imm_free"]):,}）</div>',
            f'<div style="font-size:20px; font-weight:bold; color:{"#dc2626" if free_after_inc < 0 else "#15803d"}; margin-top:2px;">{free_after_inc:,} 個</div>',
            f'<div style="font-size:11px; color:#14532d; margin-top:2px;">直近30日出荷: <b>{q_30:,}個</b> (在庫目安: {_html_dlg.escape(days_left_str)})</div>',
            '</div>',
            '</div>',
        ]),
        unsafe_allow_html=True,
    )

    st.markdown(
        "".join([
            '<div class="total-card" style="margin-bottom:12px; font-size:13px;">',
            '<b>📊 発注検討表データ</b> &nbsp;|&nbsp; ',
            f'<b>発注点(5ヶ月):</b> {ord_pt:,} 個 &nbsp;|&nbsp; ',
            f'<b>発注検討差(フリー在庫 − 発注点):</b> <span style="color:{"#dc2626" if order_diff < 0 else "#15803d"}; font-weight:bold; font-size:15px;">{order_diff:+,} 個</span> &nbsp;|&nbsp; ',
            f'<b>丸藤確保:</b> {int(clean_num(h_info.get("marufuji_res", 0))):,} 個 &nbsp;|&nbsp; ',
            f'<b>リンベル確保:</b> {int(clean_num(h_info.get("ringbell_res", 0))):,} 個 &nbsp;|&nbsp; ',
            f'<b>決定事項・備考:</b> <span style="color:#1e40af; font-weight:bold;">{_html_dlg.escape(note_str)}</span>',
            '</div>',
        ]),
        unsafe_allow_html=True,
    )

    st.markdown("##### 🔒 在庫確保の得意先別内訳（弥生・スマレジ｜受注日が新しい順）")
    if yayoi_kakuho_df is not None and not yayoi_kakuho_df.empty and "商品コード" in yayoi_kakuho_df.columns:
        sub_k = yayoi_kakuho_df[yayoi_kakuho_df["商品コード"].map(clean_code_str) == sk_clean]
        sort_kc = [c for c in ("受注日", "受注番号") if c in sub_k.columns]
        if sort_kc:
            sub_k = sub_k.sort_values(by=sort_kc, ascending=[False] * len(sort_kc))
        sub_k = sub_k.reset_index(drop=True)
        disp_kc = [c for c in ("受注日", "受注番号", "得意先名", "担当者", "倉庫", "確保残数", "納入期日", "備考") if c in sub_k.columns]
        if not sub_k.empty and disp_kc:
            render_universal_table(sub_k[disp_kc], max_h=260)
        else:
            st.info("現在、弥生で確保（受注残）されている明細はありません。")
    else:
        st.info("現在、弥生で確保（受注残）されている明細はありません。")
    if IS_ADMIN_ROLE or not hacchu_master_map or len(yayoi_kakuho_map) <= 5:
        st.caption(f"データ読込: 確保{len(yayoi_kakuho_map):,}品番({len(yayoi_kakuho_df) if yayoi_kakuho_df is not None else 0}行) / 発注表{len(hacchu_master_map):,}品番" + (f" | {_LAST_INV_LOAD_DIAG}" if (not hacchu_master_map or len(yayoi_kakuho_map) <= 5) else ""))


@st.dialog("🏢 商品別 導入会社一覧（販売数・平均単価・売上合計金額）", width="large")
def show_product_customers_dialog(sku_code, prod_name, sub_df, period_str):
    st.markdown(f"#### 📦 【{sku_code}】 {prod_name}")
    st.caption(f"指定期間: {period_str}")
    show_c_df = build_product_customers_df(sub_df)
    if show_c_df.empty:
        st.info("該当期間の導入会社データはありません。")
        return

    show_c_df = show_c_df.copy()
    _q_num = pd.to_numeric(show_c_df["販売数"], errors="coerce").fillna(0)
    _s_num = pd.to_numeric(show_c_df["売上合計金額"], errors="coerce").fillna(0)
    if "平均単価" not in show_c_df.columns:
        _u_vals = [int(round(s / q)) if q > 0 else 0 for s, q in zip(_s_num, _q_num)]
        _ins_idx = list(show_c_df.columns).index("販売数") + 1
        show_c_df.insert(_ins_idx, "平均単価", _u_vals)

    tot_cnt = len(show_c_df)
    tot_q = int(_q_num.sum())
    tot_s = int(_s_num.sum())
    tot_avg_u = int(round(tot_s / tot_q)) if tot_q > 0 else 0

    c_d1, c_d2 = st.columns([3.4, 1.4])
    with c_d1:
        st.markdown(
            f"<div class='total-card' style='margin-bottom:0;'>"
            f"<b>導入社数:</b> <span style='color:#0f766e; font-weight:bold;'>{tot_cnt:,} 社</span> &nbsp;|&nbsp; "
            f"<b>販売数合計:</b> <span style='color:#1a73e8; font-weight:bold;'>{tot_q:,} 個</span> &nbsp;|&nbsp; "
            f"<b>平均単価:</b> <span style='color:#7c3aed; font-weight:bold;'>¥{tot_avg_u:,}</span> &nbsp;|&nbsp; "
            f"<b>売上合計金額:</b> <span style='color:#d93025; font-weight:bold;'>¥{tot_s:,}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    with c_d2:
        safe_sku_fn = re.sub(r'[\\/:*?"<>|\[\]\s]+', '_', str(sku_code))[:24]
        st.download_button(
            label="📥 導入会社一覧をExcel保存",
            data=generate_excel_bytes(show_c_df, f"{safe_sku_fn}_導入会社"),
            file_name=f"商品別導入会社一覧_{safe_sku_fn}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_modal_prod_custs_{safe_sku_fn}",
        )
    st.write("")
    render_universal_table(show_c_df, max_h=500)

# ========================================================
# ★ ⏳ 担当者別 未出荷注文残クリック対応テーブル ＆ 注文内容詳細POP
# ========================================================
_CLICKABLE_STAFF_DIR = os.path.join(BASE_DIR, "_staff_table_comp_v1")
os.makedirs(_CLICKABLE_STAFF_DIR, exist_ok=True)
_CLICKABLE_STAFF_HTML = os.path.join(_CLICKABLE_STAFF_DIR, "index.html")
_STAFF_COMP_CONTENT = """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body { margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; font-size: 13px; background: transparent; }
  .tbl-wrap { overflow-x: auto; max-height: 600px; border: 1px solid #cbd5e1; border-radius: 6px; background-color: #ffffff; }
  table { width: 100%; border-collapse: collapse; }
  th { border: 1px solid #cbd5e1; padding: 8px 10px; background: #f1f5f9; white-space: nowrap; position: sticky; top: 0; z-index: 1; color: #0f172a; }
  td { border: 1px solid #e2e8f0; padding: 6px 10px; font-variant-numeric: tabular-nums; white-space: nowrap; color: #0f172a; }
  tr:nth-child(even) { background: #f8fafc; }
  tr:nth-child(odd) { background: #ffffff; }
  tr:hover { background: #eff6ff !important; }
  .backlog-link { color: #c2410c; font-weight: 800; text-decoration: underline; cursor: pointer; background: #fff7ed; padding: 2px 7px; border-radius: 4px; border: 1px solid #fed7aa; display: inline-block; }
  .backlog-link:hover { background: #ffedd5; color: #9a3412; }
  .sales-amt-link { color: #1d4ed8; font-weight: 800; text-decoration: underline; cursor: pointer; background: #eff6ff; padding: 2px 7px; border-radius: 4px; border: 1px solid #bfdbfe; display: inline-block; }
  .sales-amt-link:hover { background: #dbeafe; color: #1e40af; }
</style>
</head>
<body>
<div id="root"></div>
<script>
function sendMessageToStreamlitClient(type, data) {
  var outData = Object.assign({ isStreamlitMessage: true, type: type }, data);
  window.parent.postMessage(outData, "*");
}
function init() { sendMessageToStreamlitClient("streamlit:componentReady", {apiVersion: 1}); }
function setFrameHeight(height) { sendMessageToStreamlitClient("streamlit:setFrameHeight", {height: height}); }
function sendValue(value) { sendMessageToStreamlitClient("streamlit:setComponentValue", {value: value}); }

window.addEventListener("message", function(event) {
  if (event.data.type !== "streamlit:render") return;
  var args = event.data.args;
  var root = document.getElementById("root");
  root.innerHTML = args.table_html || "";
  var links = root.querySelectorAll(".backlog-link");
  links.forEach(function(el) {
    el.addEventListener("click", function() {
      var st_name = this.getAttribute("data-staff");
      sendValue({staff: st_name, action: "backlog", ts: Date.now()});
    });
  });
  var salesLinks = root.querySelectorAll(".sales-amt-link");
  salesLinks.forEach(function(el) {
    el.addEventListener("click", function() {
      var st_name = this.getAttribute("data-staff");
      sendValue({staff: st_name, action: "sales", ts: Date.now()});
    });
  });
  setFrameHeight(args.height || 460);
});
init();
</script>
</body>
</html>"""
_ensure_component_html_once(_CLICKABLE_STAFF_HTML, _STAFF_COMP_CONTENT)
_clickable_staff_table_func = components.declare_component("clickable_staff_table_v1", path=_CLICKABLE_STAFF_DIR)


def render_clickable_staff_backlog_table(df_data, comp_key="staff_backlog_tbl_v1", max_h=540, clickable_sales_amount=False):
    if df_data is None or df_data.empty:
        st.info("該当するデータがありません。")
        return None
    center_cols = {"順位", "目標達成率", "見込達成率(残含)", "通期進捗率", "前年比", "粗利率", "構成比"}
    left_cols = {"担当者"}
    signed_cols = {"増減", "増減額", "目標差額", "見込目標差額"}

    header_cells = []
    for c in df_data.columns:
        align = 'center' if c in center_cols else ('left' if c in left_cols else 'right')
        w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c == "順位" else ""
        header_cells.append(f"<th style='text-align:{align}; {w_style}'>{c}</th>")

    body_rows = []
    for _, row in df_data.iterrows():
        st_name = str(row.get("担当者", "") or "").strip()
        safe_st = st_name.replace('"', '&quot;')
        cells = []
        for c in df_data.columns:
            val = row[c]
            val_str = "" if pd.isna(val) else str(val)
            align = "center" if c in center_cols else ("left" if c in left_cols else "right")
            w_style = "width: 48px; min-width: 48px; max-width: 52px;" if c == "順位" else ""
            _is_fin_num = isinstance(val, numbers.Real) and (not isinstance(val, bool)) and pd.notna(val) and math.isfinite(float(val))
            if clickable_sales_amount and c == "販売金額" and _is_fin_num and int(round(val)) > 0:
                cells.append(
                    f"<td style='text-align:right;' title='クリックして {safe_st} の会社別売れ数・売上内訳を表示'>"
                    f"<span class='sales-amt-link' data-staff=\"{safe_st}\">💰 {int(round(val)):,}</span></td>"
                )
                continue
            if c == "未出荷注文残" and _is_fin_num and int(round(val)) > 0:
                cells.append(
                    f"<td style='text-align:right;' title='クリックして {safe_st} の未出荷注文一覧を表示'>"
                    f"<span class='backlog-link' data-staff=\"{safe_st}\">🔍 {int(round(val)):,}</span></td>"
                )
                continue
            if _is_fin_num and c not in center_cols:
                val_str = f"{int(round(val)):+,}" if c in signed_cols else f"{int(round(val)):,}"
            is_neg = (_is_fin_num and val < 0) or (isinstance(val_str, str) and (val_str.startswith("-") or val_str.startswith("▲-")))
            style_extra = "color: #dc2626; font-weight: bold;" if is_neg else ("color: #16a34a; font-weight: bold;" if "✅" in val_str else "")
            cells.append(f"<td style='text-align:{align}; {w_style} {style_extra}'>{val_str}</td>")
        body_rows.append(f"<tr>{''.join(cells)}</tr>")

    full_html = f"<div class='tbl-wrap' style='max-height:{max_h}px;'><table><thead><tr>{''.join(header_cells)}</tr></thead><tbody>{''.join(body_rows)}</tbody></table></div>"
    calc_h = min(max_h + 20, 80 + len(df_data) * 38)
    return _clickable_staff_table_func(table_html=full_html, height=calc_h, key=comp_key)


@st.dialog("🏢 担当者別 会社ごとの売れ数・売上内訳", width="large")
def show_staff_customers_sales_dialog(staff_name, sub_df, period_str):
    st.markdown(f"#### 👤 担当：**{staff_name}** の会社別 売れ数・売上内訳")
    if period_str:
        st.caption(f"指定期間: {period_str}")
    safe_st_fn = re.sub(r'[\\/:*?"<>|\[\]\s]+', '_', str(staff_name))[:24]
    sort_choice = st.radio(
        "🔃 並び替え",
        ["販売数（売れ数）順", "販売金額順"],
        horizontal=True,
        key=f"dlg_staff_cust_sort_{safe_st_fn}",
    )
    sort_col = "販売数" if sort_choice.startswith("販売数") else "販売金額"
    show_c_df = build_staff_customers_sales_df(sub_df, sort_by=sort_col)
    if show_c_df.empty:
        st.info("該当期間の取引先売上データはありません。")
        return

    tot_cnt = len(show_c_df)
    tot_q = int(pd.to_numeric(show_c_df["販売数"], errors="coerce").fillna(0).sum())
    tot_s = int(pd.to_numeric(show_c_df["販売金額"], errors="coerce").fillna(0).sum())
    tot_p = int(pd.to_numeric(show_c_df["粗利額"], errors="coerce").fillna(0).sum())

    c_d1, c_d2 = st.columns([3.4, 1.4])
    with c_d1:
        st.markdown(
            f"<div class='total-card' style='margin-bottom:0;'>"
            f"<b>取引社数:</b> <span style='color:#0f766e; font-weight:bold;'>{tot_cnt:,} 社</span> &nbsp;|&nbsp; "
            f"<b>売れ数合計:</b> <span style='color:#1a73e8; font-weight:bold;'>{tot_q:,} 個</span> &nbsp;|&nbsp; "
            f"<b>販売金額合計:</b> <span style='color:#d93025; font-weight:bold;'>¥{tot_s:,}</span> &nbsp;|&nbsp; "
            f"<b>粗利合計:</b> <span style='color:#188038; font-weight:bold;'>¥{tot_p:,}</span>"
            f"</div>",
            unsafe_allow_html=True,
        )
    with c_d2:
        st.download_button(
            label="📥 会社別売れ数をExcel保存",
            data=generate_excel_bytes(show_c_df, f"{safe_st_fn}_会社別売れ数"),
            file_name=f"担当者別会社売れ数_{safe_st_fn}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key=f"dl_modal_staff_custs_{safe_st_fn}",
        )
    st.write("")
    render_universal_table(show_c_df, max_h=480)


@st.dialog("⏳ 担当者別 未出荷注文残の注文内容・内訳", width="large")
def show_staff_backlog_dialog(staff_name, orders_df, details_df, kakuho_items_df=None, inc_kakuho=False, period_note=""):
    norm_s = normalize_target_staff_name(staff_name)
    sub_o = orders_df[orders_df["担当者"] == norm_s].copy() if (orders_df is not None and not orders_df.empty) else pd.DataFrame()
    sub_d = details_df[details_df["担当者"] == norm_s].copy() if (details_df is not None and not details_df.empty) else pd.DataFrame()
    sub_k = kakuho_items_df[kakuho_items_df["担当者"] == norm_s].copy() if (inc_kakuho and kakuho_items_df is not None and not kakuho_items_df.empty) else pd.DataFrame()

    b2b_amt = int(sub_o["未出荷金額"].sum()) if not sub_o.empty else 0
    b2b_cnt = len(sub_o)
    kk_amt = int(sub_k["見込金額"].sum()) if not sub_k.empty else 0
    kk_cnt = len(sub_k)
    tot_amt = b2b_amt + (kk_amt if inc_kakuho else 0)

    st.markdown(f"#### 👤 担当：**{staff_name}** の未出荷注文残 内訳")
    if period_note:
        st.caption(f"📅 {period_note}")
    st.markdown(
        f"<div class='total-card' style='border-left-color:#ea580c; margin-bottom:10px;'>"
        f"<b>⏳ 楽楽B2B 未出荷注文:</b> <span style='color:#c2410c; font-weight:bold;'>{b2b_cnt:,} 伝票 / ¥{b2b_amt:,}</span>"
        + (f" &nbsp;|&nbsp; <b>🔒 弥生在庫確保残:</b> <span style='color:#1d4ed8; font-weight:bold;'>{kk_cnt:,} 明細 / ¥{kk_amt:,}</span>" if inc_kakuho else "")
        + f" &nbsp;|&nbsp; <b>合計未出荷残:</b> <span style='color:#dc2626; font-size:16px; font-weight:bold;'>¥{tot_amt:,}</span>"
        f"</div>",
        unsafe_allow_html=True
    )

    tab_labels = [
        f"🧾 伝票別一覧（{b2b_cnt}件）",
        f"🏢 得意先別集計（{sub_o['得意先名'].nunique() if not sub_o.empty else 0}社）",
        f"📦 商品明細一覧（{len(sub_d)}行）",
    ]
    if inc_kakuho:
        tab_labels.append(f"🔒 弥生在庫確保残（{kk_cnt}行）")
    tabs = st.tabs(tab_labels)

    with tabs[0]:
        if not sub_o.empty:
            o_show = sub_o.sort_values(["未出荷金額", "受注日時"], ascending=[False, False]).reset_index(drop=True)
            o_show.insert(0, "番号", range(1, len(o_show) + 1))
            o_cols = ["番号", "受注ID", "EC注文番号", "受注日時", "出荷予定日", "ステータス", "得意先名", "品目数", "数量計", "未出荷金額", "商品概要"]
            o_out = o_show[[c for c in o_cols if c in o_show.columns]]
            st.download_button(
                f"📥 {staff_name}の未出荷伝票一覧をExcel保存",
                data=generate_excel_bytes(o_out, f"未出荷伝票_{staff_name}"),
                file_name=f"未出荷注文残_伝票一覧_{staff_name}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_dlg_ord_{norm_s}"
            )
            render_universal_table(o_out, max_h=430)
        else:
            st.info("楽楽B2Bの未出荷注文はありません。")

    with tabs[1]:
        if not sub_o.empty:
            c_agg = sub_o.groupby("得意先名", as_index=False).agg(
                伝票数=("受注ID", "count"),
                数量計=("数量計", "sum"),
                未出荷金額=("未出荷金額", "sum"),
                最古受注日=("受注日時", "min"),
                最新受注日=("受注日時", "max"),
            ).sort_values("未出荷金額", ascending=False).reset_index(drop=True)
            c_agg.insert(0, "順位", range(1, len(c_agg) + 1))
            render_universal_table(c_agg, max_h=430)
        else:
            st.info("該当データがありません。")

    with tabs[2]:
        if not sub_d.empty:
            d_show = sub_d.sort_values(["金額", "受注日時"], ascending=[False, False]).reset_index(drop=True)
            d_show.insert(0, "番号", range(1, len(d_show) + 1))
            d_cols = ["番号", "受注ID", "受注日時", "出荷予定日", "ステータス", "得意先名", "商品コード", "商品名", "数量", "単価", "金額"]
            d_out = d_show[[c for c in d_cols if c in d_show.columns]]
            st.download_button(
                f"📥 {staff_name}の未出荷商品明細をExcel保存",
                data=generate_excel_bytes(d_out, f"未出荷明細_{staff_name}"),
                file_name=f"未出荷注文残_商品明細_{staff_name}_{_now_jst_safe().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"dl_dlg_det_{norm_s}"
            )
            render_universal_table(d_out, max_h=430)
        else:
            st.info("商品明細がありません。")

    if inc_kakuho:
        with tabs[3]:
            if not sub_k.empty:
                k_show = sub_k.sort_values(["見込金額", "受注日"], ascending=[False, False]).reset_index(drop=True)
                k_show.insert(0, "番号", range(1, len(k_show) + 1))
                k_cols = ["番号", "受注日", "受注番号", "得意先名", "倉庫", "商品コード", "商品名", "確保残数", "単価", "見込金額", "納入期日", "備考"]
                render_universal_table(k_show[[c for c in k_cols if c in k_show.columns]], max_h=430)
            else:
                st.info("弥生・在庫確保残はありません。")


# ========================================================
# ★ 🧮 簡易見積＆利益シミュレーター（views/quotation_view.py へ分離済み）
# ========================================================
if view_type == '🧮 簡易見積＆利益シミュレーター':
    render_quotation_view({
        "EST_RANK_MULTIPLIERS": EST_RANK_MULTIPLIERS,
        "active_bookmark_staff": active_bookmark_staff,
        "member_p_mtime": member_p_mtime,
        "hanko_bytes": hanko_bytes,
        "df": df,
        "cost_master_dict": cost_master_dict,
        "jan_master_dict": jan_master_dict,
        "jan_title_dict": jan_title_dict,
        "jan_std_price_dict": jan_std_price_dict,
        "member_cust_sku_map": member_cust_sku_map,
        "member_default_min_map": member_default_min_map,
        "member_cust_sku_counts": member_cust_sku_counts,
        "rank_price_master_map": rank_price_master_map,
        "lotmember_sku_meta_dict": lotmember_sku_meta_dict,
        "member_group_master_dict": member_group_master_dict,
        "est_cust_options": est_cust_options,
        "est_cust_lookup": est_cust_lookup,
        "est_cust_lookup_norm": est_cust_lookup_norm,
        "est_cust_rank_map": est_cust_rank_map,
        "raw_prod_title_map": raw_prod_title_map,
        "_norm_comp_key_strict": _norm_comp_key_strict,
        "_normalize_cust_rank_label": _normalize_cust_rank_label,
        "lookup_group_info_by_comp": lookup_group_info_by_comp,
        "load_saved_quotes": load_saved_quotes,
        "upsert_saved_quote": upsert_saved_quote,
        "delete_saved_quote": delete_saved_quote,
        "get_last_quote_save_status": get_last_quote_save_status,
        "load_quote_excel_presets": load_quote_excel_presets,
        "save_quote_excel_preset": save_quote_excel_preset,
        "delete_quote_excel_preset": delete_quote_excel_preset,
        "create_lotmember_csv_bytes": create_lotmember_csv_bytes,
        "get_next_smaregi_order_id": get_next_smaregi_order_id,
        "_consume_smaregi_order_id": _consume_smaregi_order_id,
        "create_smaregi_order_csv_bytes": create_smaregi_order_csv_bytes,
        "logi_inv_map": logi_inv_map,
        "yayoi_kakuho_map": yayoi_kakuho_map,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "hacchu_master_map": hacchu_master_map,
        "inv_files_meta": _get_inv_files_meta_for_freshness(),
        "b2b_cache_dict": None,
        "load_b2b_cache_fn": _load_b2b_cache_for_stock_chat,
        "is_mobile_view": is_mobile_view,
        "max_date": max_date,
        "render_universal_table": render_universal_table,
    })

# ========================================================
# ★ 🏷️ ランク価格マスタ一覧（views/rank_price_view.py へ分離済み）
# ========================================================
if view_type == '🏷️ ランク価格マスタ一覧':
    render_rank_price_view({
        "df": df,
        "cost_master_dict": cost_master_dict,
        "jan_title_dict": jan_title_dict,
        "member_p_path": member_p_path,
        "member_p_mtime": member_p_mtime,
        "get_rank_price_file_info": get_rank_price_file_info,
        "load_rank_price_master": load_rank_price_master,
        "render_universal_table": render_universal_table,
    })

# ========================================================
# ★ 期間設定（売上分析用）＆ 高速・正確な検索＆AI資料出力エンジン
# ========================================================
def _norm_search_text(val):
    """全角/半角・大文字/小文字・法人格表記ゆれ・空白を統一して取りこぼしゼロで検索可能にする"""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = unicodedata.normalize("NFKC", str(val)).lower()
    s = s.replace("株式会社", "㈱").replace("(株)", "㈱").replace("有限会社", "㈲").replace("(有)", "㈲")
    s = re.sub(r'[\s\u3000\xa0]+', '', s)
    return s


def _split_search_keywords(query_str):
    if not query_str or not str(query_str).strip():
        return []
    raw_parts = re.split(r'[\s\u3000,、]+', str(query_str).strip())
    return [_norm_search_text(p) for p in raw_parts if _norm_search_text(p)]


def _filter_df_by_cust_keywords_fast(target_df, all_cust_norm_pairs, query_str):
    """ユニーク得意先リストだけ正規化AND検索→isin()で27万行を数ミリ秒で正確に絞り込む"""
    kws = _split_search_keywords(query_str)
    if not kws or target_df.empty:
        return target_df, []
    matched = [orig for orig, norm in all_cust_norm_pairs if all(k in norm for k in kws)]
    return target_df[target_df["得意先名"].isin(matched)], matched


def _filter_df_by_prod_keywords_fast(target_df, all_sku_norm_pairs, all_pname_norm_pairs, query_str):
    """商品コード＋商品名（履歴名含む）に対して全角半角・大文字小文字無視のスペース区切りAND検索"""
    kws = _split_search_keywords(query_str)
    if not kws or target_df.empty:
        return target_df
    matched_skus = {sk for sk, norm_blob in all_sku_norm_pairs if all(k in norm_blob for k in kws)}
    matched_pnames = {pn for pn, norm_pn in all_pname_norm_pairs if all(k in norm_pn for k in kws)}
    if matched_skus and matched_pnames:
        return target_df[target_df["商品コード"].isin(matched_skus) | target_df["商品名"].isin(matched_pnames)]
    if matched_skus:
        return target_df[target_df["商品コード"].isin(matched_skus)]
    if matched_pnames:
        return target_df[target_df["商品名"].isin(matched_pnames)]
    return target_df.iloc[0:0]


def _df_to_md_table(df_in, max_rows=100):
    if df_in is None or df_in.empty:
        return "（該当データなし）"
    sub = df_in.head(max_rows)
    cols = list(sub.columns)
    lines_md = [
        "| " + " | ".join(str(c) for c in cols) + " |",
        "| " + " | ".join("---" for _ in cols) + " |",
    ]
    for _, r in sub.iterrows():
        cells = []
        for c in cols:
            v = r[c]
            if isinstance(v, numbers.Real) and (not isinstance(v, bool)) and pd.notna(v) and math.isfinite(float(v)):
                if c in ("増減", "増減額"):
                    cells.append(f"{int(round(v)):+,}")
                elif c in ("順位", "番号"):
                    cells.append(str(int(round(v))))
                else:
                    cells.append(f"{int(round(v)):,}")
            else:
                cells.append(str("" if pd.isna(v) else v).replace("|", "｜").replace("\n", " "))
        lines_md.append("| " + " | ".join(cells) + " |")
    if len(df_in) > max_rows:
        lines_md.append(f"\n*※上位 {max_rows:,} 件を抜粋（全 {len(df_in):,} 件）*")
    return "\n".join(lines_md)


# build_sales_analysis_notebook_markdown は views/sales_analysis_view.py へ分離済み

# build_meeting_notebook_markdown は views/meeting_dashboard_view.py へ分離済み

# build_proposals_notebook_markdown は views/proposals_view.py へ分離済み

# build_amazon_research_notebook_markdown は views/amazon_research_view.py へ分離済み

idx = valid_ym.index(latest_ym) if latest_ym in valid_ym else len(valid_ym) - 1
curr_y, curr_m = int(latest_ym[:4]), int(latest_ym[5:7])
fiscal_year = curr_y if curr_m >= 7 else curr_y - 1

if quick_choice == '当月':
    s_def, e_def = latest_ym, latest_ym
    s_date_calc, e_date_calc = datetime(curr_y, curr_m, 1).date(), max_date
elif quick_choice == '前月':
    prev = valid_ym[max(0, idx - 1)]
    s_def, e_def = prev, prev
    py, pm = int(prev[:4]), int(prev[5:7])
    s_date_calc = datetime(py, pm, 1).date()
    e_date_calc = (pd.Timestamp(year=py, month=pm, day=1) + pd.offsets.MonthEnd(1)).date()
elif quick_choice == '当期累計':
    s_def, e_def = f"{fiscal_year}年07月", latest_ym
    s_date_calc, e_date_calc = datetime(fiscal_year, 7, 1).date(), max_date
elif quick_choice == '前期累計':
    s_def, e_def = f"{fiscal_year - 1}年07月", f"{fiscal_year}年06月"
    s_date_calc, e_date_calc = datetime(fiscal_year - 1, 7, 1).date(), datetime(fiscal_year, 6, 30).date()
elif quick_choice == '昨年(1〜12月)':
    ly_y = curr_y - 1
    ly_yms = [ym for ym in valid_ym if ym.startswith(f"{ly_y}年")]
    if ly_yms:
        s_def, e_def = ly_yms[0], ly_yms[-1]
    else:
        s_def, e_def = valid_ym[0], latest_ym
    s_date_calc = max(min_date, datetime(ly_y, 1, 1).date())
    e_date_calc = min(max_date, datetime(ly_y, 12, 31).date())
elif quick_choice == '直近12ヶ月':
    s_def, e_def = valid_ym[max(0, idx - 11)], latest_ym
    s_date_calc = max(min_date, (pd.Timestamp(max_date) - pd.DateOffset(months=12) + pd.Timedelta(days=1)).date())
    e_date_calc = max_date
elif quick_choice == '全データ累計':
    s_def, e_def = valid_ym[0], valid_ym[-1]
    s_date_calc, e_date_calc = min_date, max_date
else:
    s_def, e_def = valid_ym[0], latest_ym
    s_date_calc, e_date_calc = min_date, max_date

if "prev_quick_choice" not in st.session_state or st.session_state.prev_quick_choice != quick_choice:
    st.session_state.prev_quick_choice = quick_choice
    if quick_choice != "手動指定":
        sync_ym = s_def if s_def in desc_valid_ym else desc_valid_ym[0]
        st.session_state["analysis_ym_start_v3"] = sync_ym
        st.session_state["analysis_ym_end_v3"] = e_def if e_def in desc_valid_ym else desc_valid_ym[0]
        st.session_state["tgt_ym_meeting_v3"] = sync_ym
        st.session_state["tgt_ym_topcust_v3"] = sync_ym

if "analysis_ym_start_v3" not in st.session_state:
    st.session_state["analysis_ym_start_v3"] = s_def if s_def in desc_valid_ym else desc_valid_ym[0]
if "analysis_ym_end_v3" not in st.session_state:
    st.session_state["analysis_ym_end_v3"] = e_def if e_def in desc_valid_ym else desc_valid_ym[0]

@st.cache_data(show_spinner=False, max_entries=1)
def _build_sales_lookup_cache(df_len, max_dt_str, jan_len):
    first_seen = df.groupby("商品コード")["日付_dt"].min().to_dict() if not df.empty else {}
    c2n = (
        df.dropna(subset=["商品コード", "商品名"])
        .drop_duplicates(subset=["商品コード"])
        .set_index("商品コード")["商品名"]
        .to_dict()
        if not df.empty
        else {}
    )
    for k_t, v_t in (jan_title_dict or {}).items():
        sk_t = str(k_t).strip()
        if v_t and str(v_t).strip() not in ["", "nan"]:
            c2n[sk_t] = str(v_t).strip()

    p_pairs = df[["商品コード", "商品名"]].dropna().drop_duplicates() if not df.empty else pd.DataFrame(columns=["商品コード", "商品名"])
    p_codes = p_pairs["商品コード"].astype(str).str.strip()
    p_names = p_pairs["商品名"].astype(str).str.strip()
    valid_p = ~p_codes.isin(["", "nan", "None"])
    p_list = ["（すべて）"] + sorted(
        (p_codes[valid_p] + " : " + p_names[valid_p]).tolist(),
        key=lambda s: (s.split(" : ", 1)[0].upper(), len(s.split(" : ", 1)[0]), s),
    )
    u_custs = (
        sorted([str(x).strip() for x in df["得意先名"].dropna().unique() if str(x).strip() not in ["", "nan", "None"]])
        if not df.empty
        else []
    )
    # 高速・取りこぼしゼロ検索用の正規化ペア辞書を事前構築
    cust_norm_pairs = [(c, _norm_search_text(c)) for c in u_custs]
    sku_blob_map = {}
    for sk_v, pn_v in zip(p_codes[valid_p].tolist(), p_names[valid_p].tolist()):
        cur_b = sku_blob_map.get(sk_v, sk_v)
        if pn_v and pn_v not in cur_b:
            cur_b = cur_b + " " + pn_v
        sku_blob_map[sk_v] = cur_b
    for sk_v, pn_v in c2n.items():
        if sk_v in sku_blob_map and pn_v and pn_v not in sku_blob_map[sk_v]:
            sku_blob_map[sk_v] = sku_blob_map[sk_v] + " " + pn_v
    sku_norm_pairs = [(sk_v, _norm_search_text(blob)) for sk_v, blob in sku_blob_map.items()]
    uniq_pnames = sorted(set(p_names[valid_p].tolist()))
    pname_norm_pairs = [(pn, _norm_search_text(pn)) for pn in uniq_pnames if pn]
    return first_seen, c2n, p_list, u_custs, cust_norm_pairs, sku_norm_pairs, pname_norm_pairs

_is_sales_analysis_view = view_type not in ['🏛️ 営業会議ダッシュボード（統合版）', '📑 営業会議用：上位客先別売上実績', '📊 営業会議用：上位社 売上比較シート', '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)', '💡 商品提案・進捗管理', '📢 Amazon広告ROAS・損益分岐分析', '🔍 Amazon売れ筋リサーチ', '📦 Amazon注文・FBA出荷実績（SP-API）', '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)', MANUAL_VIEW_NAME, PROCUREMENT_VIEW_NAME]
exclude_smilekids_ana = False
if _is_sales_analysis_view:
    prod_first_seen_dt, code_to_name, prod_list, all_unique_custs, _cust_norm_pairs, _sku_norm_pairs, _pname_norm_pairs = _build_sales_lookup_cache(
        len(df), str(max_date), len(jan_title_dict or {})
    )
    # 検索条件クリア予約があればウィジェット描画前に安全リセット
    if st.session_state.pop("_ana_reset_filters_req", False):
        st.session_state["ana_sel_cust_box"] = None
        st.session_state["ana_search_cust_box"] = ""
        st.session_state["ana_sel_prod_box"] = None
        st.session_state["ana_search_prod_box"] = ""
        st.session_state["analysis_staff_sel_v2"] = "（すべて）"

    col_mode, col_ym_area = st.columns([1.05, 3.95])
    with col_mode:
        date_mode = st.radio("指定単位", ["年月で指定", "日で指定"], horizontal=True, key="date_mode_radio_analysis")
    if date_mode == "年月で指定":
        with col_ym_area:
            _ana_s_cur = st.session_state.get("analysis_ym_start_v3", latest_ym)
            _ana_e_cur = st.session_state.get("analysis_ym_end_v3", latest_ym)
            if desc_valid_ym and _ana_s_cur not in desc_valid_ym:
                _ana_s_cur = latest_ym
            if desc_valid_ym and _ana_e_cur not in desc_valid_ym:
                _ana_e_cur = latest_ym
            ym_start, ym_end = render_month_calendar_picker(
                "📅 対象期間（開始年月 〜 終了年月）",
                desc_valid_ym,
                _ana_s_cur,
                _ana_e_cur,
                mode="range",
                key="analysis_ym_range_v4",
                include_fiscal=True,
            )
            st.session_state["analysis_ym_start_v3"] = ym_start
            st.session_state["analysis_ym_end_v3"] = ym_end
        st.session_state["tgt_ym_meeting_v3"] = ym_start
        st.session_state["tgt_ym_topcust_v3"] = ym_start
    else:
        with col_ym_area:
            _dp1, _dp2 = st.columns(2)
            with _dp1: d_start = st.date_input("開始日", value=s_date_calc, min_value=min_date, max_value=max_date)
            with _dp2: d_end = st.date_input("終了日", value=e_date_calc, min_value=min_date, max_value=max_date)

    # Phase 1 UI第3弾：常設1行（得意先・商品・担当者・クリア）＋折りたたみ（AND検索・表示件数・自社除外・AI用.md）
    import inspect as _inspect_sb
    _sb_contains_kw = {"filter_mode": "contains"} if "filter_mode" in _inspect_sb.signature(st.selectbox).parameters else {}
    c1, c3, c_st, clr_col = st.columns([2.1, 2.2, 1.35, 1.05])
    with c1:
        _cur_c_box = st.session_state.get("ana_sel_cust_box")
        if _cur_c_box in (None, "", "（すべて）") or _cur_c_box not in all_unique_custs:
            st.session_state["ana_sel_cust_box"] = None
        _raw_sel_cust = st.selectbox(
            "🏢 得意先名（入力絞り込み可）",
            all_unique_custs,
            index=None,
            placeholder="（すべて）",
            key="ana_sel_cust_box",
            **_sb_contains_kw,
        )
        sel_cust = _raw_sel_cust or "（すべて）"
    with c3:
        _prod_opts_ana = [p for p in prod_list if p != "（すべて）"]
        _cur_p_box = st.session_state.get("ana_sel_prod_box")
        if _cur_p_box in (None, "", "（すべて）") or _cur_p_box not in _prod_opts_ana:
            st.session_state["ana_sel_prod_box"] = None
        _raw_sel_prod = st.selectbox(
            "📦 商品選択（入力絞り込み可）",
            _prod_opts_ana,
            index=None,
            placeholder="（すべて）",
            key="ana_sel_prod_box",
            **_sb_contains_kw,
        )
        sel_prod = _raw_sel_prod or "（すべて）"
    with c_st:
        staff_options = ["（すべて）"] + list(cached_staff_list)
        _ana_def_st = active_bookmark_staff if active_bookmark_staff in staff_options else "（すべて）"
        if st.session_state.get("analysis_staff_sel_v2") not in staff_options:
            st.session_state["analysis_staff_sel_v2"] = _ana_def_st
        sel_staff = st.selectbox("👤 担当者", staff_options, key="analysis_staff_sel_v2")
    with clr_col:
        st.markdown("<span class='ana-align-bottom-row' style='display:none;'></span>", unsafe_allow_html=True)
        if st.button("🔄 条件クリア", use_container_width=True, key="ana_reset_filters_btn", help="得意先・商品・担当者の検索条件をすべてリセットします"):
            st.session_state["_ana_reset_filters_req"] = True
            st.rerun()

    _detail_active_cnt = count_active_sales_detail_filters(
        search_cust=st.session_state.get("ana_search_cust_box", ""),
        search_prod=st.session_state.get("ana_search_prod_box", ""),
        limit_val=st.session_state.get("ana_limit_val_box", 50),
        exclude_smilekids=bool(st.session_state.get("ana_exclude_smilekids_chk", False)),
    )
    with st.expander(format_sales_detail_expander_label(_detail_active_cnt), expanded=(_detail_active_cnt > 0 and bool(st.session_state.get("ana_search_cust_box", "").strip() or st.session_state.get("ana_search_prod_box", "").strip()))):
        d_c2, d_c4 = st.columns(2)
        with d_c2:
            search_cust = st.text_input("🔍 得意先AND検索（大文字小文字無視）", placeholder="例: 丸藤 / アマゾン セラー...", key="ana_search_cust_box")
        with d_c4:
            search_prod = st.text_input("🔍 商品AND検索（品番/品名横断）", placeholder="例: 防災 トイレ / abo-08...", key="ana_search_prod_box")

        limit_col, sk_col, nb_btn_col = st.columns([1.0, 1.85, 1.65])
        with limit_col:
            st.markdown("<span class='ana-align-bottom-row' style='display:none;'></span>", unsafe_allow_html=True)
            limit_val = st.selectbox("表示件数", [50, 100, 200, 500, "全件"], index=0, key="ana_limit_val_box")
        with sk_col:
            exclude_smilekids_ana = st.checkbox(
                "🏢 自社拠点（スマイルキッズ）を除外",
                value=False,
                key="ana_exclude_smilekids_chk",
                help="ONにすると営業会議ダッシュボードと同じくスマイルキッズ株式会社（自社拠点）の売上を除外して集計します。",
            )
        _ana_nb_btn_slot = nb_btn_col.empty()

    matched_custs = []
    chosen_sub_branch = "（すべて合算）"
    if search_cust.strip():
        _kws_c = _split_search_keywords(search_cust)
        matched_custs = [orig for orig, norm in _cust_norm_pairs if all(k in norm for k in _kws_c)]
    if len(matched_custs) > 1:
        st.info(f"💡 「{search_cust.strip()}」で **{len(matched_custs)} 件** の得意先が見つかりました：")
        chosen_sub_branch = st.selectbox("🎯 対象の取引先を選択", [f"（該当する全{len(matched_custs)}件を合算表示）"] + matched_custs, key="ana_chosen_sub_branch_box")
else:
    prod_first_seen_dt, code_to_name, prod_list, all_unique_custs = {}, {}, ["（すべて）"], []
    _cust_norm_pairs, _sku_norm_pairs, _pname_norm_pairs = [], [], []
    date_mode = "年月で指定"
    ym_start = st.session_state.get("analysis_ym_start_v3", latest_ym)
    ym_end = st.session_state.get("analysis_ym_end_v3", latest_ym)
    sel_staff, sel_cust, search_cust, sel_prod, search_prod, limit_val, matched_custs, chosen_sub_branch = "（すべて）", "（すべて）", "", "（すべて）", "", 50, [], ""
one_year_ago_date = pd.Timestamp(max_date) - pd.DateOffset(years=1)
active_months_list = []

@st.cache_data(show_spinner=False, max_entries=12)
def _compute_sales_filtered_cached(
    data_sig,
    view_key,
    date_mode_v,
    ym_s_v,
    ym_e_v,
    d_s_iso,
    d_e_iso,
    exclude_sk_v,
    sel_cust_v,
    search_cust_v,
    chosen_sub_v,
    matched_custs_len,
    sel_staff_v,
    sel_prod_v,
    search_prod_v,
    _df,
    _valid_ym,
    _prod_first_seen_dt,
    _one_year_ago_date,
    _max_date,
    _cust_norm_pairs_v,
    _sku_norm_pairs_v,
    _pname_norm_pairs_v,
):
    s_y_r = s_m_r = e_y_r = e_m_r = None
    dt_s_r = dt_e_r = None
    act_m_r = []
    if view_key == '✨ 新商品売上分析（直近1年）':
        true_new_skus_r = {sku for sku, f_dt in _prod_first_seen_dt.items() if pd.notna(f_dt) and f_dt >= _one_year_ago_date}
        flt = _df[(_df["日付_dt"] >= _one_year_ago_date) & (_df["商品コード"].isin(true_new_skus_r))].copy()
        p_txt = f"{_one_year_ago_date.strftime('%Y/%m/%d')} 〜 {_max_date.strftime('%Y/%m/%d')}（直近1年間に初登場した新商品）"
        ly_flt = pd.DataFrame()
    elif date_mode_v == "年月で指定":
        s_ym_c, e_ym_c = (ym_e_v, ym_s_v) if ym_s_v > ym_e_v else (ym_s_v, ym_e_v)
        flt = _df[(_df["年月"] >= s_ym_c) & (_df["年月"] <= e_ym_c)]
        p_txt = f"{s_ym_c} 〜 {e_ym_c}" if s_ym_c != e_ym_c else f"{s_ym_c}（単月）"
        s_y_r, s_m_r = int(s_ym_c[:4]), int(s_ym_c[5:7])
        e_y_r, e_m_r = int(e_ym_c[:4]), int(e_ym_c[5:7])
        ly_flt = _df[(_df["年月"] >= f"{s_y_r - 1}年{s_m_r:02d}月") & (_df["年月"] <= f"{e_y_r - 1}年{e_m_r:02d}月")]
        act_m_r = [int(ym[5:7]) for ym in _valid_ym if s_ym_c <= ym <= e_ym_c]
    else:
        dt_s_r, dt_e_r = pd.to_datetime(d_s_iso), pd.to_datetime(d_e_iso)
        if dt_s_r > dt_e_r:
            dt_s_r, dt_e_r = dt_e_r, dt_s_r
        flt = _df[(_df["日付_dt"] >= dt_s_r) & (_df["日付_dt"] <= dt_e_r)]
        p_txt = f"{dt_s_r.strftime('%Y/%m/%d')} 〜 {dt_e_r.strftime('%Y/%m/%d')}"
        ly_flt = _df[(_df["日付_dt"] >= (dt_s_r - pd.DateOffset(years=1))) & (_df["日付_dt"] <= (dt_e_r - pd.DateOffset(years=1)))]
        act_m_r = [int(ym[5:7]) for ym in sorted(flt["年月"].dropna().unique()) if len(ym) >= 7]

    if exclude_sk_v:
        flt = _exclude_smilekids_cust(flt)
        if not ly_flt.empty:
            ly_flt = _exclude_smilekids_cust(ly_flt)
    if sel_cust_v != "（すべて）":
        flt = flt[flt["得意先名"] == sel_cust_v]
        if not ly_flt.empty:
            ly_flt = ly_flt[ly_flt["得意先名"] == sel_cust_v]
    if search_cust_v.strip():
        if matched_custs_len > 1 and not chosen_sub_v.startswith("（該当する全"):
            flt = flt[flt["得意先名"] == chosen_sub_v]
            if not ly_flt.empty:
                ly_flt = ly_flt[ly_flt["得意先名"] == chosen_sub_v]
        else:
            flt, _ = _filter_df_by_cust_keywords_fast(flt, _cust_norm_pairs_v, search_cust_v)
            if not ly_flt.empty:
                ly_flt, _ = _filter_df_by_cust_keywords_fast(ly_flt, _cust_norm_pairs_v, search_cust_v)
    if sel_staff_v != "（すべて）":
        flt = flt[flt["担当者"] == sel_staff_v]
        if not ly_flt.empty:
            ly_flt = ly_flt[ly_flt["担当者"] == sel_staff_v]
    if sel_prod_v != "（すべて）":
        p_cd = sel_prod_v.split(" : ")[0]
        flt = flt[flt["商品コード"] == p_cd]
        if not ly_flt.empty:
            ly_flt = ly_flt[ly_flt["商品コード"] == p_cd]
    if search_prod_v.strip():
        flt = _filter_df_by_prod_keywords_fast(flt, _sku_norm_pairs_v, _pname_norm_pairs_v, search_prod_v)
        if not ly_flt.empty:
            ly_flt = _filter_df_by_prod_keywords_fast(ly_flt, _sku_norm_pairs_v, _pname_norm_pairs_v, search_prod_v)

    tot_s = int(flt["金額"].sum()) if not flt.empty else 0
    return flt, ly_flt, p_txt, act_m_r, tot_s, s_y_r, s_m_r, e_y_r, e_m_r, dt_s_r, dt_e_r

_SKIP_GLOBAL_SALES_FILTER_VIEWS = {
    '🏛️ 営業会議ダッシュボード（統合版）',
    '📑 営業会議用：上位客先別売上実績',
    '📊 営業会議用：上位社 売上比較シート',
    '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)',
    '💡 商品提案・進捗管理',
    '📢 Amazon広告ROAS・損益分岐分析',
    '🔍 Amazon売れ筋リサーチ',
    '📦 Amazon注文・FBA出荷実績（SP-API）',
    '🛒 アマゾン日別注文数＆利益計算出力',
    '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)',
    MANUAL_VIEW_NAME,
    PROCUREMENT_VIEW_NAME,
}

if view_type in _SKIP_GLOBAL_SALES_FILTER_VIEWS:
    filtered, ly_filtered, period_text = pd.DataFrame(), pd.DataFrame(), ""
    total_sales = 0
else:
    _d_s_iso = str(d_start) if date_mode != "年月で指定" else ""
    _d_e_iso = str(d_end) if date_mode != "年月で指定" else ""
    (
        filtered,
        ly_filtered,
        period_text,
        active_months_list,
        total_sales,
        s_y,
        s_m,
        e_y,
        e_m,
        dt_s,
        dt_e,
    ) = _compute_sales_filtered_cached(
        _data_sig,
        '✨ 新商品売上分析（直近1年）' if view_type == '✨ 新商品売上分析（直近1年）' else 'STANDARD',
        date_mode,
        ym_start if date_mode == "年月で指定" else "",
        ym_end if date_mode == "年月で指定" else "",
        _d_s_iso,
        _d_e_iso,
        bool(exclude_smilekids_ana),
        sel_cust,
        search_cust.strip(),
        chosen_sub_branch,
        len(matched_custs),
        sel_staff,
        sel_prod,
        search_prod.strip(),
        _df=df,
        _valid_ym=valid_ym,
        _prod_first_seen_dt=prod_first_seen_dt,
        _one_year_ago_date=one_year_ago_date,
        _max_date=max_date,
        _cust_norm_pairs_v=_cust_norm_pairs,
        _sku_norm_pairs_v=_sku_norm_pairs,
        _pname_norm_pairs_v=_pname_norm_pairs,
    )

if view_type not in _SKIP_GLOBAL_SALES_FILTER_VIEWS:
    # ★ 全・通常売上分析画面 共通の「抽出条件バッジ ＋ 📘 Gemini Notebook / AI資料用出力(.md)」バー
    if _is_sales_analysis_view:
        _cond_cust_lbl = (
            chosen_sub_branch if (search_cust.strip() and len(matched_custs) > 1 and not chosen_sub_branch.startswith("（該当する全"))
            else (f"検索「{search_cust.strip()}」" if search_cust.strip() else sel_cust)
        )
        if sel_cust != "（すべて）" and search_cust.strip():
            _cond_cust_lbl = f"{sel_cust} × 検索「{search_cust.strip()}」"
        _cond_prod_lbl = (
            f"{sel_prod.split(' : ')[0]} × 検索「{search_prod.strip()}」" if (sel_prod != "（すべて）" and search_prod.strip())
            else (f"検索「{search_prod.strip()}」" if search_prod.strip() else (sel_prod.split(" : ")[0] if sel_prod != "（すべて）" else "（すべて）"))
        )
        _ana_cond_dict = {
            "staff": sel_staff,
            "cust": _cond_cust_lbl,
            "prod": _cond_prod_lbl,
            "exclude_sk": exclude_smilekids_ana,
        }
        _ana_tot_qty = int(filtered["数量"].sum()) if not filtered.empty else 0
        _ana_tot_prof = int(filtered["粗利額"].sum()) if not filtered.empty else 0
        _ana_tot_mgn = f"{(_ana_tot_prof / total_sales * 100):.1f}%" if total_sales > 0 else "-"
        _ana_ly_sales = int(ly_filtered["金額"].sum()) if not ly_filtered.empty else 0
        _ana_yoy_str = f"{(total_sales / _ana_ly_sales * 100):.1f}%" if _ana_ly_sales > 0 else "-"
        _ana_cust_cnt = int(filtered["得意先名"].nunique()) if not filtered.empty else 0
        _ana_sku_cnt = int(filtered["商品コード"].nunique()) if not filtered.empty else 0

        _ana_md_sig = f"{view_type}|{period_text}|{sel_staff}|{_cond_cust_lbl}|{_cond_prod_lbl}|{exclude_smilekids_ana}|{len(filtered)}|{total_sales}"
        if st.session_state.get("_ana_nb_md_sig") != _ana_md_sig:
            st.session_state["_ana_nb_md_sig"] = _ana_md_sig
            st.session_state.pop("_ana_nb_md_text", None)

        _tag_parts = [f"📅 <b>{period_text}</b>"]
        if sel_staff != "（すべて）":
            _tag_parts.append(f"👤 担当: <b>{sel_staff}</b>")
        if _cond_cust_lbl != "（すべて）":
            _tag_parts.append(f"🏢 得意先: <b>{_cond_cust_lbl}</b>")
        if _cond_prod_lbl != "（すべて）":
            _tag_parts.append(f"📦 商品: <b>{_cond_prod_lbl}</b>")
        if exclude_smilekids_ana:
            _tag_parts.append("🚫 自社拠点除外")
        _profit_chip_html = (
            ""
            if _active_client_safe_mode
            else f"<span>粗利 <b style='color:#15803d; font-size:16.5px; font-variant-numeric:tabular-nums;'>¥{_ana_tot_prof:,}</b> <span style='font-size:14.5px; font-weight:700; color:#334155;'>[{_ana_tot_mgn}]</span></span>"
        )
        _cust_cnt_html = (
            f"<span style='font-size:14.5px; color:#334155;'><b>{_ana_sku_cnt:,}品番</b></span>"
            if _active_client_safe_mode
            else f"<span style='font-size:14.5px; color:#334155;'><b>{_ana_cust_cnt:,}社</b>・<b>{_ana_sku_cnt:,}品番</b></span>"
        )
        st.markdown(
            f"<div style='background:#f8fafc; border:1px solid #cbd5e1; border-left:5px solid {'#15803d' if _active_client_safe_mode else '#2563eb'}; border-radius:8px; padding:10px 14px; font-size:15px; line-height:1.5; color:#0f172a; display:flex; flex-wrap:wrap; align-items:center; gap:6px 16px; margin-bottom:6px;'>"
            f"<span style='font-size:14.5px;'>🎯 {' ｜ '.join(_tag_parts)}</span>"
            f"<span>📊 <b>確定合計:</b> <span style='color:#1e3a8a; font-size:20px; font-weight:900; font-variant-numeric:tabular-nums;'>¥{total_sales:,}</span></span>"
            f"<span>数量 <b style='color:#2563eb; font-size:16.5px; font-variant-numeric:tabular-nums;'>{_ana_tot_qty:,}個</b></span>"
            f"{_profit_chip_html}"
            f"<span>前年比 <b style='font-size:16px; font-variant-numeric:tabular-nums;'>{_ana_yoy_str}</b></span>"
            f"{_cust_cnt_html}"
            f"</div>",
            unsafe_allow_html=True,
        )
        with _ana_nb_btn_slot.container():
            if not filtered.empty:
                _safe_fn_tag = re.sub(r'[\\/:*?"<>|\s]+', '_', f"{search_prod.strip() or (sel_prod.split(' : ')[0] if sel_prod != '（すべて）' else '')}_{search_cust.strip() or (sel_cust if sel_cust != '（すべて）' else '')}".strip("_"))[:28]
                _md_fname = f"売上分析AI資料用_{_safe_fn_tag + '_' if _safe_fn_tag else ''}{_now_jst_safe().strftime('%Y%m%d')}.md"
                if st.session_state.get("_ana_nb_md_text"):
                    st.download_button(
                        "💾 AI資料用(.md)を保存",
                        data=st.session_state["_ana_nb_md_text"].encode("utf-8"),
                        file_name=_md_fname,
                        mime="text/markdown",
                        type="primary",
                        use_container_width=True,
                        key="dl_ana_nb_md_go",
                    )
                else:
                    if st.button(
                        "📘 AI・Notebook資料用(.md)作成",
                        use_container_width=True,
                        key="prep_ana_nb_md_btn",
                        help="現在の絞り込み条件で『全体サマリー・月別推移・商品別・取引先別・クロス内訳』を正確な確定値のままMarkdown出力します。そのままGemini Notebookへ追加して資料作成できます。",
                    ):
                        st.session_state["_ana_nb_md_text"] = build_sales_analysis_notebook_markdown(
                            view_type, period_text, filtered, ly_filtered, _ana_cond_dict, max_yayoi_str=_max_dt_str,
                            df_to_md_table_fn=_df_to_md_table,
                        )
                        st.rerun()

        if st.session_state.get("_ana_nb_md_text"):
            with st.expander("📋 AI・Gemini Notebook用 確定データプレビュー（コピーしてそのまま貼り付けも可）", expanded=False):
                st.caption("💡 上の「💾 AI資料用(.md)をダウンロード」で保存して Gemini Notebook のソースへ追加するか、下のコードブロック右上のコピーボタンからそのままAIへ渡せます。")
                st.code(st.session_state["_ana_nb_md_text"][:18000], language="markdown")

# ========================================================
# ★ 🏛️ 営業会議ダッシュボード（統合版）（views/meeting_dashboard_view.py へ分離済み）
# ========================================================
if view_type == '🏛️ 営業会議ダッシュボード（統合版）':
    render_meeting_dashboard_view({
        "LOCAL_MEETING_MODE": LOCAL_MEETING_MODE,
        "df": df,
        "_data_sig": _data_sig,
        "valid_ym": valid_ym,
        "desc_valid_ym": desc_valid_ym,
        "max_date": max_date,
        "cached_staff_list": cached_staff_list,
        "cached_cust_to_staff_map": cached_cust_to_staff_map,
        "_max_dt_str": _max_dt_str,
        "latest_ym": latest_ym,
        "idx": idx,
        "fiscal_year": fiscal_year,
        "one_year_ago_date": one_year_ago_date,
        "ao_info": ao_info,
        "ng_info": ng_info,
        "kk_info": kk_info,
        "hc_info": hc_info,
        "staff_target_master": ensure_target_master(),
        "customer_master_df": customer_master_df,
        "jan_title_dict": jan_title_dict,
        "member_default_min_map": member_default_min_map,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "logi_inv_map": logi_inv_map,
        "yayoi_kakuho_map": yayoi_kakuho_map,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "hacchu_master_map": hacchu_master_map,
        "inv_files_meta": _get_inv_files_meta_for_freshness(),
        "b2b_cache_dict": _load_b2b_cache_for_stock_chat(),
        "is_mobile_view": is_mobile_view,
        "clear_all_app_caches": clear_all_app_caches,
        "_norm_ymd10_global": _norm_ymd10_global,
        "_get_b2b_unship_for_period": _get_b2b_unship_for_period,
        "_build_sales_lookup_cache": _build_sales_lookup_cache,
        "ensure_customer_master": ensure_customer_master,
        "ensure_inventory_masters": ensure_inventory_masters,
        "ensure_jan_master": ensure_jan_master,
        "ensure_member_price_master": ensure_member_price_master,
        "load_saved_meeting_sheet_data": load_saved_meeting_sheet_data,
        "merge_and_save_meeting_sheet": merge_and_save_meeting_sheet,
        "render_universal_table": render_universal_table,
        "render_month_calendar_picker": render_month_calendar_picker,
        "render_clickable_customer_table": render_clickable_customer_table,
        "show_customer_yoy_product_diff_dialog": show_customer_yoy_product_diff_dialog,
        "render_clickable_product_table": render_clickable_product_table,
        "show_product_inventory_dialog": show_product_inventory_dialog,
        "render_clickable_staff_backlog_table": render_clickable_staff_backlog_table,
        "show_staff_backlog_dialog": show_staff_backlog_dialog,
        "_df_to_md_table": _df_to_md_table,
    })


# ========================================================
# ★ 売上分析系8画面（views/sales_analysis_view.py へ分離済み）
# ========================================================
if view_type in SALES_ANALYSIS_VIEW_TYPES:
    _sa_loc = locals()
    render_sales_analysis_views({
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "CACHE_FILE": CACHE_FILE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "view_type": view_type,
        "is_mobile_view": is_mobile_view,
        "client_safe_mode": _active_client_safe_mode,
        "active_bookmark_staff": active_bookmark_staff,
        "df": df,
        "desc_valid_ym": desc_valid_ym,
        "cached_staff_list": cached_staff_list,
        "cached_cust_to_staff_map": cached_cust_to_staff_map,
        "staff_target_master": ensure_target_master(),
        "customer_master_df": customer_master_df,
        "yayoi_kakuho_df": yayoi_kakuho_df,
        "member_default_min_map": member_default_min_map,
        "filtered": filtered,
        "ly_filtered": ly_filtered,
        "period_text": period_text,
        "date_mode": date_mode,
        "active_months_list": active_months_list,
        "limit_val": limit_val,
        "sel_staff": sel_staff,
        "prod_first_seen_dt": prod_first_seen_dt,
        "code_to_name": code_to_name,
        "total_sales": _sa_loc.get("total_sales", 0),
        "ym_start": _sa_loc.get("ym_start", ""),
        "s_y": _sa_loc.get("s_y"),
        "s_m": _sa_loc.get("s_m"),
        "e_y": _sa_loc.get("e_y"),
        "e_m": _sa_loc.get("e_m"),
        "dt_s": _sa_loc.get("dt_s"),
        "dt_e": _sa_loc.get("dt_e"),
        "clear_all_app_caches": clear_all_app_caches,
        "ensure_inventory_masters": ensure_inventory_masters,
        "ensure_member_price_master": ensure_member_price_master,
        "load_saved_meeting_sheet_data": load_saved_meeting_sheet_data,
        "merge_and_save_meeting_sheet": merge_and_save_meeting_sheet,
        "render_clickable_customer_table": render_clickable_customer_table,
        "render_clickable_product_table": render_clickable_product_table,
        "render_clickable_staff_backlog_table": render_clickable_staff_backlog_table,
        "render_month_calendar_picker": render_month_calendar_picker,
        "render_universal_table": render_universal_table,
        "save_parquet_and_sync": save_parquet_and_sync,
        "show_customer_top10_dialog": show_customer_top10_dialog,
        "show_product_customers_dialog": show_product_customers_dialog,
        "show_product_inventory_dialog": show_product_inventory_dialog,
        "show_staff_backlog_dialog": show_staff_backlog_dialog,
        "show_staff_customers_sales_dialog": show_staff_customers_sales_dialog,
        "render_mobile_other_views_footer": _render_mobile_other_views_footer,
    })

# ========================================================
# ★ ⚡ 楽楽B2B（スマレジEC・B2B）API連携 ＆ リアルタイム受注・見込み売上速報（views/b2b_realtime_view.py へ分離済み）
# ========================================================
def _build_b2b_ctx():
    return {
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "IS_STAFF_ROLE": IS_STAFF_ROLE,
        "df": df,
        "cost_master_dict": cost_master_dict,
        "cached_cust_to_staff_map": cached_cust_to_staff_map,
        "logi_inv_map": logi_inv_map,
        "yayoi_kakuho_map": yayoi_kakuho_map,
        "active_bookmark_staff": active_bookmark_staff,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "_fetch_latest_json_from_gdrive": _fetch_latest_json_from_gdrive,
        "_atomic_write_json": _atomic_write_json,
        "render_universal_table": render_universal_table,
    }


def get_valid_b2b_access_token():
    return _get_valid_b2b_access_token_view(_build_b2b_ctx())


if view_type == '⚡ 楽楽B2B：リアルタイム受注＆見込み速報 (API)':
    render_b2b_realtime_view(_build_b2b_ctx())

# ========================================================
# ★ 💡 商品提案・進捗管理（views/proposals_view.py へ分離済み）
# ========================================================
def _build_proposals_ctx():
    return {
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "OTHER_DATA_DIR": OTHER_DATA_DIR,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "active_bookmark_staff": active_bookmark_staff,
        "_atomic_write_json": _atomic_write_json,
        "_mirror_json_to_sync_cache": _mirror_json_to_sync_cache,
        "_load_newest_json_from_paths": _load_newest_json_from_paths,
        "_fetch_latest_json_from_gdrive": _fetch_latest_json_from_gdrive,
        "clear_all_app_caches": clear_all_app_caches,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "sync_all_from_gdrive": sync_all_from_gdrive,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "render_universal_table": render_universal_table,
        "_clickable_prod_table_func": _clickable_prod_table_func,
        "_df_to_md_table": _df_to_md_table,
    }


def load_saved_proposals(prefer_drive=False, include_deleted=False):
    return _load_saved_proposals_view(_build_proposals_ctx(), prefer_drive=prefer_drive, include_deleted=include_deleted)


def merge_and_save_proposals(
    upsert_items=None,
    delete_ids=None,
    comment_add=None,
    comment_delete=None,
    like_toggle=None,
    status_update=None,
    insert_front=False,
):
    return _merge_and_save_proposals_view(
        _build_proposals_ctx(),
        upsert_items=upsert_items,
        delete_ids=delete_ids,
        comment_add=comment_add,
        comment_delete=comment_delete,
        like_toggle=like_toggle,
        status_update=status_update,
        insert_front=insert_front,
    )


if view_type == '💡 商品提案・進捗管理':
    render_proposals_view(_build_proposals_ctx())
# ========================================================
# ★ 🔍 Amazon売れ筋リサーチ（views/amazon_research_view.py へ分離済み）
# ========================================================
AMZ_RESEARCH_DIR = os.path.join(GDRIVE_SYNC_DIR, "amazon_research")
os.makedirs(AMZ_RESEARCH_DIR, exist_ok=True)
AMZ_RESEARCH_PQ = os.path.join(GDRIVE_SYNC_DIR, "_amz_research_cache.parquet")
AMZ_RESEARCH_META = os.path.join(GDRIVE_SYNC_DIR, "_amz_research_meta.json")

if view_type == '🔍 Amazon売れ筋リサーチ':
    render_amazon_research_view({
        "AMZ_RESEARCH_DIR": AMZ_RESEARCH_DIR,
        "AMZ_RESEARCH_PQ": AMZ_RESEARCH_PQ,
        "AMZ_RESEARCH_META": AMZ_RESEARCH_META,
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "LOCAL_MEETING_MODE": LOCAL_MEETING_MODE,
        "IS_STAFF_ROLE": IS_STAFF_ROLE,
        "active_bookmark_staff": active_bookmark_staff,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "_find_direct_subfolder_ids_global": _find_direct_subfolder_ids_global,
        "_list_drive_children_all_global": _list_drive_children_all_global,
        "_download_gdrive_file_atomic": _download_gdrive_file_atomic,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "_atomic_write_json": _atomic_write_json,
        "_df_to_md_table": _df_to_md_table,
        "render_universal_table": render_universal_table,
        "load_saved_proposals": load_saved_proposals,
        "merge_and_save_proposals": merge_and_save_proposals,
    })
# ========================================================
# ★ 📢 Amazon広告ROAS・損益分岐分析（views/amazon_ads_view.py へ分離済み）
# ========================================================
if view_type == '📢 Amazon広告ROAS・損益分岐分析':
    render_amazon_ads_view({
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "IS_STAFF_ROLE": IS_STAFF_ROLE,
        "df": df,
        "_data_sig": _data_sig,
        "cost_master_dict": cost_master_dict,
        "member_default_min_map": member_default_min_map,
        "jan_title_dict": jan_title_dict,
        "_atomic_write_json": _atomic_write_json,
        "_mirror_json_to_sync_cache": _mirror_json_to_sync_cache,
        "_load_newest_json_from_paths": _load_newest_json_from_paths,
        "_fetch_latest_json_from_gdrive": _fetch_latest_json_from_gdrive,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "render_universal_table": render_universal_table,
        "render_month_calendar_picker": render_month_calendar_picker,
        "load_amazon_sku_and_profit_masters": load_amazon_sku_and_profit_masters,
        "render_clickable_product_table": render_clickable_product_table,
        "show_product_inventory_dialog": show_product_inventory_dialog,
    })

# ==============================================================================
# ★ 🚚 Amazon注文・FBA出荷実績（SP-API：views/amazon_orders_view.py へ分離済み）
# ==============================================================================
if view_type == '📦 Amazon注文・FBA出荷実績（SP-API）':
    render_amazon_orders_view({
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "AMZ_SHIP_CACHE_DIR": AMZ_SHIP_CACHE_DIR,
        "IS_STAFF_ROLE": IS_STAFF_ROLE,
        "is_mobile_view": is_mobile_view,
        "df": df,
        "_data_sig": _data_sig,
        "jan_title_dict": jan_title_dict,
        "cost_master_dict": cost_master_dict,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "find_file_multidir": find_file_multidir,
        "load_amazon_sku_and_profit_masters": load_amazon_sku_and_profit_masters,
        "_get_code_to_name_fast": _get_code_to_name_fast,
        "render_month_calendar_picker": render_month_calendar_picker,
        "render_clickable_product_table": render_clickable_product_table,
        "render_universal_table": render_universal_table,
    })

# ========================================================
# ★ 🛍️ 楽天：商品分析＆売れない原因診断（views/rakuten_view.py へ分離済み）
# ========================================================
if view_type == '🛍️ 楽天：商品分析＆売れない原因診断 (CSV)':
    render_rakuten_analysis_view({
        "BASE_DIR": BASE_DIR,
        "BASE_SHARE": BASE_SHARE,
        "GDRIVE_SYNC_DIR": GDRIVE_SYNC_DIR,
        "RAKUTEN_CACHE_DIR": RAKUTEN_CACHE_DIR,
        "LOCAL_MEETING_MODE": LOCAL_MEETING_MODE,
        "IS_STAFF_ROLE": IS_STAFF_ROLE,
        "get_gdrive_service_and_folder": get_gdrive_service_and_folder,
        "_find_direct_subfolder_ids_global": _find_direct_subfolder_ids_global,
        "_list_drive_children_all_global": _list_drive_children_all_global,
        "_download_gdrive_file_atomic": _download_gdrive_file_atomic,
        "upload_file_to_gdrive": upload_file_to_gdrive,
        "_atomic_write_json": _atomic_write_json,
        "_norm_search_text": _norm_search_text,
        "_split_search_keywords": _split_search_keywords,
        "_df_to_md_table": _df_to_md_table,
        "render_month_calendar_picker": render_month_calendar_picker,
        "render_universal_table": render_universal_table,
    })

if is_mobile_view:
    _render_mobile_other_views_footer(view_type)
